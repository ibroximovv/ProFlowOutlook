using Newtonsoft.Json;
using Newtonsoft.Json.Linq;
using System;
using System.Collections.Generic;
using System.IO;
using System.Net;
using System.Text;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace ProFlowOutlookAddIn
{
    public partial class ThisAddIn
    {
        private const string PR_SMTP_ADDRESS = "http://schemas.microsoft.com/mapi/proptag/0x39FE001F";

        private const int AgentPort = 3555;
        private const string AgentOutlookUrl = "http://localhost:3555/outlook";
        private const string AgentSystemUrl = "http://localhost:3555/system";
        private const string AgentToken = "c3RhdGljX3Rva2VuX2Zvcl93ZWJzZXJ2ZXI";

        private const int AgentTimeoutMs = 10000;
        private const int QueuedTimeoutMs = 30000;

        // policy.json — oxirgi ma'lum /system javobi; queue\ — agent o'chiq paytda ketgan xatlar nusxasi.
        private static readonly string AddInDataDir = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "ProFlowOutlook");
        private static readonly string PolicyCachePath = Path.Combine(AddInDataDir, "policy.json");
        private static readonly string OfflineQueueDir = Path.Combine(AddInDataDir, "queue");

        // Policy xotirada turadi. volatile: fon oqimi yozadi, UI oqimi (ItemSend) o'qiydi.
        private static volatile AgentPolicy _policy = new AgentPolicy();

        // Policy Outlook ochilgandan beri olindimi (bir marta yetadi).
        private static bool _policyFetched;

        // 1 — sinxronlash ketmoqda (bitta navbat fayli ikki marta ketmasin).
        private static int _syncRunning;

        private void ThisAddIn_Startup(object sender, System.EventArgs e)
        {
            Application.ItemSend += Application_ItemSend;

            // Diskdan bir marta: agent hali yonmagan bo'lsa ham oxirgi ma'lum policy bilan ishlaymiz.
            _policy = LoadCachedPolicy();

            // Fonda: policy yangilanadi, agent yoniq bo'lsa navbat yuboriladi. Outlook buni kutmaydi.
            System.Threading.Tasks.Task.Run(() => SyncWithAgent());
        }

        // UI oqimida ishlaydi: bu yerda kutilgan har soniya — Outlook qotgan soniya.
        private void Application_ItemSend(object Item, ref bool Cancel)
        {
            Outlook.MailItem mail = Item as Outlook.MailItem;
            if (mail == null) return;

            // Fonda: agent Outlook'dan keyin yongan bo'lsa, policy va navbat shu yerda yetib oladi.
            System.Threading.Tasks.Task.Run(() => SyncWithAgent());

            AgentPolicy policy = _policy;

            // Outlook nazorati o'chirilgan (/system: "outlook": false) — xat tekshirilmaydi, agentga ham ketmaydi.
            if (!policy.Outlook) return;

            OutgoingMail payload = BuildPayload(mail, policy);
            AgentReply reply = AskAgent(payload);

            // Agent o'chiq: xat bloklanmaydi. isBlockIfOffline yoniq bo'lsa nusxasi navbatga yoziladi.
            if (reply.AgentUnreachable)
            {
                if (policy.IsBlockIfOffline) QueueOffline(payload);
                return;
            }

            if (reply.Block)
            {
                Cancel = true;
                ShowBlocked();
            }
        }

        private OutgoingMail BuildPayload(Outlook.MailItem mail, AgentPolicy policy)
        {
            var to = new List<string>();
            var cc = new List<string>();
            var bcc = new List<string>();

            foreach (Outlook.Recipient recipient in mail.Recipients)
            {
                string address = recipient.Address ?? recipient.Name ?? "";
                if (recipient.Type == (int)Outlook.OlMailRecipientType.olCC) cc.Add(address);
                else if (recipient.Type == (int)Outlook.OlMailRecipientType.olBCC) bcc.Add(address);
                else to.Add(address);
            }

            string sender = GetSender(mail);
            int at = sender.LastIndexOf('@');

            // Har ilova ikki joyga tushadi: userData.Files (asl nom + Id) va multipart "files" qismi (Id + baytlar).
            var refs = new List<EmailFileRef>();
            var files = new List<MailFile>();
            foreach (var attachment in CollectAttachments(mail, policy))
            {
                string id = Guid.NewGuid().ToString("N");
                refs.Add(new EmailFileRef { OrginalName = attachment.Key, Id = id });
                files.Add(new MailFile { Id = id, Content = attachment.Value });
            }

            return new OutgoingMail
            {
                UserData = new EmailUserData
                {
                    // InvariantCulture: ba'zi madaniyatlarda vaqt ajratgichi ":" emas.
                    DateTime = DateTime.Now.ToString("dd-MM-yyyy HH:mm:ss", System.Globalization.CultureInfo.InvariantCulture),
                    // Add-in pochta serverini bilmaydi — mock agentdagi kabi yuboruvchi domeni va "smtp".
                    Host = at >= 0 ? sender.Substring(at + 1) : "",
                    Protocol = "smtp",
                    From = sender,
                    To = FormatRecipients(to, cc, bcc),
                    Subject = mail.Subject ?? "",
                    Message = mail.Body ?? "",
                    Files = refs,
                },
                Files = files,
            };
        }

        private static string FormatRecipients(List<string> to, List<string> cc, List<string> bcc)
        {
            string result = "to(" + string.Join("; ", to) + ")";
            if (cc.Count > 0) result += "; cc(" + string.Join("; ", cc) + ")";
            if (bcc.Count > 0) result += "; bcc(" + string.Join("; ", bcc) + ")";
            return result;
        }

        // Foydalanuvchiga agentning blockMessage'i ko'rsatiladi (reason emas).
        // blockMessage bo'sh bo'lsa — umumiy inglizcha matn, blok sababi (maxfiylik, DLP) aytilmaydi.
        private const string FallbackBlockMessage = "Your message could not be sent. Please contact your administrator.";

        private static void ShowBlocked()
        {
            System.Windows.Forms.MessageBox.Show(
                FallbackBlockMessage,
                "Message not sent",
                System.Windows.Forms.MessageBoxButtons.OK,
                System.Windows.Forms.MessageBoxIcon.Warning);
        }

        // Outlook ilova baytlarini faqat SaveAsFile orqali beradi: vaqtinchalik fayl -> baytlar -> o'chirish.
        // Key — asl fayl nomi, Value — baytlar.
        private List<KeyValuePair<string, byte[]>> CollectAttachments(Outlook.MailItem mail, AgentPolicy policy)
        {
            var result = new List<KeyValuePair<string, byte[]>>();
            HashSet<string> checkedExtensions = ParseExtensions(policy.Extensions);

            for (int i = 1; i <= mail.Attachments.Count; i++)
            {
                Outlook.Attachment attachment = mail.Attachments[i];

                // olOLE — xatga joylangan obyekt, faylga saqlab bo'lmaydi.
                if (attachment.Type == Outlook.OlAttachmentType.olOLE) continue;

                // Faqat agentning extensions ro'yxatidagi fayllar tekshiriladi (bo'sh ro'yxat — hammasi).
                if (checkedExtensions.Count > 0 && !checkedExtensions.Contains(GetExtension(SafeGet(() => attachment.FileName))))
                    continue;

                string tempPath = Path.Combine(Path.GetTempPath(), "proflow-att-" + Guid.NewGuid().ToString("N"));
                try
                {
                    attachment.SaveAsFile(tempPath);
                    string name = SafeGet(() => attachment.FileName);
                    result.Add(new KeyValuePair<string, byte[]>(
                        string.IsNullOrWhiteSpace(name) ? "attachment.bin" : name,
                        File.ReadAllBytes(tempPath)));
                }
                catch { }
                finally
                {
                    try { File.Delete(tempPath); } catch { }
                }
            }

            return result;
        }

        // "pdf, .Docx" -> {pdf, docx}, katta-kichik harf farqsiz.
        private static HashSet<string> ParseExtensions(string extensions)
        {
            var set = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            if (string.IsNullOrEmpty(extensions)) return set;

            foreach (string part in extensions.Split(','))
            {
                string ext = part.Trim().TrimStart('.');
                if (ext.Length > 0) set.Add(ext);
            }
            return set;
        }

        // Path.GetExtension ishlatilmaydi: .NET Framework'da nomda taqiqlangan belgi bo'lsa exception tashlaydi.
        private static string GetExtension(string fileName)
        {
            if (string.IsNullOrEmpty(fileName)) return "";
            int dot = fileName.LastIndexOf('.');
            return dot >= 0 ? fileName.Substring(dot + 1) : "";
        }

        private string GetSender(Outlook.MailItem mail)
        {
            Outlook.Account account = mail.SendUsingAccount ?? Application.Session.Accounts[1];
            return GetAccountEmail(account);
        }

        // Outlook.com'da SmtpAddress ichki "outlook_<hex>@outlook.com" bo'lishi mumkin — bir nechta manba sinaladi.
        private string GetAccountEmail(Outlook.Account account)
        {
            string accountEmail = SafeGet(() => account.SmtpAddress);
            if (IsRealEmail(accountEmail)) return accountEmail;

            string displayName = SafeGet(() => account.DisplayName);
            if (IsRealEmail(displayName)) return displayName;

            string currentUserEmail = SafeGet(() => GetRecipientEmail(account.CurrentUser));
            if (IsRealEmail(currentUserEmail)) return currentUserEmail;

            return accountEmail ?? displayName ?? "";
        }

        private string GetRecipientEmail(Outlook.Recipient recipient)
        {
            Outlook.AddressEntry addressEntry = SafeGet(() => recipient.AddressEntry);

            if (addressEntry != null && addressEntry.Type == "SMTP")
                return recipient.Address;

            string recipientEmail = SafeGet(() => recipient.PropertyAccessor.GetProperty(PR_SMTP_ADDRESS) as string);
            if (IsRealEmail(recipientEmail)) return recipientEmail;

            if (addressEntry != null)
            {
                // Outlook.com'da haqiqiy email Recipient'da emas, AddressEntry'da.
                string entryEmail = SafeGet(() => addressEntry.PropertyAccessor.GetProperty(PR_SMTP_ADDRESS) as string);
                if (IsRealEmail(entryEmail)) return entryEmail;

                string exchangeUserEmail = SafeGet(() => addressEntry.GetExchangeUser()?.PrimarySmtpAddress);
                if (IsEmail(exchangeUserEmail)) return exchangeUserEmail;
            }

            return recipient.Address ?? recipient.Name ?? "";
        }

        // POST /outlook -> {"success":true,"block":...}. errors[] kelsa block yo'q — fail-open.
        private AgentReply AskAgent(OutgoingMail payload)
        {
            if (!IsAgentListening()) return new AgentReply { AgentUnreachable = true };

            try
            {
                HttpWebRequest http = PostMail(payload, AgentTimeoutMs);

                using (WebResponse response = http.GetResponse())
                using (var reader = new StreamReader(response.GetResponseStream(), Encoding.UTF8))
                {
                    return JsonConvert.DeserializeObject<AgentReply>(reader.ReadToEnd()) ?? new AgentReply();
                }
            }
            catch (WebException ex) when (ex.Status == WebExceptionStatus.ConnectFailure)
            {
                // Xat agentga yetmadi — offline yo'l. Timeout bu yerga kirmaydi: agent xatni olgan
                // bo'lishi mumkin, navbatga qo'ysak serverga ikki marta ketardi.
                return new AgentReply { AgentUnreachable = true };
            }
            catch
            {
                // Fail-open: timeout yoki 4xx/5xx — xat ketadi.
                return new AgentReply();
            }
        }

        // 3555 ni kimdir tinglayaptimi — Windows'ning o'zidan so'raladi, ulanish va timeout yo'q.
        // Busiz yopiq portga ulanish 4-8 s kutadi va Outlook shuncha vaqt qotadi.
        private static bool IsAgentListening()
        {
            try
            {
                IPEndPoint[] listeners = System.Net.NetworkInformation.IPGlobalProperties
                    .GetIPGlobalProperties().GetActiveTcpListeners();
                return Array.Exists(listeners, p => p.Port == AgentPort);
            }
            catch
            {
                return true; // aniqlab bo'lmadi — odatdagi yo'l: so'rov yuboramiz
            }
        }

        // Fonda: startda va har xatda. Agent o'chiq bo'lsa darhol qaytadi.
        // Agent Outlook'dan keyin yonsa ham birinchi xatda policy olinadi va navbat yuboriladi — timer kerak emas.
        private static void SyncWithAgent()
        {
            if (!IsAgentListening()) return;
            if (System.Threading.Interlocked.Exchange(ref _syncRunning, 1) == 1) return;
            try
            {
                if (!_policyFetched) _policyFetched = FetchPolicy();
                FlushQueue();
            }
            finally
            {
                System.Threading.Interlocked.Exchange(ref _syncRunning, 0);
            }
        }

        // GET /system -> xotira + policy.json. true — policy olindi.
        private static bool FetchPolicy()
        {
            try
            {
                using (WebResponse response = CreateRequest(AgentSystemUrl, "GET", AgentTimeoutMs).GetResponse())
                using (var reader = new StreamReader(response.GetResponseStream(), Encoding.UTF8))
                {
                    // Real /system: {"blockMessage","isBlockIfOffline","whatsapp","telegram","outlook","extensions"}.
                    // isBlockIfOffline kelmasa (boshqa shakl) eski to'g'ri policy qoladi.
                    JObject json = JObject.Parse(reader.ReadToEnd());
                    if (json["isBlockIfOffline"]?.Type != JTokenType.Boolean) return false;

                    AgentPolicy policy = json.ToObject<AgentPolicy>();
                    _policy = policy;
                    SaveCachedPolicy(policy);
                    return true;
                }
            }
            catch
            {
                return false;
            }
        }

        private static HttpWebRequest CreateRequest(string url, string method, int timeoutMs)
        {
            var http = (HttpWebRequest)WebRequest.Create(url);
            http.Method = method;
            http.Headers["Authorization"] = "Bearer " + AgentToken;
            http.Timeout = timeoutMs;
            http.ReadWriteTimeout = timeoutMs;
            http.Proxy = null;
            return http;
        }

        // POST /outlook, multipart/form-data. isBlocked doim false: add-in o'zi hech narsani bloklamaydi.
        private static HttpWebRequest PostMail(OutgoingMail mail, int timeoutMs)
        {
            HttpWebRequest http = CreateRequest(AgentOutlookUrl, "POST", timeoutMs);
            string boundary = "----proflow" + Guid.NewGuid().ToString("N");
            http.ContentType = "multipart/form-data; boundary=" + boundary;

            using (var body = new MemoryStream())
            {
                WriteField(body, boundary, "userData", JsonConvert.SerializeObject(mail.UserData));
                WriteField(body, boundary, "isBlocked", "false");

                foreach (MailFile file in mail.Files ?? new List<MailFile>())
                {
                    WriteText(body, "--" + boundary + "\r\n"
                        + "Content-Disposition: form-data; name=\"files\"; filename=\"" + file.Id + "\"\r\n"
                        + "Content-Type: application/octet-stream\r\n\r\n");
                    byte[] content = file.Content ?? new byte[0];
                    body.Write(content, 0, content.Length);
                    WriteText(body, "\r\n");
                }

                WriteText(body, "--" + boundary + "--\r\n");

                http.ContentLength = body.Length;
                using (Stream stream = http.GetRequestStream())
                    body.WriteTo(stream);
            }
            return http;
        }

        // Multipart'da satr oxiri aynan "\r\n" bo'lishi shart.
        private static void WriteField(Stream s, string boundary, string name, string value)
        {
            WriteText(s, "--" + boundary + "\r\n"
                + "Content-Disposition: form-data; name=\"" + name + "\"\r\n\r\n"
                + value + "\r\n");
        }

        private static void WriteText(Stream s, string text)
        {
            byte[] bytes = Encoding.UTF8.GetBytes(text);
            s.Write(bytes, 0, bytes.Length);
        }

        // Disk nusxasi faqat keyingi start uchun: agent o'chiq holda Outlook ochilsa ham policy ma'lum bo'lsin.
        private static void SaveCachedPolicy(AgentPolicy policy)
        {
            Directory.CreateDirectory(AddInDataDir);
            File.WriteAllText(PolicyCachePath, JsonConvert.SerializeObject(policy));
        }

        // Faqat startda chaqiriladi. Kesh yo'q yoki buzilgan — default: nazorat yoqilgan, navbat yo'q.
        private static AgentPolicy LoadCachedPolicy()
        {
            try
            {
                if (File.Exists(PolicyCachePath))
                    return JsonConvert.DeserializeObject<AgentPolicy>(File.ReadAllText(PolicyCachePath)) ?? new AgentPolicy();
            }
            catch { }
            return new AgentPolicy();
        }

        // Fayl nomi vaqtdan boshlanadi: nom bo'yicha saralash = yuborilish tartibi.
        // .tmp -> .json: FlushQueue yarim yozilgan faylni olmasin.
        // Fayl: {"userData":{...},"files":[{"id","content"(base64)}]}. userData.DateTime — asl yuborish vaqti.
        private static void QueueOffline(OutgoingMail payload)
        {
            try
            {
                Directory.CreateDirectory(OfflineQueueDir);
                string name = DateTime.Now.ToString("yyyyMMddHHmmssfff") + "_" + Guid.NewGuid().ToString("N");
                string tempPath = Path.Combine(OfflineQueueDir, name + ".tmp");
                File.WriteAllText(tempPath, JsonConvert.SerializeObject(payload));
                File.Move(tempPath, Path.Combine(OfflineQueueDir, name + ".json"));
            }
            catch { }
        }

        // Agent o'chiq paytda ketgan xatlarni eskisidan boshlab yuboradi — tizimda ko'rinishi uchun.
        // Xatlar allaqachon ketgan: javobdagi block o'qilmaydi.
        private static void FlushQueue()
        {
            try
            {
                if (!Directory.Exists(OfflineQueueDir)) return;

                string[] files = Directory.GetFiles(OfflineQueueDir, "*.json");
                Array.Sort(files, StringComparer.Ordinal);

                foreach (string file in files)
                    if (!SendQueued(file)) break;
            }
            catch { }
        }

        // false — agent yo'q yoki xato: to'xtaymiz, qolganlari keyingi safar (tartib buzilmaydi).
        // isBlocked=false: xat bloklanmagan, haqiqatan ketgan.
        private static bool SendQueued(string file)
        {
            OutgoingMail mail;
            try { mail = JsonConvert.DeserializeObject<OutgoingMail>(File.ReadAllText(file)); }
            catch (JsonException) { mail = null; }
            catch { return false; }

            // Buzuq yoki eski formatdagi ({"sender",...}) fayl — chetga olinadi, navbat tiqilib qolmasin.
            if (mail == null || mail.UserData == null)
            {
                try { File.Move(file, file + ".bad"); } catch { }
                return true;
            }

            try
            {
                PostMail(mail, QueuedTimeoutMs).GetResponse().Dispose();
                File.Delete(file);
                return true;
            }
            catch (WebException ex) when (ex.Response is HttpWebResponse r && r.StatusCode == HttpStatusCode.BadRequest)
            {
                // 400 — fayl buzuq: chetga olinadi, navbat tiqilib qolmasin.
                ex.Response.Dispose();
                File.Move(file, file + ".bad");
                return true;
            }
            catch
            {
                return false;
            }
        }

        // Real: agent /outlook ga kelgan multipart'ni backend'ga (/api/client/data/email) uzatadi, shuning uchun
        // add-in backend kontrakti shaklida yuboradi: userData (JSON) + isBlocked + files (filename = Files[].Id).
        // Shakl real agentning xato javoblaridan aniqlandi (errors[]: "must have required property 'userData'").
        // Mock: mock agentning InjectorListener'i hozircha JSON kutadi — u bilan bu format ishlamaydi.
        private class OutgoingMail
        {
            [JsonProperty("userData")] public EmailUserData UserData { get; set; }
            // Faqat navbat fayli uchun; multipart'da har biri alohida "files" qismi bo'lib ketadi.
            [JsonProperty("files")] public List<MailFile> Files { get; set; }
        }

        // Nomlar ProFlow/ServerContract.cs ("email") dan. "OrginalName" imlosi real kontraktdan — tuzatmang.
        private class EmailUserData
        {
            [JsonProperty("DateTime")] public string DateTime { get; set; }   // "dd-MM-yyyy HH:mm:ss"
            [JsonProperty("Host")] public string Host { get; set; }           // TAXMIN: yuboruvchi domeni
            [JsonProperty("Protocol")] public string Protocol { get; set; }   // TAXMIN: "smtp"
            [JsonProperty("From")] public string From { get; set; }
            [JsonProperty("To")] public string To { get; set; }
            [JsonProperty("Subject")] public string Subject { get; set; }
            [JsonProperty("Message")] public string Message { get; set; }
            [JsonProperty("Files")] public List<EmailFileRef> Files { get; set; }
        }

        private class EmailFileRef
        {
            [JsonProperty("OrginalName")] public string OrginalName { get; set; }
            [JsonProperty("Id")] public string Id { get; set; }
        }

        // Id — multipart filename (asl nom emas: kirill/maxsus belgilar muammo qilmasin). byte[] JSON'da base64 bo'ladi.
        private class MailFile
        {
            [JsonProperty("id")] public string Id { get; set; }
            [JsonProperty("content")] public byte[] Content { get; set; }
        }

        // GET /system javobi va policy.json keshi. Nomlar real agentdan — o'zgartirmang.
        private class AgentPolicy
        {
            [JsonProperty("isBlockIfOffline")] public bool IsBlockIfOffline { get; set; }
            // Kesh yo'q / maydon kelmasa true: nazorat yoqilgan deb hisoblanadi.
            [JsonProperty("outlook")] public bool Outlook { get; set; } = true;
            [JsonProperty("blockMessage")] public string BlockMessage { get; set; }
            [JsonProperty("extensions")] public string Extensions { get; set; }
        }

        private class AgentReply
        {
            [JsonProperty("block")] public bool Block { get; set; }
            [JsonIgnore] public bool AgentUnreachable { get; set; }
        }

        // COM xususiyatlari kutilmaganda exception tashlaydi.
        private static T SafeGet<T>(Func<T> getter)
        {
            try { return getter(); }
            catch { return default(T); }
        }

        // Ism yoki ichki Exchange manzili ("/O=...") email emasligini ajratadi.
        private static bool IsEmail(string s)
        {
            try { return new System.Net.Mail.MailAddress(s).Address == s; }
            catch { return false; }
        }

        private static bool IsInternalOutlookAddress(string s)
        {
            return s != null
                && s.StartsWith("outlook_", StringComparison.OrdinalIgnoreCase)
                && s.EndsWith("@outlook.com", StringComparison.OrdinalIgnoreCase);
        }

        private static bool IsRealEmail(string s)
        {
            return IsEmail(s) && !IsInternalOutlookAddress(s);
        }

        private void ThisAddIn_Shutdown(object sender, System.EventArgs e)
        {
        }

        #region VSTO generated code

        /// <summary>
        /// Required method for Designer support - do not modify
        /// the contents of this method with the code editor.
        /// </summary>
        private void InternalStartup()
        {
            this.Startup += new System.EventHandler(ThisAddIn_Startup);
            this.Shutdown += new System.EventHandler(ThisAddIn_Shutdown);
        }

        #endregion
    }
}
