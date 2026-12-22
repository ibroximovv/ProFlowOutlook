using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Security.Cryptography;
using System.Security.Cryptography.Xml;
using System.Xml;
using System.Security.Cryptography.X509Certificates;

namespace ProFlowOutlook.Deployment
{
    // Add-in papkasining haqiqiyligi. Zanjir:
    //   ishonchli kalit -> .vsto imzosi -> .dll.manifest hash'i -> har bir dll hash'i
    // Bitta bayt o'zgarsa ham, begona fayl qo'shilsa ham xato beradi.
    public static class PackageSignature
    {
        private const string DsigNs = "http://www.w3.org/2000/09/xmldsig#";
        private const string AsmNs = "urn:schemas-microsoft-com:asm.v2";

        public static void Verify(string dir, RSAParameters trustedKey)
        {
            string vstoPath = Path.Combine(dir, AddInInfo.VstoFileName);
            XmlDocument vsto = LoadXml(vstoPath);
            VerifyXmlSignature(vsto, trustedKey);

            // Tekshirilgan fayllar ro'yxati. Oxirida papkada bundan boshqa fayl qolmasligi kerak.
            var verified = new HashSet<string>(StringComparer.OrdinalIgnoreCase) { AddInInfo.VstoFileName };

            foreach (string manifestName in VerifyListedFiles(dir, vsto, verified))
            {
                if (manifestName.EndsWith(".manifest", StringComparison.OrdinalIgnoreCase))
                    VerifyListedFiles(dir, LoadXml(Path.Combine(dir, manifestName)), verified);
            }

            string? extra = Directory.GetFiles(dir, "*", SearchOption.AllDirectories)
                .FirstOrDefault(f => !verified.Contains(f.Substring(dir.Length).TrimStart('\\')));
            if (extra != null)
                throw new CryptographicException("Paketda imzolanmagan fayl: " + Path.GetFileName(extra));
        }

        // .vsto kim tomonidan imzolangan: ochiq kalit imzoning ichida turadi.
        public static RSAParameters ReadSignerKey(string vstoPath)
        {
            XmlElement signature = GetSignature(LoadXml(vstoPath));
            XmlNamespaceManager ns = Namespaces(signature.OwnerDocument);
            const string key = "ds:KeyInfo/ds:KeyValue/ds:RSAKeyValue/";

            return new RSAParameters
            {
                Modulus = ReadBase64(signature, key + "ds:Modulus", ns),
                Exponent = ReadBase64(signature, key + "ds:Exponent", ns),
            };
        }

        // Imzolagan sertifikat. .vsto ichida CA zanjiri ham bo'lishi mumkin,
        // shuning uchun kaliti imzo kaliti bilan bir xil bo'lganini olamiz.
        public static X509Certificate2? ReadSignerCertificate(string vstoPath)
        {
            byte[] signerModulus = ReadSignerKey(vstoPath).Modulus!;
            XmlElement signature = GetSignature(LoadXml(vstoPath));

            foreach (XmlNode node in signature.SelectNodes(".//ds:X509Certificate", Namespaces(signature.OwnerDocument))!)
            {
                X509Certificate2 cert = CertificateTrust.Load(Convert.FromBase64String(node.InnerText));
                using (RSA? rsa = cert.GetRSAPublicKey())
                {
                    if (rsa != null && rsa.ExportParameters(false).Modulus!.SequenceEqual(signerModulus))
                        return cert;
                }
                cert.Dispose();
            }
            return null;
        }

        // Algoritm qat'iy: RSA + SHA-256. Fayl o'zi boshqa (kuchsiz) algoritm tanlay olmaydi.
        private static void VerifyXmlSignature(XmlDocument doc, RSAParameters trustedKey)
        {
            XmlElement signature = GetSignature(doc);
            XmlNamespaceManager ns = Namespaces(doc);

            byte[] expectedHash = ReadBase64(signature, "ds:SignedInfo/ds:Reference/ds:DigestValue", ns);
            byte[] signatureValue = ReadBase64(signature, "ds:SignatureValue", ns);

            var signedInfo = new XmlDocument { PreserveWhitespace = true, XmlResolver = null };
            signedInfo.LoadXml(signature.SelectSingleNode("ds:SignedInfo", ns)!.OuterXml);

            // 1. SignedInfo haqiqatan ishonchli kalit bilan imzolanganmi.
            using (RSA rsa = RSA.Create())
            {
                rsa.ImportParameters(trustedKey);
                if (!rsa.VerifyData(Canonicalize(signedInfo), signatureValue,
                        HashAlgorithmName.SHA256, RSASignaturePadding.Pkcs1))
                    throw new CryptographicException("Paket imzosi ishonchli kalitga mos emas.");
            }

            // 2. Hujjatning o'zi SignedInfo'dagi hash'ga mosmi. Imzo o'zini o'zi imzolamaydi,
            //    shuning uchun uni olib tashlaymiz. Keyin faqat tekshirilgan qism o'qiladi.
            signature.ParentNode!.RemoveChild(signature);
            if (!Sha256(Canonicalize(doc)).SequenceEqual(expectedHash))
                throw new CryptographicException("Paket manifesti o'zgartirilgan.");
        }

        // Manifestdagi har bir faylning hash'ini tekshiradi, nomlarini qaytaradi.
        private static List<string> VerifyListedFiles(string dir, XmlDocument manifest, HashSet<string> verified)
        {
            XmlNamespaceManager ns = Namespaces(manifest);
            var names = new List<string>();

            // dependencyType="install": paket bilan keladigan fayllar. Qolganlari (System va h.k.) Windows'da bor.
            foreach (XmlElement item in manifest.DocumentElement!.SelectNodes(
                "a:dependency/a:dependentAssembly[@dependencyType='install']", ns)!)
            {
                string name = item.GetAttribute("codebase");
                if (name.Length == 0 || name != Path.GetFileName(name))
                    throw new CryptographicException("Manifestda noto'g'ri fayl nomi: " + name);

                string path = Path.Combine(dir, name);
                if (!File.Exists(path))
                    throw new CryptographicException("Paketda fayl yetishmaydi: " + name);

                byte[] expected = ReadBase64(item, "a:hash/ds:DigestValue", ns);
                if (!Sha256(File.ReadAllBytes(path)).SequenceEqual(expected))
                    throw new CryptographicException("Fayl o'zgartirilgan: " + name);

                verified.Add(name);
                names.Add(name);
            }
            return names;
        }

        private static XmlElement GetSignature(XmlDocument doc)
        {
            XmlNodeList found = doc.DocumentElement!.SelectNodes("ds:Signature", Namespaces(doc))!;
            if (found.Count != 1)
                throw new CryptographicException("Manifestda bitta imzo bo'lishi kerak, topildi: " + found.Count);
            return (XmlElement)found[0]!;
        }

        // Kanonik shakl: bir xil XML doim bir xil baytlarga aylanadi, hash shundan olinadi.
        private static byte[] Canonicalize(XmlDocument doc)
        {
            var transform = new XmlDsigExcC14NTransform();
            transform.LoadInput(doc);
            using (var stream = (Stream)transform.GetOutput(typeof(Stream)))
            using (var buffer = new MemoryStream())
            {
                stream.CopyTo(buffer);
                return buffer.ToArray();
            }
        }

        private static XmlDocument LoadXml(string path)
        {
            // PreserveWhitespace: bo'sh joylar ham imzolangan.
            var doc = new XmlDocument { PreserveWhitespace = true, XmlResolver = null };
            doc.Load(path);
            return doc;
        }

        private static XmlNamespaceManager Namespaces(XmlDocument doc)
        {
            var ns = new XmlNamespaceManager(doc.NameTable);
            ns.AddNamespace("ds", DsigNs);
            ns.AddNamespace("a", AsmNs);
            return ns;
        }

        private static byte[] ReadBase64(XmlElement parent, string xpath, XmlNamespaceManager ns)
        {
            XmlNode? node = parent.SelectSingleNode(xpath, ns);
            if (node == null)
                throw new CryptographicException("Manifestda topilmadi: " + xpath);
            return Convert.FromBase64String(node.InnerText);
        }

        private static byte[] Sha256(byte[] data)
        {
            using (SHA256 sha = SHA256.Create())
                return sha.ComputeHash(data);
        }
    }
}