using System;
using ProFlowOutlook.Deployment;
using WixToolset.Dtf.WindowsInstaller;

namespace ProFlowOutlook.CustomActions
{
    // MSI va Deployment kutubxonasi orasidagi yupqa qatlam. O'rnatish mantig'i bu yerda yo'q.
    // Hammasi "deferred" bo'lib, SYSTEM nomidan ishlaydi: MSI property'larini o'qiy olmaydi,
    // faqat .wxs bergan CustomActionData ni ko'radi (ZIP=...;CER=...).
    public static class CustomActions
    {
        [CustomAction]
        public static ActionResult InstallAddIn(Session session)
        {
            return Run(session, "install", installer => InstallOrKeep(session, installer));
        }

        // Yangi MSI eskisining ustiga o'rnatilganda. Ish install bilan bir xil:
        // fayllar almashtiriladi. Alohida nom MSI logida nima bo'lganini ko'rsatadi.
        [CustomAction]
        public static ActionResult UpdateAddIn(Session session)
        {
            return Run(session, "update", installer => InstallOrKeep(session, installer));
        }

        [CustomAction]
        public static ActionResult UninstallAddIn(Session session)
        {
            bool force = session.CustomActionData.TryGetValue("FORCE", out string value) && value == "1";
            return Run(session, "uninstall", installer => installer.Uninstall(force));
        }

        private static void InstallOrKeep(Session session, AddInInstaller installer)
        {
            string zip = session.CustomActionData["ZIP"];
            string cer = session.CustomActionData["CER"];

            // Add-in zip orqali MSI'dagidan yangiroq versiyaga o'tgan bo'lishi mumkin.
            // Repair uni eskisiga qaytarmasin: fayllar qoladi, faqat registry tiklanadi.
            Version? installed = AddInStatus.Read().InstalledVersion;
            if (installed != null && installed > AddInPackage.Open(zip).Version)
                installer.Repair();
            else
                installer.Install(zip, cer);
        }

        // Exception MSI'ga chiqib ketmasligi kerak: logga yozamiz, foydalanuvchiga ko'rsatamiz
        // va Failure qaytaramiz. Shunda MSI o'z o'zgarishlarini ortga qaytaradi.
        private static ActionResult Run(Session session, string name, Action<AddInInstaller> action)
        {
            try
            {
                session.Log("ProFlowOutlook: {0} boshlandi", name);
                action(new AddInInstaller(text => session.Log("ProFlowOutlook: {0}", text)));
                return ActionResult.Success;
            }
            catch (Exception ex)
            {
                session.Log("ProFlowOutlook XATO: {0}", ex);
                using (var record = new Record(0))
                {
                    record.FormatString = "ProFlowOutlook: " + ex.Message;
                    session.Message(InstallMessage.Error, record);
                }
                return ActionResult.Failure;
            }
        }
    }
}