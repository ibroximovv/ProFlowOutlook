using System;
using System.Collections.Generic;
using System.Security.Cryptography.X509Certificates;
using Microsoft.Win32;

namespace ProFlowOutlook.Deployment
{
    // Qadamlarni tartib bilan bajaradi. Cli, MSI va agent shu klassni chaqiradi.
    public sealed class AddInInstaller
    {
        private readonly Action<string> _log;

        public AddInInstaller(Action<string> log)
        {
            _log = log;
        }

        public void Install(string zipPath, string cerPath)
        {
            // 1. Tekshiruvlar: bu yerda xato bo'lsa, kompyuterda hech narsa o'zgarmagan bo'ladi.
            Prerequisites.RequireAdmin();
            Prerequisites.RequireOutlookClosed();
            if (!Prerequisites.IsVstoRuntimeInstalled())
                _log("OGOHLANTIRISH: VSTO runtime topilmadi, usiz add-in yuklanmaydi.");

            AddInPackage package = AddInPackage.Open(zipPath);
            Version? installed = AddInStatus.Read().InstalledVersion;
            if (installed != null && installed > package.Version)
                throw new InvalidOperationException(
                    $"O'rnatilgan versiya ({installed}) paketdagidan ({package.Version}) yangi.");

            // 2. Sertifikat Outlook add-in'ni yuklashidan oldin ishonchli bo'lishi kerak.
            using (X509Certificate2 cert = CertificateTrust.Load(cerPath))
            {
                CertificateTrust.Install(cert);
                _log($"Sertifikat: {cert.Subject} {cert.Thumbprint}");
            }

            // 3. Fayllar va registry. Xato bo'lsa, avvalgi fayllar qaytariladi.
            var swap = new FolderSwap(AddInInfo.TargetDir);
            try
            {
                swap.Prepare(package.ZipPath);
                swap.Apply();
                _log($"Fayllar: {AddInInfo.TargetDir}");

                MachineRegistration.Register();
                _log("HKLM kalitlari yozildi.");

                RegisterUsers();
            }
            catch
            {
                swap.Rollback();
                if (installed == null)
                    MachineRegistration.Unregister();
                throw;
            }

            swap.Commit();
            _log($"O'rnatildi: {package.Version}");
        }

        private void RegisterUsers()
        {
            IReadOnlyList<string> sids = UserRegistration.GetLoadedUserSids();
            if (sids.Count == 0)
                _log("Tizimga hech kim kirmagan: foydalanuvchi policy'si yozilmadi.");

            foreach (string sid in sids)
            {
                using (RegistryKey? root = Registry.Users.OpenSubKey(sid, writable: true))
                {
                    if (root == null)
                        continue;
                    UserRegistration.Apply(root);
                    _log($"Policy: {sid}");
                }
            }
        }
    }
}