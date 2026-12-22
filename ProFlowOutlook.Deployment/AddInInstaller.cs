using System;
using System.Collections.Generic;
using System.IO;
using System.Security.Cryptography;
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
            CheckEnvironment();

            AddInPackage package = AddInPackage.Open(zipPath);
            Version? installed = AddInStatus.Read().InstalledVersion;
            if (installed != null && installed > package.Version)
                throw new InvalidOperationException(
                    $"O'rnatilgan versiya ({installed}) paketdagidan ({package.Version}) yangi.");

            // 2. Sertifikat Outlook add-in'ni yuklashidan oldin ishonchli bo'lishi kerak.
            RSAParameters trustedKey;
            using (X509Certificate2 cert = CertificateTrust.Load(cerPath))
            using (RSA? rsa = cert.GetRSAPublicKey())
            {
                if (rsa == null)
                    throw new InvalidOperationException("Sertifikat RSA emas: " + cerPath);

                trustedKey = rsa.ExportParameters(includePrivateParameters: false);
                CertificateTrust.Install(cert);
                _log($"Sertifikat: {cert.Subject} {cert.Thumbprint}");
            }

            // 3. Fayllar va registry.
            Deploy(package, trustedKey, isNew: installed == null);
            _log($"O'rnatildi: {package.Version}");
        }

        // Faqat zip bilan yangilash: MSI ham, .cer ham kerak emas.
        public void Update(string zipPath)
        {
            CheckEnvironment();

            Version? installed = AddInStatus.Read().InstalledVersion;
            if (installed == null)
                throw new InvalidOperationException("Add-in o'rnatilmagan. Avval install bajaring.");

            AddInPackage package = AddInPackage.Open(zipPath);
            if (package.Version <= installed)
                throw new InvalidOperationException(
                    $"Paket versiyasi ({package.Version}) o'rnatilgandan ({installed}) katta emas.");

            // Yangi paketni o'rnatilgan add-in'ni imzolagan kalit imzolagan bo'lishi shart.
            // O'rnatilgan nusxaga ishonamiz: Program Files'ga faqat admin yozadi.
            RSAParameters trustedKey = PackageSignature.ReadSignerKey(AddInInfo.InstalledVstoPath);

            Deploy(package, trustedKey, isNew: false);
            _log($"Yangilandi: {installed} -> {package.Version}");
        }

        private void CheckEnvironment()
        {
            Prerequisites.RequireAdmin();
            Prerequisites.RequireOutlookClosed();
            if (!Prerequisites.IsVstoRuntimeInstalled())
                _log("OGOHLANTIRISH: VSTO runtime topilmadi, usiz add-in yuklanmaydi.");
        }

        // Install va Update uchun umumiy qism. Xato bo'lsa, avvalgi fayllar qaytariladi.
        private void Deploy(AddInPackage package, RSAParameters trustedKey, bool isNew)
        {
            var swap = new FolderSwap(AddInInfo.TargetDir);
            try
            {
                swap.Prepare(package.ZipPath);

                // Zip'ni emas, ochilgan nusxani tekshiramiz: Program Files'dagi nusxani
                // tekshiruvdan keyin oddiy foydalanuvchi almashtirib qo'ya olmaydi.
                PackageSignature.Verify(swap.NewDir, trustedKey);
                if (VstoManifest.ReadVersion(Path.Combine(swap.NewDir, AddInInfo.VstoFileName)) != package.Version)
                    throw new InvalidDataException("Paket o'rnatish paytida o'zgardi.");
                _log("Imzo tekshirildi.");

                swap.Apply();
                _log($"Fayllar: {AddInInfo.TargetDir}");

                MachineRegistration.Register();
                _log("HKLM kalitlari yozildi.");

                RegisterUsers();
            }
            catch
            {
                swap.Rollback();
                if (isNew)
                    MachineRegistration.Unregister();
                throw;
            }

            swap.Commit();
        }

        // Hozir tizimga kirgan har bir foydalanuvchiga policy yozadi.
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