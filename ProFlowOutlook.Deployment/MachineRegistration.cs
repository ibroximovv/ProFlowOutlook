using System;
using Microsoft.Win32;

namespace ProFlowOutlook.Deployment
{
    // HKLM Addins kaliti: Outlook add-in'ni hamma foydalanuvchi uchun shu yerdan topadi.
    public static class MachineRegistration
    {
        // 64-bit va 32-bit Office uchun ikkala ko'rinishga yozamiz.
        private static readonly RegistryView[] Views = { RegistryView.Registry64, RegistryView.Registry32 };

        // Fayllar joyiga qo'yilgandan keyin chaqiriladi: versiya o'rnatilgan .vsto dan olinadi.
        public static void Register()
        {
            Version version = VstoManifest.ReadVersion(AddInInfo.InstalledVstoPath);
            foreach (RegistryView view in Views)
            {
                using (RegistryKey hklm = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, view))
                    Write(hklm, version);
            }
        }

        public static void Unregister()
        {
            foreach (RegistryView view in Views)
            {
                using (RegistryKey hklm = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, view))
                    hklm.DeleteSubKeyTree(AddInInfo.AddinsKey, throwOnMissingSubKey: false);
            }
        }

        public static void Write(RegistryKey root, Version version)
        {
            using (RegistryKey key = root.CreateSubKey(AddInInfo.AddinsKey))
            {
                key.SetValue("FriendlyName", "ProFlowOutlook");
                // Outlook versiyani o'zi ko'rsatmaydi, faqat shu matnni (File > Options > Add-ins).
                key.SetValue("Description", $"Yuborilayotgan xatlarni tekshiradi (versiya {version.ToString(3)})");
                key.SetValue("LoadBehavior", 3, RegistryValueKind.DWord);   // 3 = Outlook bilan birga yuklanadi
                key.SetValue("Manifest", AddInInfo.ManifestUrl);
            }
        }
    }
}