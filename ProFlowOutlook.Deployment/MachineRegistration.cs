using Microsoft.Win32;

namespace ProFlowOutlook.Deployment
{
    // HKLM Addins kaliti: Outlook add-in'ni hamma foydalanuvchi uchun shu yerdan topadi.
    public static class MachineRegistration
    {
        // 64-bit va 32-bit Office uchun ikkala ko'rinishga yozamiz.
        private static readonly RegistryView[] Views = { RegistryView.Registry64, RegistryView.Registry32 };

        public static void Register()
        {
            foreach (RegistryView view in Views)
            {
                using (RegistryKey hklm = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, view))
                    Write(hklm);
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

        public static void Write(RegistryKey root)
        {
            using (RegistryKey key = root.CreateSubKey(AddInInfo.AddinsKey))
            {
                key.SetValue("FriendlyName", "ProFlowOutlook");
                key.SetValue("Description", "Yuborilayotgan xatlarni tekshiradi");
                key.SetValue("LoadBehavior", 3, RegistryValueKind.DWord);   // 3 = Outlook bilan birga yuklanadi
                key.SetValue("Manifest", AddInInfo.ManifestUrl);
            }
        }
    }
}