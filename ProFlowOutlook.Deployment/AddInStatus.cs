using System;
using System.IO;
using Microsoft.Win32;

namespace ProFlowOutlook.Deployment
{
    // Kompyuterdagi hozirgi holat. Faqat o'qiydi, admin huquqi kerak emas.
    public sealed class AddInStatus
    {
        public Version? InstalledVersion { get; private set; }
        public string? Manifest64 { get; private set; }          // 64-bit Office uchun kalit
        public string? Manifest32 { get; private set; }          // 32-bit Office uchun kalit

        public static AddInStatus Read()
        {
            return new AddInStatus
            {
                InstalledVersion = File.Exists(AddInInfo.InstalledVstoPath)
                    ? VstoManifest.ReadVersion(AddInInfo.InstalledVstoPath)
                    : null,
                Manifest64 = ReadManifest(RegistryView.Registry64),
                Manifest32 = ReadManifest(RegistryView.Registry32),
            };
        }

        // View'ni aniq beramiz: natija jarayon 32 yoki 64-bit ekaniga bog'liq bo'lmaydi.
        // Registry32 = WOW6432Node.
        private static string? ReadManifest(RegistryView view)
        {
            using (RegistryKey hklm = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, view))
            using (RegistryKey? key = hklm.OpenSubKey(AddInInfo.AddinsKey))
                return key?.GetValue("Manifest") as string;
        }
    }
}