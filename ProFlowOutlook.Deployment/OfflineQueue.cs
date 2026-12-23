using System;
using System.Collections.Generic;
using System.IO;
using Microsoft.Win32;

namespace ProFlowOutlook.Deployment
{
    // Agent o'chiq paytda ketgan xatlarning agentga hali yetmagan nusxalari.
    // Add-in o'chirilsa, ular tizimda ko'rinmay qoladi.
    public static class OfflineQueue
    {
        private const string ProfileListKey = @"SOFTWARE\Microsoft\Windows NT\CurrentVersion\ProfileList";

        // Kompyuterdagi hamma profillar bo'yicha, hozir kirmagan foydalanuvchilar ham.
        public static int CountAll()
        {
            int count = 0;
            foreach (string profileDir in GetProfileDirs())
                count += Count(profileDir);
            return count;
        }

        public static int Count(string profileDir)
        {
            string queue = Path.Combine(profileDir, @"AppData\Local\ProFlowOutlook\queue");

            // .tmp - yozib tugatilmagan fayl, add-in ham uni yubormaydi.
            return Directory.Exists(queue) ? Directory.GetFiles(queue, "*.json").Length : 0;
        }

        private static List<string> GetProfileDirs()
        {
            var dirs = new List<string>();
            using (RegistryKey hklm = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, RegistryView.Registry64))
            using (RegistryKey? list = hklm.OpenSubKey(ProfileListKey))
            {
                if (list == null)
                    return dirs;

                foreach (string sid in list.GetSubKeyNames())
                {
                    using (RegistryKey? profile = list.OpenSubKey(sid))
                    {
                        if (profile?.GetValue("ProfileImagePath") is string dir)
                            dirs.Add(Environment.ExpandEnvironmentVariables(dir));
                    }
                }
            }
            return dirs;
        }
    }
}