using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using Microsoft.Win32;

namespace ProFlowOutlook.Deployment
{
    // Foydalanuvchi registry'sidagi qism. root = HKEY_USERS\<SID>.
    // Alohida klass: keyin agent yangi foydalanuvchi kirganda Apply'ni o'zi chaqira oladi.
    public static class UserRegistration
    {
        private const string ResiliencyKey = @"Software\Microsoft\Office\16.0\Outlook\Resiliency\";
        private const string PolicyKey = @"Software\Policies\Microsoft\Office\16.0\Outlook\Resiliency\AddinList";

        // Hozir registry'si yuklangan (tizimga kirgan) odamlar. Hech kim kirmagan bo'lsa, ro'yxat bo'sh.
        // S-1-5-21-: lokal/domen, S-1-12-1-: Microsoft Entra ID (Azure AD).
        public static IReadOnlyList<string> GetLoadedUserSids()
        {
            return Registry.Users.GetSubKeyNames()
                .Where(s => s.StartsWith("S-1-5-21-", StringComparison.Ordinal)
                         || s.StartsWith("S-1-12-1-", StringComparison.Ordinal))
                .Where(s => !s.EndsWith("_Classes", StringComparison.OrdinalIgnoreCase))
                .ToList();
        }

        public static void Apply(RegistryKey root)
        {
            // "1" = doim yoqilgan: foydalanuvchi ham, Outlook'ning o'zi ham add-in'ni o'chira olmaydi.
            using (RegistryKey key = root.CreateSubKey(PolicyKey))
                key.SetValue(AddInInfo.Id, "1");

            ClearDisabledState(root);
        }

        public static void Remove(RegistryKey root)
        {
            // Faqat o'z qiymatimiz: AddinList'da boshqa add-in'lar ham bo'lishi mumkin.
            using (RegistryKey? key = root.OpenSubKey(PolicyKey, writable: true))
                key?.DeleteValue(AddInInfo.Id, throwOnMissingValue: false);

            ClearDisabledState(root);
        }

        public static bool IsPolicySet(RegistryKey root)
        {
            using (RegistryKey? key = root.OpenSubKey(PolicyKey))
                return key?.GetValue(AddInInfo.Id) as string == "1";
        }

        // Add-in ilgari yuklanmay qolgan bo'lsa, Outlook uni o'chirilgan deb eslab qoladi.
        public static void ClearDisabledState(RegistryKey root)
        {
            // HKCU Addins kaliti (masalan Visual Studio qoldig'i) HKLM'dagidan ustun turadi.
            root.DeleteSubKeyTree(AddInInfo.AddinsKey, throwOnMissingSubKey: false);

            foreach (string list in new[] { "DisabledItems", "CrashingAddinList" })
            {
                using (RegistryKey? key = root.OpenSubKey(ResiliencyKey + list, writable: true))
                {
                    if (key == null)
                        continue;

                    // Boshqa add-in'larning qiymatlariga tegmaymiz.
                    foreach (string name in key.GetValueNames())
                    {
                        if (MentionsAddIn(name, key.GetValue(name)))
                            key.DeleteValue(name);
                    }
                }
            }
        }

        // DisabledItems'da add-in nomi UTF-16 binary ichida turadi.
        private static bool MentionsAddIn(string name, object? data)
        {
            string text = data is byte[] bytes ? Encoding.Unicode.GetString(bytes) : data?.ToString() ?? "";
            return (name + " " + text).IndexOf(AddInInfo.Id, StringComparison.OrdinalIgnoreCase) >= 0;
        }
    }
}