using System;
using System.Diagnostics;
using System.Security.Principal;
using Microsoft.Win32;

namespace ProFlowOutlook.Deployment
{
    // O'rnatishdan oldingi tekshiruvlar. Hech narsani o'zgartirmaydi.
    public static class Prerequisites
    {
        // Program Files, HKLM va LocalMachine sertifikatlariga faqat admin yozadi.
        public static void RequireAdmin()
        {
            using (WindowsIdentity identity = WindowsIdentity.GetCurrent())
            {
                if (!new WindowsPrincipal(identity).IsInRole(WindowsBuiltInRole.Administrator))
                    throw new InvalidOperationException("Admin huquqi kerak (Run as administrator).");
            }
        }

        // Outlook ochiq bo'lsa add-in dll'lari band bo'ladi. Uni o'zimiz yopmaymiz.
        public static void RequireOutlookClosed()
        {
            Process[] running = Process.GetProcessesByName("OUTLOOK");
            foreach (Process p in running)
                p.Dispose();

            if (running.Length > 0)
                throw new InvalidOperationException("Outlook ochiq. Uni yopib, qayta ishga tushiring.");
        }

        // VSTO runtime: v4R - alohida o'rnatilgan, v4 - Office bilan kelgan.
        public static bool IsVstoRuntimeInstalled()
        {
            foreach (RegistryView view in new[] { RegistryView.Registry64, RegistryView.Registry32 })
            {
                using (RegistryKey hklm = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, view))
                {
                    foreach (string name in new[] { "v4R", "v4" })
                    {
                        using (RegistryKey? key = hklm.OpenSubKey(@"SOFTWARE\Microsoft\VSTO Runtime Setup\" + name))
                        {
                            if (key?.GetValue("Version") != null)
                                return true;
                        }
                    }
                }
            }
            return false;
        }
    }
}