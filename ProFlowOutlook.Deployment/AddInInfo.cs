using System;
using System.IO;

namespace ProFlowOutlook.Deployment
{
    public static class AddInInfo
    {
        public const string Id = "ProFlowOutlookAddIn";
        public const string VstoFileName = Id + ".vsto";

        public const string AddinsKey = @"SOFTWARE\Microsoft\Office\Outlook\Addins\" + Id;

        // C:\Program Files\ProFlowOutlook
        public static string TargetDir => Path.Combine(ProgramFiles64, "ProFlowOutlook");

        public static string InstalledVstoPath => Path.Combine(TargetDir, VstoFileName);

        // Outlook o'qiydigan manzil. |vstolocal: ClickOnce keshisiz, aynan shu papkadan yuklash.
        public static string ManifestUrl =>
            "file:///" + InstalledVstoPath.Replace('\\', '/') + "|vstolocal";

        // 32-bit jarayonda SpecialFolder.ProgramFiles "Program Files (x86)" ni beradi.
        // ProgramW6432 esa doim 64-bit papkani ko'rsatadi.
        private static string ProgramFiles64 =>
            Environment.GetEnvironmentVariable("ProgramW6432")
            ?? Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles);

    }
}
