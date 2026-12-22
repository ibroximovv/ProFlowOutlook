using System;
using ProFlowOutlook.Deployment;
using Microsoft.Win32;

// Exit code: 0 = muvaffaqiyat, 1 = xato, 2 = noto'g'ri buyruq.
string command = args.Length > 0 ? args[0].ToLowerInvariant() : "";

try
{
    switch (command)
    {
        case "status":
            PrintStatus();
            return 0;

        case "package":
            if (args.Length < 2)
            {
                Console.WriteLine("Ishlatish: package <zip yo'li>");
                return 2;
            }
            PrintPackage(args[1]);
            return 0;

        case "install":
            if(args.Length < 3)
            {
                Console.WriteLine("Ishlatish: install <zip> <cer>");
                return 2;
            }
            new AddInInstaller(Console.WriteLine).Install(args[1], args[2]);
            return 0;

        case "update":
            if (args.Length < 2)
            {
                Console.WriteLine("Ishlatish: update <zip>");
                return 2;
            }
            new AddInInstaller(Console.WriteLine).Update(args[1]);
            return 0;

        case "uninstall":
            bool force = args.Length > 1 && args[1] == "--force";
            if (args.Length > 1 && !force)
            {
                Console.WriteLine("Ishlatish: uninstall [--force]");
                return 2;
            }
            new AddInInstaller(Console.WriteLine).Uninstall(force);
            return 0;

        default:
            Console.WriteLine("Buyruqlar: status, package <zip>, install <zip> <cer>, update <zip>, uninstall [--force]");
            return 2;
    }
}
catch (Exception ex)
{
    Console.Error.WriteLine("XATO: " + ex.Message);
    return 1;
}

static void PrintStatus()
{
    AddInStatus s = AddInStatus.Read();
    Console.WriteLine($"Papka        : {AddInInfo.TargetDir}");
    Console.WriteLine($"Versiya      : {s.InstalledVersion?.ToString() ?? "o'rnatilmagan"}");
    Console.WriteLine($"HKLM 64-bit  : {s.Manifest64 ?? "yo'q"}");
    Console.WriteLine($"HKLM 32-bit  : {s.Manifest32 ?? "yo'q"}");

    foreach (string sid in UserRegistration.GetLoadedUserSids())
    {
        using (RegistryKey? root = Registry.Users.OpenSubKey(sid))
            Console.WriteLine($"Policy       : {sid} {(root != null && UserRegistration.IsPolicySet(root) ? "bor" : "yo'q")}");
    }
}

static void PrintPackage(string zipPath)
{
    AddInPackage p = AddInPackage.Open(zipPath);
    Console.WriteLine($"Paket   : {p.ZipPath}");
    Console.WriteLine($"Versiya : {p.Version}");
    foreach (string file in p.Files)
        Console.WriteLine($"  {file}");
}