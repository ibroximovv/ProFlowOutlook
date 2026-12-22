using System;
using ProFlowOutlook.Deployment;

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

        default:
            Console.WriteLine("Buyruqlar: status, package <zip>");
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
}

static void PrintPackage(string zipPath)
{
    AddInPackage p = AddInPackage.Open(zipPath);
    Console.WriteLine($"Paket   : {p.ZipPath}");
    Console.WriteLine($"Versiya : {p.Version}");
    foreach (string file in p.Files)
        Console.WriteLine($"  {file}");
}