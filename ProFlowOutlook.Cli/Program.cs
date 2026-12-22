using System;
using ProFlowOutlook.Deployment;

string command = args.Length > 0 ? args[0].ToLowerInvariant() : "";

try
{
    switch (command)
    {
        case "status":
            PrintStatus();
            return 0;

        default:
            Console.WriteLine("Buyruqlar: status");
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