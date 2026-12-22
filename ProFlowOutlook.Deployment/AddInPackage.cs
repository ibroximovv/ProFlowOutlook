using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;

namespace ProFlowOutlook.Deployment
{
    // Add-in zip paketi: ichida faqat add-in fayllari, papkasiz.
    public sealed class AddInPackage
    {
        public string ZipPath { get; }
        public Version Version { get; }
        public IReadOnlyList<string> Files { get; }

        private AddInPackage(string zipPath, Version version, IReadOnlyList<string> files)
        {
            ZipPath = zipPath;
            Version = version;
            Files = files;
        }

        // Zip'ni diskka ochmasdan o'qiydi va tarkibini tekshiradi.
        public static AddInPackage Open(string zipPath)
        {
            string fullPath = Path.GetFullPath(zipPath);

            using (ZipArchive zip = ZipFile.OpenRead(fullPath))
            {
                // Papkali nom ("a/b.dll", "..\x.dll") bo'lmasligi kerak: fayl boshqa joyga yozilib ketmasin.
                ZipArchiveEntry? bad = zip.Entries.FirstOrDefault(
                    e => e.FullName.IndexOfAny(new[] { '/', '\\', ':' }) >= 0);
                if (bad != null)
                    throw new InvalidDataException("Paketda kutilmagan yo'l: " + bad.FullName);

                ZipArchiveEntry? vsto = zip.GetEntry(AddInInfo.VstoFileName);
                if (vsto == null)
                    throw new InvalidDataException("Paketda " + AddInInfo.VstoFileName + " yo'q: " + fullPath);

                using (Stream stream = vsto.Open())
                {
                    return new AddInPackage(
                        fullPath,
                        VstoManifest.ReadVersion(stream),
                        zip.Entries.Select(e => e.FullName).ToList());
                }
            }
        }
    }
}