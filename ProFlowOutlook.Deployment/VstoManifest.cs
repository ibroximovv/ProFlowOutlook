using System;
using System.IO;
using System.Linq;
using System.Xml.Linq;

namespace ProFlowOutlook.Deployment
{
    //    <asmv1:assembly xmlns = "urn:schemas-microsoft-com:asm.v2"...>
    //      < assemblyIdentity name="ProFlowOutlookAddIn.vsto" version="1.1.3.0" ... />
    //      ...
    //    </asmv1:assembly>
    public static class VstoManifest
    {
        // Diskdagi fayldan.
        public static Version ReadVersion(string vstoPath)
        {
            using (FileStream stream = File.OpenRead(vstoPath))
                return ReadVersion(stream);
        }

        // Oqimdan: zip ichidagi .vsto ni diskka ochmasdan o'qish uchun.
        public static Version ReadVersion(Stream vsto)
        {
            // LocalName: XML namespace'ni hisobga olmaymiz.
            string? version = XDocument.Load(vsto).Root?.Elements()
                .FirstOrDefault(e => e.Name.LocalName == "assemblyIdentity")
                ?.Attribute("version")?.Value;

            if (version == null)
                throw new InvalidDataException("Manifestda versiya topilmadi.");

            return new Version(version);
        }
    }
}
