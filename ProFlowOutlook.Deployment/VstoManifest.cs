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
        // .vsto - oddiy XML. Versiya: <assembly><assemblyIdentity version="1.1.3.0" />
        public static Version ReadVersion(string vstoPath)
        {
            XElement? root = XDocument.Load(vstoPath).Root;

            // LocalName: XML namespace'ni hisobga olmaymiz.
            string? version = root?.Elements()
                .FirstOrDefault(e => e.Name.LocalName == "assemblyIdentity")
                ?.Attribute("version")?.Value;

            if (version == null)
                throw new InvalidDataException("Manifestda versiya topilmadi: " + vstoPath);

            return new Version(version);
        }
    }
}
