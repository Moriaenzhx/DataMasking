using System.IO.Compression;
using System.Xml.Linq;

namespace dataMasking
{
    internal static class OfficeXml
    {
        internal static void Put(ZipArchive zip, string name, XElement root)
        {
            using (var part = zip.CreateEntry(name, CompressionLevel.Optimal).Open())
                root.Save(part, SaveOptions.DisableFormatting);
        }
    }
}
