using System;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Xml.Linq;

namespace dataMasking
{
    internal static class LegacyWord
    {
        // Use a private Word automation instance only for legacy formats. Convert the in-memory
        // Flat OPC XML without saving a plaintext intermediate DOCX beside the original.
        internal static Task<byte[]> ReadAsync(string path, CancellationToken token)
        {
            var completion = new TaskCompletionSource<byte[]>(TaskCreationOptions.RunContinuationsAsynchronously);
            var worker = new Thread(() =>
            {
                try
                {
                    token.ThrowIfCancellationRequested();
                    var data = ConvertFile(path);
                    token.ThrowIfCancellationRequested();
                    completion.TrySetResult(data);
                }
                catch (OperationCanceledException) { completion.TrySetCanceled(); }
                catch (Exception ex) { completion.TrySetException(ex); }
            }) { IsBackground = true };
            worker.SetApartmentState(ApartmentState.STA);
            worker.Start();
            return completion.Task;
        }

        private static byte[] ConvertFile(string path)
        {
            Type type = Type.GetTypeFromProgID("Word.Application");
            if (type == null) throw new InvalidOperationException("DOC 和 RTF 需安装 Microsoft Word，也可先另存为 DOCX。");
            bool rtf = Path.GetExtension(path).Equals(".rtf", StringComparison.OrdinalIgnoreCase);
            byte[] magic = rtf ? Encoding.ASCII.GetBytes(@"{\rtf") : new byte[] { 208, 207, 17, 224, 161, 177, 26, 225 };
            using (var file = File.OpenRead(path))
            {
                var bytes = new byte[magic.Length];
                if (file.Read(bytes, 0, bytes.Length) != bytes.Length || !bytes.SequenceEqual(magic))
                    throw new InvalidDataException("文件内容与扩展名不符，请先用 Word 另存为 DOCX。");
            }
            dynamic word = Activator.CreateInstance(type);
            dynamic doc = null;
            bool owned = false;
            try
            {
                if (word.Visible || word.Documents.Count != 0)
                    throw new InvalidOperationException("无法单独启动 Word，请将文档另存为 DOCX。");
                owned = true;
                word.DisplayAlerts = 0;
                word.AutomationSecurity = 3; // msoAutomationSecurityForceDisable
                bool links = word.Options.UpdateLinksAtOpen;
                try
                {
                    word.Options.UpdateLinksAtOpen = false;
                    doc = word.Documents.Open(FileName: path, ConfirmConversions: false, ReadOnly: true,
                        AddToRecentFiles: false, PasswordDocument: "", PasswordTemplate: "", Visible: false,
                        Format: rtf ? 3 : 1, NoEncodingDialog: true);
                }
                finally { word.Options.UpdateLinksAtOpen = links; }
                string xml = doc.WordOpenXML;
                XNamespace pkg = "http://schemas.microsoft.com/office/2006/xmlPackage";
                using (var flat = new MemoryStream(Encoding.UTF8.GetBytes(xml)))
                using (var result = new MemoryStream())
                {
                    var root = WordFile.Parse(flat);
                    using (var zip = new ZipArchive(result, ZipArchiveMode.Create, true))
                    {
                        foreach (var part in root.Elements(pkg + "part"))
                        {
                            var data = part.Element(pkg + "xmlData");
                            if (data != null)
                                OfficeXml.Put(zip, ((string)part.Attribute(pkg + "name")).TrimStart('/'), data.Elements().First());
                        }
                    }
                    return result.ToArray();
                }
            }
            finally
            {
                try
                {
                    if ((object)doc != null) { doc.Close(0); Marshal.FinalReleaseComObject((object)doc); }
                }
                finally
                {
                    if (owned) word.Quit(0);
                    Marshal.FinalReleaseComObject((object)word);
                }
            }
        }
    }
}
