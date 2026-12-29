using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Xml;
using System.Xml.Linq;

namespace dataMasking
{
    // Build a new package from the supported story and formatting parts. Never copy an
    // original ZIP wholesale: comments, previews, linked files and revisions can contain originals.
    internal static class WordFile
    {
        private static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        private static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        private static readonly XNamespace Rel = "http://schemas.openxmlformats.org/package/2006/relationships";
        private static readonly XNamespace Ct = "http://schemas.openxmlformats.org/package/2006/content-types";
        private const string Content = "application/vnd.openxmlformats-officedocument.wordprocessingml.";
        private const int MaxXml = 32000000;
        private static readonly HashSet<string> Removed = new HashSet<string>(new[] {
            "del", "delText", "moveFrom", "instrText", "delInstrText", "fldChar", "dataBinding", "sdtPr", "sdtEndPr",
            "commentRangeStart", "commentRangeEnd", "commentReference", "annotationRef", "bookmarkStart", "bookmarkEnd",
            "altChunk", "docVar", "attachedTemplate", "customXmlPr", "smartTagPr", "subDoc", "docPartObj",
            "formData", "tblCaption", "tblDescription", "numPicBullet", "lvlPicBulletId", "proofErr"
        });
        private static readonly HashSet<string> Objects = new HashSet<string>(new[] { "drawing", "pict", "object", "background" });

        internal static XElement Parse(Stream stream)
        {
            var settings = new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null,
                MaxCharactersInDocument = MaxXml, IgnoreComments = true, IgnoreProcessingInstructions = true };
            using (var reader = XmlReader.Create(stream, settings)) return XElement.Load(reader, LoadOptions.PreserveWhitespace);
        }

        private static void Simplify(XElement root, ref int objects)
        {
            foreach (var alternate in root.Descendants().Where(e => e.Name.LocalName == "AlternateContent").ToList())
            {
                var branch = alternate.Elements().FirstOrDefault();
                if (branch == null) alternate.Remove();
                else alternate.ReplaceWith(branch.Elements().ToList());
            }
            foreach (var e in root.Descendants().Where(e => e.Name.Namespace == W &&
                (Removed.Contains(e.Name.LocalName) || e.Name.LocalName.EndsWith("Change", StringComparison.Ordinal))).ToList())
                e.Remove();
            foreach (var obj in root.Descendants().Where(e => e.Name.Namespace == W && Objects.Contains(e.Name.LocalName)).ToList())
            {
                if (obj.Parent == null) continue;
                var boxes = obj.Descendants(W + "txbxContent").SelectMany(box => box.Descendants(W + "p"))
                    .Select(p => String.Concat(p.Descendants(W + "t").Select(t => t.Value))).Where(s => s.Length > 0).ToList();
                if (boxes.Count == 0) objects++;
                if (obj.Parent.Name == W + "r")
                    obj.ReplaceWith(new XElement(W + "t", boxes.Count == 0 ? "[对象已移除]" : String.Join(" ", boxes)));
                else obj.Remove();
            }
            foreach (var e in root.Descendants().Where(e => e.Name.Namespace == W &&
                new[] { "hyperlink", "fldSimple", "ins", "moveTo", "smartTag", "customXml", "sdt", "sdtContent" }.Contains(e.Name.LocalName))
                .Reverse().ToList())
                e.ReplaceWith(e.Elements().ToList());
            foreach (var a in root.DescendantsAndSelf().Attributes().Where(a => !a.IsNamespaceDeclaration &&
                (a.Name.LocalName == "author" || a.Name.LocalName == "date" || a.Name.LocalName == "initials" ||
                 a.Name.Namespace == R && a.Parent.Name != W + "headerReference" && a.Parent.Name != W + "footerReference")).ToList())
                a.Remove();
        }

        // Preserve formatting boundaries by distributing a match over its original runs.
        // A longer replacement ends in the last affected run, a shorter one clears the remainder.
        private static void ProcessRun(List<XElement> nodes, TextMask mask, StringBuilder before, StringBuilder after)
        {
            if (nodes.Count == 0) return;
            var runs = nodes.Select(n => n.Value).ToArray();
            string input = String.Concat(runs);
            if (runs.Length == 1)
            {
                string result = mask.Apply(input, after.Length);
                if (input != result) nodes[0].Value = result;
                if (before.Length <= TextMask.PreviewLength) before.AppendLine(input);
                if (after.Length <= TextMask.PreviewLength) after.AppendLine(result);
                nodes.Clear();
                return;
            }
            var values = nodes.Select(n => new StringBuilder()).ToArray();
            int index = 0, pos = 0, offset = 0;
            Action<int, int, string> write = (start, length, value) =>
            {
                int consumed = 0;
                while (pos < start + length)
                {
                    while (offset == runs[index].Length) { index++; offset = 0; }
                    int available = runs[index].Length - offset;
                    int end = Math.Min(start + length, pos + available);
                    int take = end == start + length ? value.Length - consumed : Math.Min(end - pos, value.Length - consumed);
                    values[index].Append(value, consumed, take);
                    consumed += take;
                    offset += end - pos;
                    pos = end;
                }
            };
            string output = mask.Apply(input, after.Length, (start, length, value) =>
            {
                if (pos < start) write(pos, start - pos, input.Substring(pos, start - pos));
                write(start, length, value);
            });
            if (pos > 0)
            {
                if (pos < input.Length) write(pos, input.Length - pos, input.Substring(pos));
                for (int i = 0; i < nodes.Count; i++)
                {
                    nodes[i].Value = values[i].ToString();
                    nodes[i].SetAttributeValue(XNamespace.Xml + "space", "preserve");
                }
            }
            if (before.Length <= TextMask.PreviewLength) before.AppendLine(input);
            if (after.Length <= TextMask.PreviewLength) after.AppendLine(output);
            nodes.Clear();
        }

        private static void Transform(XElement root, TextMask mask, StringBuilder before, StringBuilder after)
        {
            var nodes = new List<XElement>();
            foreach (var element in root.Descendants())
            {
                string local = element.Name.LocalName;
                if (local == "p" || local == "tab" || local == "br" || local == "cr" || local == "tc")
                    ProcessRun(nodes, mask, before, after);
                else if (local == "t" && !element.HasElements) nodes.Add(element);
            }
            ProcessRun(nodes, mask, before, after);
        }

        internal static TextResult Process(byte[] source, TextMask mask, CancellationToken token)
        {
            var before = new StringBuilder();
            var after = new StringBuilder();
            int objects = 0;
            using (var stream = new MemoryStream(source, false))
            using (var zip = new ZipArchive(stream, ZipArchiveMode.Read))
            using (var output = new MemoryStream())
            {
                ZipArchiveEntry doc = zip.GetEntry("word/document.xml");
                if (doc == null) throw new InvalidDataException("缺少 Word 正文，请使用未加密的 DOCX。");
                var types = new XElement(Ct + "Types", new XElement(Ct + "Default", new XAttribute("Extension", "rels"),
                    new XAttribute("ContentType", "application/vnd.openxmlformats-package.relationships+xml")));
                var rels = new XElement(Rel + "Relationships");
                var parts = new Dictionary<string, string> { { "word/document.xml", "document.main" } };
                var links = zip.GetEntry("word/_rels/document.xml.rels");
                if (links != null)
                {
                    XElement list;
                    using (var s = links.Open()) list = Parse(s);
                    foreach (var link in list.Elements(Rel + "Relationship"))
                    {
                        string type = (string)link.Attribute("Type") ?? "";
                        string file = (string)link.Attribute("Target") ?? "";
                        string id = (string)link.Attribute("Id");
                        string role = type.Substring(type.LastIndexOf('/') + 1);
                        if (!new[] { "header", "footer", "footnotes", "endnotes", "styles", "numbering" }.Contains(role) ||
                            id == null || (string)link.Attribute("TargetMode") == "External") continue;
                        if (file.StartsWith("/word/", StringComparison.Ordinal)) file = file.Substring(6);
                        if (!Regex.IsMatch(file, @"^[\w-]+\.xml$") || file == "document.xml" || zip.GetEntry("word/" + file) == null)
                            throw new InvalidDataException("不支持此 Word 部件路径，请重新另存为标准 DOCX。");
                        parts["word/" + file] = role;
                        rels.Add(new XElement(Rel + "Relationship", new XAttribute("Id", id), new XAttribute("Type", R.NamespaceName + "/" + role),
                            new XAttribute("Target", file)));
                    }
                }
                using (var dest = new ZipArchive(output, ZipArchiveMode.Create, true))
                {
                    long length = 0;
                    foreach (var part in parts)
                    {
                        token.ThrowIfCancellationRequested();
                        ZipArchiveEntry record = zip.GetEntry(part.Key);
                        length += record.Length;
                        if (length > MaxXml) throw new InvalidDataException("Word 正文及样式超过 32 MB，请拆分文档。");
                        XElement root;
                        using (var s = record.Open()) root = Parse(s);
                        if (root.Name.Namespace != W) throw new InvalidDataException("请将此文档另存为标准 Word 文档（.docx）。");
                        Simplify(root, ref objects);
                        if (part.Value != "styles" && part.Value != "numbering")
                        {
                            string section;
                            switch (part.Value)
                            {
                                case "header": section = "页眉"; break;
                                case "footer": section = "页脚"; break;
                                case "footnotes": section = "脚注"; break;
                                case "endnotes": section = "尾注"; break;
                                default: section = "正文"; break;
                            }
                            if (before.Length <= TextMask.PreviewLength) before.AppendLine("〔" + section + "〕");
                            if (after.Length <= TextMask.PreviewLength) after.AppendLine("〔" + section + "〕");
                            Transform(root, mask, before, after);
                        }
                        OfficeXml.Put(dest, part.Key, root);
                        types.Add(new XElement(Ct + "Override", new XAttribute("PartName", "/" + part.Key),
                            new XAttribute("ContentType", Content + part.Value + "+xml")));
                    }
                    OfficeXml.Put(dest, "word/_rels/document.xml.rels", rels);
                    OfficeXml.Put(dest, "_rels/.rels", new XElement(Rel + "Relationships", new XElement(Rel + "Relationship",
                        new XAttribute("Id", "rId1"), new XAttribute("Type", R.NamespaceName + "/officeDocument"),
                        new XAttribute("Target", "word/document.xml"))));
                    OfficeXml.Put(dest, "[Content_Types].xml", types);
                }
                return new TextResult { Content = output.ToArray(), Count = mask.Count, Marks = mask.Marks, Before = TextMask.Preview(before.ToString()),
                    After = TextMask.Preview(after.ToString()), Description = "可编辑 DOCX  ·  移除批注、修订历史、链接和附件" +
                        (objects > 0 ? "  ·  已移除 " + objects + " 个图片或对象" : "") };
            }
        }
    }
}
