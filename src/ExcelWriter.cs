using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;
using ExcelDataReader;

namespace dataMasking
{
    // Build a new XLSX from reviewed cell values. No source package parts, formulas,
    // custom format literals, links, names, VBA, drawings or unused strings are copied.
    internal sealed class ExcelWriter : IDisposable
    {
        private const string Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        private const string Office = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        private const string Content = "application/vnd.openxmlformats-officedocument.spreadsheetml.";
        private static readonly XNamespace S = Main, R = Office;
        private static readonly XNamespace Rel = "http://schemas.openxmlformats.org/package/2006/relationships";
        private static readonly XNamespace Ct = "http://schemas.openxmlformats.org/package/2006/content-types";
        private static readonly Regex Escape = new Regex(@"_(?=[xX][\da-fA-F]{4}_)|[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]");
        private readonly Dictionary<string, int> formats = new Dictionary<string, int>();
        private readonly ZipArchive archive;
        private XmlWriter xml;

        internal ExcelWriter(Stream output) { archive = new ZipArchive(output, ZipArchiveMode.Create, true); }
        public void Dispose()
        {
            if (xml != null) xml.Dispose();
            archive.Dispose();
        }

        private static string N(int value) { return value.ToString(CultureInfo.InvariantCulture); }

        internal static string Address(int column, int row)
        {
            string label = "";
            for (int n = column + 1; n > 0; n = (n - 1) / 26) label = (char)('A' + (n - 1) % 26) + label;
            return label + N(row + 1);
        }

        private static string SafeText(string text)
        {
            return Escape.Replace(text, match => "_x" + ((int)match.Value[0]).ToString("X4", CultureInfo.InvariantCulture) + "_");
        }

        internal void BeginSheet(int index, double[] widths)
        {
            var stream = archive.CreateEntry("xl/worksheets/sheet" + N(index) + ".xml").Open();
            xml = XmlWriter.Create(stream, new XmlWriterSettings { Encoding = new UTF8Encoding(false), CloseOutput = true,
                NewLineHandling = NewLineHandling.Entitize });
            xml.WriteStartElement("worksheet", Main);
            if (widths.Length > 0)
            {
                xml.WriteStartElement("cols", Main);
                for (int col = 0; col < widths.Length; col++)
                {
                    double width = widths[col];
                    xml.WriteStartElement("col", Main);
                    xml.WriteAttributeString("min", N(col + 1));
                    xml.WriteAttributeString("max", N(col + 1));
                    if (width == 0) xml.WriteAttributeString("hidden", "1");
                    xml.WriteAttributeString("width", XmlConvert.ToString(width > 0 ? Math.Min(255, width) : 12));
                    xml.WriteAttributeString("customWidth", "1");
                    xml.WriteEndElement();
                }
                xml.WriteEndElement();
            }
            xml.WriteStartElement("sheetData", Main);
        }

        internal void BeginRow(int row, double height)
        {
            xml.WriteStartElement("row", Main);
            xml.WriteAttributeString("r", N(row));
            if (height == 0) xml.WriteAttributeString("hidden", "1");
            if (height > 0 && height != 15)
            {
                xml.WriteAttributeString("ht", XmlConvert.ToString(Math.Min(height, 409)));
                xml.WriteAttributeString("customHeight", "1");
            }
        }

        internal void WriteCell(string address, ExcelValue cell)
        {
            xml.WriteStartElement("c", Main);
            xml.WriteAttributeString("r", address);
            if (cell.Format != null)
            {
                int index;
                if (!formats.TryGetValue(cell.Format, out index))
                {
                    index = formats.Count + 1;
                    formats.Add(cell.Format, index);
                }
                xml.WriteAttributeString("s", N(index));
            }
            if (cell.Boolean)
            {
                xml.WriteAttributeString("t", "b");
                xml.WriteElementString("v", Main, cell.After == "TRUE" ? "1" : "0");
            }
            else if (cell.Number != null) xml.WriteElementString("v", Main, cell.Number);
            else
            {
                xml.WriteAttributeString("t", "inlineStr");
                xml.WriteStartElement("is", Main);
                xml.WriteStartElement("t", Main);
                xml.WriteAttributeString("xml", "space", XNamespace.Xml.NamespaceName, "preserve");
                xml.WriteString(SafeText(cell.After));
                xml.WriteEndElement();
                xml.WriteEndElement();
            }
            xml.WriteEndElement();
        }
        internal void EndRow() { xml.WriteEndElement(); }

        internal void EndSheet(CellRange[] merges)
        {
            xml.WriteEndElement(); // sheetData
            if (merges != null && merges.Length > 0)
            {
                xml.WriteStartElement("mergeCells", Main);
                xml.WriteAttributeString("count", N(merges.Length));
                foreach (var m in merges)
                {
                    xml.WriteStartElement("mergeCell", Main);
                    // Framework csc needs explicit getters for properties with init-only setters.
                    xml.WriteAttributeString("ref", Address(m.get_FromColumn(), m.get_FromRow()) + ":" +
                        Address(m.get_ToColumn(), m.get_ToRow()));
                    xml.WriteEndElement();
                }
                xml.WriteEndElement();
            }
            xml.WriteEndElement();
            xml.Dispose();
            xml = null;
        }

        private static XElement Relationship(string id, string type, string target)
        {
            return new XElement(Rel + "Relationship", new XAttribute("Id", id), new XAttribute("Type", Office + "/" + type),
                new XAttribute("Target", target));
        }
        private static XElement Part(string name, string type)
        {
            return new XElement(Ct + "Override", new XAttribute("PartName", "/xl/" + name),
                new XAttribute("ContentType", Content + type + "+xml"));
        }
        internal void Finish(List<SheetPreview> sheets)
        {
            var types = new XElement(Ct + "Types", new XElement(Ct + "Default", new XAttribute("Extension", "rels"),
                new XAttribute("ContentType", "application/vnd.openxmlformats-package.relationships+xml")),
                new XElement(Ct + "Default", new XAttribute("Extension", "xml"), new XAttribute("ContentType", "application/xml")),
                Part("workbook.xml", "sheet.main"), Part("styles.xml", "styles"));
            var links = new XElement(Rel + "Relationships", Relationship("styles", "styles", "styles.xml"));
            var tabs = new XElement(S + "sheets");
            for (int i = 0; i < sheets.Count; i++)
            {
                string id = "rId" + N(i + 1), path = "worksheets/sheet" + N(i + 1) + ".xml";
                types.Add(Part(path, "worksheet"));
                links.Add(Relationship(id, "worksheet", path));
                tabs.Add(new XElement(S + "sheet", new XAttribute("name", SafeText(sheets[i].OutputName)),
                    new XAttribute("sheetId", i + 1), new XAttribute("state", sheets[i].State), new XAttribute(R + "id", id)));
            }
            var book = new XElement(S + "workbook", new XAttribute(XNamespace.Xmlns + "r", Office),
                new XElement(S + "bookViews", new XElement(S + "workbookView",
                    new XAttribute("activeTab", sheets.FindIndex(s => s.State == "visible")))), tabs);
            OfficeXml.Put(archive, "[Content_Types].xml", types);
            OfficeXml.Put(archive, "_rels/.rels", new XElement(Rel + "Relationships", Relationship("rId1", "officeDocument", "xl/workbook.xml")));
            OfficeXml.Put(archive, "xl/workbook.xml", book);
            OfficeXml.Put(archive, "xl/_rels/workbook.xml.rels", links);
            OfficeXml.Put(archive, "xl/styles.xml", Styles());
        }

        private static XElement Style(int format)
        {
            return new XElement(S + "xf", new XAttribute("numFmtId", format), new XAttribute("fontId", 0),
                new XAttribute("fillId", 0), new XAttribute("borderId", 0), new XAttribute("xfId", 0),
                new XAttribute("applyNumberFormat", 1));
        }
        private XElement Styles()
        {
            var numbers = new XElement(S + "numFmts", new XAttribute("count", formats.Count));
            var cells = new XElement(S + "cellXfs", new XAttribute("count", formats.Count + 1), Style(0));
            foreach (var entry in formats.OrderBy(f => f.Value))
            {
                int id = 163 + entry.Value;
                numbers.Add(new XElement(S + "numFmt", new XAttribute("numFmtId", id), new XAttribute("formatCode", entry.Key)));
                cells.Add(Style(id));
            }
            return new XElement(S + "styleSheet", numbers,
                new XElement(S + "fonts", new XAttribute("count", 1), new XElement(S + "font",
                    new XElement(S + "sz", new XAttribute("val", 11)), new XElement(S + "name", new XAttribute("val", "Calibri")))),
                new XElement(S + "fills", new XAttribute("count", 2), new[] { "none", "gray125" }.Select(
                    fill => new XElement(S + "fill", new XElement(S + "patternFill", new XAttribute("patternType", fill))))),
                new XElement(S + "borders", new XAttribute("count", 1), new XElement(S + "border")),
                new XElement(S + "cellStyleXfs", new XAttribute("count", 1), new XElement(S + "xf", new XAttribute("numFmtId", 0),
                    new XAttribute("fontId", 0), new XAttribute("fillId", 0), new XAttribute("borderId", 0))),
                cells, new XElement(S + "cellStyles", new XAttribute("count", 1), new XElement(S + "cellStyle",
                    new XAttribute("name", "Normal"), new XAttribute("xfId", 0), new XAttribute("builtinId", 0))));
        }
    }
}
