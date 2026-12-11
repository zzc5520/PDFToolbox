using System;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text.RegularExpressions;
using System.Xml.Linq;

namespace ExcelToPdf
{
    internal abstract class EditableOffice
    {
        internal const string WordContent = "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml";
        internal const string WorkbookContent = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml";
        internal const string SheetContent = "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml";
        internal const string OfficeRelation = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
        internal static readonly XNamespace Types = "http://schemas.openxmlformats.org/package/2006/content-types";
        internal static readonly XNamespace Relations = "http://schemas.openxmlformats.org/package/2006/relationships";
        internal static readonly XNamespace Word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        internal static readonly XNamespace Excel = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        internal static readonly Regex Number = new Regex(@"^[+-]?(?:0|[1-9]\d*|[1-9]\d{0,2}(?:,\d{3})+)(?:\.\d+)?$", RegexOptions.CultureInvariant);

        internal static string ColumnName(int index)
        {
            string name = "";
            while (index > 0)
            {
                index--;
                name = (char)('A' + index % 26) + name;
                index /= 26;
            }
            return name;
        }

        internal static string XmlText(string value)
        {
            // The source is untrusted data, including characters XML 1.0 cannot encode.
            return new string(value.Where(character => character >= 0x20 && character != 0xfffe && character != 0xffff).ToArray());
        }

        internal static XElement ContentTypes(XElement first)
        {
            return new XElement(Types + "Types",
                new XElement(Types + "Default", new XAttribute("Extension", "rels"),
                    new XAttribute("ContentType", "application/vnd.openxmlformats-package.relationships+xml")),
                new XElement(Types + "Default", new XAttribute("Extension", "xml"),
                    new XAttribute("ContentType", "application/xml")),
                first);
        }

        internal static XElement Override(string name, string type)
        {
            return new XElement(Types + "Override", new XAttribute("PartName", name), new XAttribute("ContentType", type));
        }

        internal static XElement Relation(string id, string type, string target)
        {
            return new XElement(Relations + "Relationship", new XAttribute("Id", id),
                new XAttribute("Type", OfficeRelation + type), new XAttribute("Target", target));
        }

        internal static void Save(ZipArchive zip, string part, XElement content)
        {
            using (Stream stream = zip.CreateEntry(part, CompressionLevel.Optimal).Open())
                new XDocument(content).Save(stream);
        }
    }
}
