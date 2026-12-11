using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Xml.Linq;

namespace ExcelToPdf
{
    internal sealed class LayoutOffice : EditableOffice
    {
        private LayoutOffice() { }
        private static readonly XNamespace Office = OfficeRelation.TrimEnd('/');
        private static readonly string[] BorderNames = { "top", "right", "bottom", "left" };

        public static void SaveWord(string destination, PdfGrid[] pages)
        {
            using (var zip = ZipFile.Open(destination, ZipArchiveMode.Create))
            {
                Save(zip, "[Content_Types].xml", ContentTypes(Override("/word/document.xml", WordContent)));
                Save(zip, "_rels/.rels", new XElement(Relations + "Relationships",
                    Relation("rId1", "officeDocument", "word/document.xml")));
                var body = new XElement(Word + "body");
                for (int i = 0; i < pages.Length; i++)
                {
                    PdfGrid page = pages[i];
                    bool startSection = i == 0 || !SamePaper(pages[i - 1].Width, pages[i - 1].Height, page.Width, page.Height);
                    body.Add(PageTop(page.Rows[0].Top, !startSection));
                    body.Add(WordTable(page));
                    bool final = i == pages.Length - 1;
                    if (final || !SamePaper(page.Width, page.Height, pages[i + 1].Width, pages[i + 1].Height))
                        EndWordPage(body, WordSection(page.Width, page.Height, 0, 0, 0), final);
                }
                Save(zip, "word/document.xml", new XElement(Word + "document", body));
            }
        }

        private static XElement WordTable(PdfGrid page)
        {
            double width = page.Columns.Last() - page.Columns[0];
            var table = new XElement(Word + "tbl", new XElement(Word + "tblPr",
                WordWidth("tblW", width), WordWidth("tblInd", page.Columns[0]),
                new XElement(Word + "tblLayout", W("type", "fixed")),
                new XElement(Word + "tblCellMar", WordWidth("top", 0), WordWidth("left", 0.8),
                    WordWidth("bottom", 0), WordWidth("right", 0.8))),
                new XElement(Word + "tblGrid",
                    page.Columns.Skip(1).Select((x, i) => new XElement(Word + "gridCol", W("w", Twips(x - page.Columns[i]))))));
            foreach (PdfGridRow row in page.Rows)
            {
                double height = row.Bottom - row.Top;
                var wordRow = new XElement(Word + "tr", new XElement(Word + "trPr",
                    new XElement(Word + "cantSplit"), new XElement(Word + "trHeight",
                        W("val", Twips(height)), W("hRule", "exact"))));
                foreach (PdfGridCell cell in row.Cells)
                {
                    var properties = new XElement(Word + "tcPr",
                        WordWidth("tcW", page.Columns[cell.Last] - page.Columns[cell.First]));
                    if (cell.Last - cell.First > 1)
                        properties.Add(new XElement(Word + "gridSpan", W("val", cell.Last - cell.First)));
                    if (cell.Borders != 0)
                        properties.Add(new XElement(Word + "tcBorders", Borders(Word, cell.Borders, true)));
                    properties.Add(new XElement(Word + "vAlign", W("val", "center")));
                    double size = cell.Lines.Length == 0 ? 1 : Math.Min(cell.Size * 0.97,
                        Math.Max(4, height / (cell.Lines.Length * 1.10)));
                    var paraProperties = new XElement(Word + "pPr",
                        new XElement(Word + "spacing", W("before", 0), W("after", 0),
                            W("line", Twips(size * 1.09)), W("lineRule", "exact")),
                        new XElement(Word + "jc", W("val", cell.Align)));
                    var paragraph = new XElement(Word + "p", paraProperties);
                    var run = new XElement(Word + "r", new XElement(Word + "rPr",
                        new XElement(Word + "rFonts", W("ascii", "Arial"), W("hAnsi", "Arial"), W("eastAsia", "Microsoft YaHei")),
                        cell.Bold ? new XElement(Word + "b") : null,
                        new XElement(Word + "sz", W("val", (int)Math.Round(size * 2)))));
                    for (int i = 0; i < cell.Lines.Length; i++)
                    {
                        if (i > 0)
                            run.Add(new XElement(Word + "br"));
                        run.Add(new XElement(Word + "t", new XAttribute(XNamespace.Xml + "space", "preserve"),
                            XmlText(cell.Lines[i])));
                    }
                    paragraph.Add(run);
                    wordRow.Add(new XElement(Word + "tc", properties, paragraph));
                }
                table.Add(wordRow);
            }
            return table;
        }

        internal static XElement WordSection(double width, double height, double left, double right, double top)
        {
            return new XElement(Word + "sectPr",
                new XElement(Word + "type", W("val", "nextPage")),
                new XElement(Word + "pgSz", W("w", Twips(width)), W("h", Twips(height)),
                    width > height ? W("orient", "landscape") : null),
                new XElement(Word + "pgMar", W("left", Twips(left)), W("right", Twips(right)), W("top", Twips(top)),
                    W("bottom", 0), W("header", 0), W("footer", 0), W("gutter", 0)));
        }

        internal static void EndWordPage(XElement body, XElement section, bool final)
        {
            if (final)
                body.Add(section);
            else
                body.Add(new XElement(Word + "p", new XElement(Word + "pPr",
                    new XElement(Word + "spacing", W("before", 0), W("after", 0), W("line", 20), W("lineRule", "exact")),
                    section)));
        }

        internal static bool SamePaper(double aWidth, double aHeight, double bWidth, double bHeight)
        {
            return Math.Abs(aWidth - bWidth) < 0.5 && Math.Abs(aHeight - bHeight) < 0.5;
        }

        private static XElement PageTop(double top, bool pageBreak)
        {
            return new XElement(Word + "p", new XElement(Word + "pPr",
                pageBreak ? new XElement(Word + "pageBreakBefore") : null,
                new XElement(Word + "spacing", W("before", 0), W("after", 0),
                    W("line", Twips(Math.Max(1, top))), W("lineRule", "exact")),
                new XElement(Word + "rPr", new XElement(Word + "sz", W("val", 2)))));
        }

        public static void SaveExcel(string destination, PdfGrid[] pages)
        {
            using (var zip = ZipFile.Open(destination, ZipArchiveMode.Create))
            {
                var styles = new GridStyles();
                var package = new SpreadsheetPackage(pages.Length);
                for (int index = 0; index < pages.Length; index++)
                    package.AddSheet(zip, index, Sheet(pages[index], styles));
                package.Types.Add(Override("/xl/styles.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"));
                package.Link(Relation("rIdStyles", "styles", "styles.xml"));
                Save(zip, "xl/styles.xml", styles.CreateXml());
                package.SaveRoot(zip);
            }
        }

        private static XElement Sheet(PdfGrid page, GridStyles styles)
        {
            var data = new XElement(Excel + "sheetData");
            var merged = new XElement(Excel + "mergeCells");
            double topGap = Math.Max(0, page.Rows[0].Top - 14.4);
            int firstRow = topGap > 2 ? 2 : 1;
            if (firstRow == 2)
                data.Add(new XElement(Excel + "row", new XAttribute("r", 1), new XAttribute("ht", topGap),
                    new XAttribute("customHeight", 1)));
            for (int i = 0; i < page.Rows.Count; i++)
            {
                PdfGridRow row = page.Rows[i];
                int rowNumber = i + firstRow;
                var element = new XElement(Excel + "row", new XAttribute("r", rowNumber),
                    new XAttribute("ht", Math.Max(1, row.Bottom - row.Top)), new XAttribute("customHeight", 1));
                foreach (PdfGridCell cell in row.Cells)
                {
                    string address = ColumnName(cell.First + 1) + rowNumber;
                    string text = String.Join("\n", cell.Lines.Select(XmlText));
                    decimal number = 0;
                    int decimals = text.IndexOf('.');
                    bool numeric = Number.IsMatch(text) && text.Count(Char.IsDigit) <= 15 &&
                        Decimal.TryParse(text, NumberStyles.Number, CultureInfo.InvariantCulture, out number);
                    int format = numeric ? styles.NumberFormat(decimals < 0 ? 0 : text.Length - decimals - 1,
                        text.Contains(",")) : 0;
                    var output = new XElement(Excel + "c", new XAttribute("r", address),
                        new XAttribute("s", styles.CellStyle(cell, cell.Borders, format)));
                    if (numeric)
                        output.Add(new XElement(Excel + "v", number.ToString(CultureInfo.InvariantCulture)));
                    else if (text.Length != 0)
                        output.Add(new XAttribute("t", "inlineStr"), new XElement(Excel + "is",
                            new XElement(Excel + "t", new XAttribute(XNamespace.Xml + "space", "preserve"), text)));
                    element.Add(output);

                    if (cell.Last > cell.First + 1)
                    {
                        merged.Add(new XElement(Excel + "mergeCell", new XAttribute("ref", address + ":" +
                            ColumnName(cell.Last) + rowNumber)));
                        for (int col = cell.First + 1; col < cell.Last && cell.Borders != 0; col++)
                        {
                            int mask = cell.Borders & (col == cell.Last - 1 ? 7 : 5);
                            if (mask != 0)
                                element.Add(new XElement(Excel + "c", new XAttribute("r", ColumnName(col + 1) + rowNumber),
                                    new XAttribute("s", styles.CellStyle(cell, mask, 0))));
                        }
                    }
                }
                data.Add(element);
            }
            return new XElement(Excel + "worksheet", WorksheetProperties(),
                new XElement(Excel + "cols", page.Columns.Skip(1).Select((x, i) => Column(i + 1, x - page.Columns[i]))),
                data, merged.HasElements ? merged : null, PrintOptions(page.Width > page.Height));
        }

        internal static object[] WorksheetProperties()
        {
            return new object[]
            {
                new XElement(Excel + "sheetPr", new XElement(Excel + "pageSetUpPr", new XAttribute("fitToPage", 1))),
                new XElement(Excel + "sheetViews",
                    new XElement(Excel + "sheetView", new XAttribute("workbookViewId", 0), new XAttribute("showGridLines", 0))),
                new XElement(Excel + "sheetFormatPr", new XAttribute("defaultRowHeight", 14))
            };
        }

        internal static object[] PrintOptions(bool landscape)
        {
            return new object[]
            {
                new XElement(Excel + "pageMargins", new XAttribute("left", 0.20), new XAttribute("right", 0.20),
                    new XAttribute("top", 0.20), new XAttribute("bottom", 0.20),
                    new XAttribute("header", 0), new XAttribute("footer", 0)),
                new XElement(Excel + "pageSetup", new XAttribute("paperSize", 1),
                    new XAttribute("orientation", landscape ? "landscape" : "portrait"),
                    new XAttribute("fitToWidth", 1), new XAttribute("fitToHeight", 1))
            };
        }

        internal static XElement Column(int index, double points)
        {
            return new XElement(Excel + "col", new XAttribute("min", index), new XAttribute("max", index),
                new XAttribute("width", Math.Max(0.5, Math.Min(255, points * 4 / 21))), new XAttribute("customWidth", 1));
        }

        private static IEnumerable<XElement> Borders(XNamespace ns, int mask, bool word)
        {
            foreach (int i in word ? new[] { 0, 3, 2, 1 } : new[] { 0, 1, 2, 3 })
            {
                if ((mask & (1 << i)) != 0)
                    yield return word ? new XElement(ns + BorderNames[i], W("val", "single"), W("sz", 5), W("color", "000000")) :
                        new XElement(ns + BorderNames[i], new XAttribute("style", "thin"), new XElement(ns + "color", new XAttribute("rgb", "FF000000")));
            }
        }

        private static XElement WordWidth(string name, double size)
        {
            return new XElement(Word + name, W("w", Twips(size)), W("type", "dxa"));
        }

        internal static XAttribute W(string name, object value) { return new XAttribute(Word + name, value); }
        private static int Twips(double points) { return (int)Math.Round(points * 20); }

        internal sealed class SpreadsheetPackage
        {
            public readonly XElement Types = ContentTypes(Override("/xl/workbook.xml", WorkbookContent));
            private readonly XElement sheets = new XElement(Excel + "sheets");
            private readonly XElement links = new XElement(Relations + "Relationships");

            public SpreadsheetPackage(int pageCount)
            {
                for (int i = 1; i <= pageCount; i++)
                {
                    string path = "worksheets/sheet" + i + ".xml";
                    Types.Add(Override("/xl/" + path, SheetContent));
                    Link(Relation("rId" + i, "worksheet", path));
                    sheets.Add(new XElement(Excel + "sheet", new XAttribute("name", "第" + i + "页"),
                        new XAttribute("sheetId", i), new XAttribute(Office + "id", "rId" + i)));
                }
            }

            public void Link(XElement link) { links.Add(link); }
            public void AddSheet(ZipArchive zip, int index, XElement sheet)
            {
                Save(zip, "xl/worksheets/sheet" + (index + 1) + ".xml", sheet);
            }

            public void SaveRoot(ZipArchive zip)
            {
                Save(zip, "[Content_Types].xml", Types);
                Save(zip, "_rels/.rels", new XElement(Relations + "Relationships", Relation("rId1", "officeDocument", "xl/workbook.xml")));
                Save(zip, "xl/workbook.xml", new XElement(Excel + "workbook", new XAttribute(XNamespace.Xmlns + "r", Office), sheets));
                Save(zip, "xl/_rels/workbook.xml.rels", links);
            }
        }

        private sealed class GridStyles
        {
            private readonly XElement fonts = new XElement(Excel + "fonts");
            private readonly XElement borders = new XElement(Excel + "borders");
            private readonly XElement styles = new XElement(Excel + "cellXfs");
            private readonly XElement formats = new XElement(Excel + "numFmts");
            private readonly Dictionary<string, int> fontLookup = new Dictionary<string, int>();
            private readonly Dictionary<int, int> borderLookup = new Dictionary<int, int>();
            private readonly Dictionary<string, int> styleLookup = new Dictionary<string, int>();
            private readonly Dictionary<string, int> formatLookup = new Dictionary<string, int>();

            public GridStyles()
            {
                CellStyle(new PdfGridCell { Size = 11, Align = "left" }, 0, 0);
            }

            public int NumberFormat(int decimals, bool separated)
            {
                if (decimals == 0 && !separated)
                    return 0;
                string code = (separated ? "#,##0" : "0") + (decimals > 0 ? "." + new string('0', decimals) : "");
                int id;
                if (!formatLookup.TryGetValue(code, out id))
                {
                    id = 164 + formatLookup.Count;
                    formatLookup.Add(code, id);
                    formats.Add(new XElement(Excel + "numFmt", new XAttribute("numFmtId", id), new XAttribute("formatCode", code)));
                }
                return id;
            }

            public int CellStyle(PdfGridCell cell, int mask, int format)
            {
                double size = Math.Round(cell.Size * 2) / 2;
                string key = size.ToString(CultureInfo.InvariantCulture) + "/" + cell.Bold;
                int font;
                if (!fontLookup.TryGetValue(key, out font))
                {
                    font = fontLookup.Count;
                    fontLookup.Add(key, font);
                    fonts.Add(new XElement(Excel + "font", cell.Bold ? new XElement(Excel + "b") : null,
                        new XElement(Excel + "sz", new XAttribute("val", size)),
                        new XElement(Excel + "name", new XAttribute("val", font == 0 ? "Calibri" : "Microsoft YaHei"))));
                }
                int border;
                if (!borderLookup.TryGetValue(mask, out border))
                {
                    border = borderLookup.Count;
                    borderLookup.Add(mask, border);
                    var edges = Borders(Excel, mask, false).ToDictionary(edge => edge.Name.LocalName);
                    borders.Add(new XElement(Excel + "border", new[] { "left", "right", "top", "bottom", "diagonal" }
                        .Select(edge => edges.ContainsKey(edge) ? edges[edge] : new XElement(Excel + edge))));
                }
                key = font + "/" + border + "/" + cell.Align + "/" + format;
                int style;
                if (!styleLookup.TryGetValue(key, out style))
                {
                    style = styleLookup.Count;
                    styleLookup.Add(key, style);
                    styles.Add(new XElement(Excel + "xf", new XAttribute("numFmtId", format), new XAttribute("fontId", font),
                        new XAttribute("fillId", 0), new XAttribute("borderId", border), new XAttribute("xfId", 0),
                        new XAttribute("applyAlignment", 1), new XAttribute("applyNumberFormat", format == 0 ? 0 : 1),
                        new XElement(Excel + "alignment", new XAttribute("horizontal", cell.Align),
                            new XAttribute("vertical", "center"), new XAttribute("wrapText", 1))));
                }
                return style;
            }

            public XElement CreateXml()
            {
                foreach (XElement item in new[] { formats, fonts, borders, styles })
                    item.SetAttributeValue("count", item.Elements().Count());
                return new XElement(Excel + "styleSheet", formats.HasElements ? formats : null, fonts,
                    new XElement(Excel + "fills", new XAttribute("count", 2),
                        new XElement(Excel + "fill", new XElement(Excel + "patternFill", new XAttribute("patternType", "none"))),
                        new XElement(Excel + "fill", new XElement(Excel + "patternFill", new XAttribute("patternType", "gray125")))),
                    borders, new XElement(Excel + "cellStyleXfs", new XAttribute("count", 1),
                        new XElement(Excel + "xf", new XAttribute("numFmtId", 0), new XAttribute("fontId", 0),
                            new XAttribute("fillId", 0), new XAttribute("borderId", 0))),
                    styles, new XElement(Excel + "cellStyles", new XAttribute("count", 1),
                        new XElement(Excel + "cellStyle", new XAttribute("name", "Normal"), new XAttribute("builtinId", 0),
                            new XAttribute("xfId", 0))));
            }
        }
    }
}
