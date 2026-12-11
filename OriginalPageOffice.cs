using System;
using System.Drawing.Imaging;
using System.IO;
using System.IO.Compression;
using System.Xml.Linq;

namespace ExcelToPdf
{
    internal sealed class OriginalPageOffice : EditableOffice
    {
        private static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";
        private static readonly XNamespace Pic = "http://schemas.openxmlformats.org/drawingml/2006/picture";
        private static readonly XNamespace Wp = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
        private static readonly XNamespace Xdr = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
        private static readonly XNamespace Office = OfficeRelation.TrimEnd('/');
        private const string DrawingType = "application/vnd.openxmlformats-officedocument.drawing+xml";

        private OriginalPageOffice() { }

        public static int SavePages(string source, string destination, bool asWord)
        {
            using (var document = new Pdfium.Document(source))
            using (var zip = ZipFile.Open(destination, ZipArchiveMode.Create))
            {
                if (document.Count == 0)
                    throw new InvalidDataException("PDF 没有可导出的页面。");
                if (asWord)
                    SaveWord(zip, document);
                else
                    SaveExcel(zip, document);
                return document.Count;
            }
        }

        private static void SaveWord(ZipArchive zip, Pdfium.Document input)
        {
            var relations = new XElement(Relations + "Relationships");
            var body = new XElement(Word + "body");
            double previousWidth = 0, previousHeight = 0;
            for (int index = 0; index < input.Count; index++)
            using (Pdfium.Page page = input.OpenPage(index))
            {
                int id = index + 1;
                bool samePaper = LayoutOffice.SamePaper(previousWidth, previousHeight, page.Width, page.Height);
                if (index > 0 && !samePaper)
                    LayoutOffice.EndWordPage(body,
                        LayoutOffice.WordSection(previousWidth, previousHeight, 1, 1, 1), false);
                string link = "rId" + id;
                string part = "media/page" + id + ".png";
                AddImage(zip, "word/" + part, page);
                relations.Add(Relation(link, "image", part));
                long cx = Emu(page.Width), cy = Emu(page.Height);
                var anchor = new XElement(Wp + "anchor",
                    new XAttribute("distT", 0), new XAttribute("distB", 0),
                    new XAttribute("distL", 0), new XAttribute("distR", 0),
                    new XAttribute("simplePos", 0), new XAttribute("relativeHeight", id),
                    new XAttribute("behindDoc", 1), new XAttribute("locked", 0),
                    new XAttribute("layoutInCell", 1), new XAttribute("allowOverlap", 1),
                    new XElement(Wp + "simplePos", new XAttribute("x", 0), new XAttribute("y", 0)),
                    new XElement(Wp + "positionH", new XAttribute("relativeFrom", "page"), new XElement(Wp + "posOffset", 0)),
                    new XElement(Wp + "positionV", new XAttribute("relativeFrom", "page"), new XElement(Wp + "posOffset", 0)),
                    new XElement(Wp + "extent", new XAttribute("cx", cx), new XAttribute("cy", cy)),
                    new XElement(Wp + "effectExtent", new XAttribute("l", 0), new XAttribute("t", 0),
                        new XAttribute("r", 0), new XAttribute("b", 0)),
                    new XElement(Wp + "wrapNone"),
                    new XElement(Wp + "docPr", new XAttribute("id", id), new XAttribute("name", "PDF 第" + id + "页")),
                    new XElement(Wp + "cNvGraphicFramePr",
                        new XElement(A + "graphicFrameLocks", new XAttribute("noChangeAspect", 1))),
                    new XElement(A + "graphic", new XElement(A + "graphicData", new XAttribute("uri", Pic.NamespaceName),
                        Picture(Pic, link, id, cx, cy))));
                body.Add(new XElement(Word + "p",
                    new XElement(Word + "pPr", samePaper ? new XElement(Word + "pageBreakBefore") : null,
                        new XElement(Word + "spacing",
                        LayoutOffice.W("before", 0), LayoutOffice.W("after", 0))),
                    new XElement(Word + "r", new XElement(Word + "rPr",
                        new XElement(Word + "sz", LayoutOffice.W("val", 2))), new XElement(Word + "drawing", anchor))));
                previousWidth = page.Width;
                previousHeight = page.Height;
            }
            LayoutOffice.EndWordPage(body, LayoutOffice.WordSection(previousWidth, previousHeight, 1, 1, 1), true);
            XElement types = ContentTypes(Override("/word/document.xml", WordContent));
            types.Add(PngType());
            Save(zip, "[Content_Types].xml", types);
            Save(zip, "_rels/.rels", new XElement(Relations + "Relationships",
                Relation("rId1", "officeDocument", "word/document.xml")));
            Save(zip, "word/_rels/document.xml.rels", relations);
            Save(zip, "word/document.xml", new XElement(Word + "document",
                new XAttribute(XNamespace.Xmlns + "w", Word), new XAttribute(XNamespace.Xmlns + "r", Office),
                new XAttribute(XNamespace.Xmlns + "wp", Wp), new XAttribute(XNamespace.Xmlns + "a", A),
                new XAttribute(XNamespace.Xmlns + "pic", Pic), body));
        }

        private static void SaveExcel(ZipArchive zip, Pdfium.Document input)
        {
            var package = new LayoutOffice.SpreadsheetPackage(input.Count);
            package.Types.Add(PngType());
            for (int index = 0; index < input.Count; index++)
            using (Pdfium.Page page = input.OpenPage(index))
            {
                int id = index + 1;
                AddImage(zip, "xl/media/page" + id + ".png", page);
                package.Types.Add(Override("/xl/drawings/drawing" + id + ".xml", DrawingType));
                Save(zip, "xl/worksheets/_rels/sheet" + id + ".xml.rels", new XElement(Relations + "Relationships",
                    Relation("rId1", "drawing", "../drawings/drawing" + id + ".xml")));
                Save(zip, "xl/drawings/_rels/drawing" + id + ".xml.rels", new XElement(Relations + "Relationships",
                    Relation("rId1", "image", "../media/page" + id + ".png")));
                long cx = Emu(page.Width), cy = Emu(page.Height);
                Save(zip, "xl/drawings/drawing" + id + ".xml", new XElement(Xdr + "wsDr",
                    new XAttribute(XNamespace.Xmlns + "r", Office),
                    new XElement(Xdr + "oneCellAnchor",
                        new XElement(Xdr + "from", new XElement(Xdr + "col", 0), new XElement(Xdr + "colOff", 0),
                            new XElement(Xdr + "row", 0), new XElement(Xdr + "rowOff", 0)),
                        new XElement(Xdr + "ext", new XAttribute("cx", cx), new XAttribute("cy", cy)),
                        Picture(Xdr, "rId1", id, cx, cy), new XElement(Xdr + "clientData"))));
                package.AddSheet(zip, index, new XElement(Excel + "worksheet",
                    new XAttribute(XNamespace.Xmlns + "r", Office),
                    LayoutOffice.WorksheetProperties(), new XElement(Excel + "sheetData"),
                    LayoutOffice.PrintOptions(page.Width > page.Height),
                    new XElement(Excel + "drawing", new XAttribute(Office + "id", "rId1"))));
            }
            package.SaveRoot(zip);
        }

        private static XElement Picture(XNamespace ns, string relation, int id, long cx, long cy)
        {
            return new XElement(ns + "pic",
                new XElement(ns + "nvPicPr",
                    new XElement(ns + "cNvPr", new XAttribute("id", id), new XAttribute("name", "原 PDF 第" + id + "页")),
                    new XElement(ns + "cNvPicPr", new XElement(A + "picLocks", new XAttribute("noChangeAspect", 1)))),
                new XElement(ns + "blipFill", new XElement(A + "blip", new XAttribute(Office + "embed", relation)),
                    new XElement(A + "stretch", new XElement(A + "fillRect"))),
                new XElement(ns + "spPr",
                    new XElement(A + "xfrm", new XElement(A + "off", new XAttribute("x", 0), new XAttribute("y", 0)),
                        new XElement(A + "ext", new XAttribute("cx", cx), new XAttribute("cy", cy))),
                    new XElement(A + "prstGeom", new XAttribute("prst", "rect"), new XElement(A + "avLst"))));
        }

        private static XElement PngType()
        {
            return new XElement(Types + "Default", new XAttribute("Extension", "png"), new XAttribute("ContentType", "image/png"));
        }

        private static void AddImage(ZipArchive zip, string part, Pdfium.Page page)
        {
            using (var bitmap = page.Render(185, 4200))
            using (var png = new MemoryStream())
            {
                bitmap.Save(png, ImageFormat.Png);
                png.Position = 0;
                using (Stream stream = zip.CreateEntry(part, CompressionLevel.Optimal).Open())
                    png.CopyTo(stream);
            }
        }

        private static long Emu(double points) { return Math.Max(12700, (long)Math.Round(points * 12700)); }
    }
}
