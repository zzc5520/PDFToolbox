using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;

namespace ExcelToPdf
{
    internal sealed class PdfRule
    {
        public readonly bool Horizontal;
        public readonly double Position, Start, End;

        public PdfRule(bool horizontal, double position, double start, double end)
        {
            Horizontal = horizontal;
            Position = position;
            Start = start;
            End = end;
        }
    }

    internal sealed class PdfGridCell
    {
        public int First, Last;
        public string[] Lines;
        public double Size;
        public bool Bold;
        public string Align;
        public int Borders;
    }

    internal sealed class PdfGridRow
    {
        public double Top, Bottom;
        public readonly List<PdfGridCell> Cells = new List<PdfGridCell>();
    }

    internal sealed class PdfGrid
    {
        public readonly double Width, Height;
        public readonly double[] Columns;
        public readonly List<PdfGridRow> Rows = new List<PdfGridRow>();
        public readonly bool HasText;

        public PdfGrid(double width, double height, List<PdfMark> marks, List<PdfRule> rules)
        {
            Width = width;
            Height = height;
            HasText = marks.Count != 0;
            List<PdfMark[]> lines = TextRows(marks);
            PdfRule[] horizontal = rules.Where(rule => rule.Horizontal).ToArray();
            PdfRule[] vertical = rules.Where(rule => !rule.Horizontal).ToArray();
            double left = Math.Max(0, Math.Min(marks.Select(mark => mark.Left).DefaultIfEmpty(18).Min(),
                horizontal.Select(rule => rule.Start).DefaultIfEmpty(width).Min()) - 0.75);
            double right = Math.Min(width, Math.Max(marks.Select(mark => mark.Right).DefaultIfEmpty(width - 18).Max(),
                horizontal.Select(rule => rule.End).DefaultIfEmpty(0).Max()) + 0.75);
            if (right - left < 35)
                right = Math.Min(width, left + Math.Max(36, width / 2));

            double top = marks.Select(mark => mark.Baseline - mark.FontSize).DefaultIfEmpty(20).Min() - 1;
            double bottom = marks.Select(mark => mark.Baseline + Math.Max(3, mark.FontSize * 0.30)).DefaultIfEmpty(top + 4).Max();
            if (horizontal.Length > 0)
            {
                top = Math.Min(top, horizontal.Min(rule => rule.Position));
                bottom = Math.Max(bottom, horizontal.Max(rule => rule.Position));
            }
            top = Math.Max(0, top);
            bottom = Math.Min(height, Math.Max(top + 2, bottom));
            var y = new List<double> { top, bottom };
            y.AddRange(horizontal.Select(rule => rule.Position).Where(value => value > top && value < bottom));
            double[] fixedRows = Positions(y, 1.1);
            y = new List<double>(fixedRows);
            for (int i = 0; i + 1 < fixedRows.Length; i++)
            {
                double start = fixedRows[i], end = fixedRows[i + 1];
                if (Crossing(vertical, start, end).Count() >= 2)
                    continue;
                PdfMark[][] within = LinesWithin(lines, start, end);
                if (within.Length == 0)
                    continue;

                double first = within[0].Min(mark => mark.Baseline - mark.FontSize) - 1;
                double last = within[within.Length - 1].Max(mark => mark.Baseline + mark.FontSize * 0.36) + 1;
                if (first - start > 8)
                    y.Add(first);
                if (end - last > 8)
                    y.Add(last);
                for (int j = 1; j < within.Length; j++)
                {
                    double previous = within[j - 1][0].Baseline;
                    double current = within[j][0].Baseline;
                    double font = within[j].Max(mark => mark.FontSize);
                    if (current - previous > Math.Max(9, font * 1.28))
                        y.Add((previous + current - font * 0.67) / 2);
                }
            }

            var bands = new List<Tuple<PdfGridRow, double[], PdfMark[][]>>();
            var allColumns = new List<double> { left, right };
            double[] rows = Positions(y, 1.5);
            for (int i = 0; i + 1 < rows.Length; i++)
            {
                double start = rows[i], end = rows[i + 1];
                var row = new PdfGridRow { Top = start, Bottom = end };
                PdfMark[][] within = LinesWithin(lines, start, end);
                PdfRule[] crossing = Crossing(vertical, start, end).ToArray();
                var rowCuts = new List<double> { left, right };
                if (crossing.Length >= 2)
                {
                    rowCuts.AddRange(crossing.Select(rule => rule.Position));
                }
                else
                {
                    PdfRule[] broken = horizontal.Where(rule => Near(rule.Position, start, 1.5) ||
                        Near(rule.Position, end, 1.5)).Where(rule => rule.End - rule.Start < (right - left) * 0.87).ToArray();
                    if (broken.Length >= 2)
                    {
                        foreach (PdfRule rule in broken)
                        {
                            rowCuts.Add(rule.Start);
                            rowCuts.Add(rule.End);
                        }
                    }

                    // A regular wide space separates the two parts of an unruled row.
                    // A ruled cell uses its explicit borders even if it contains whitespace.
                    foreach (PdfMark[] line in within)
                    {
                        for (int j = 1; j < line.Length; j++)
                        {
                            if (line[j].Left - line[j - 1].Right > 25)
                            {
                                double proposed = line[j].Left - 1;
                                double closest = rowCuts.Concat(vertical.Select(rule => rule.Position))
                                    .OrderBy(position => Math.Abs(position - proposed)).First();
                                rowCuts.Add(Near(closest, proposed, 5) ? closest : proposed);
                            }
                        }
                    }
                }
                double[] cuts = Positions(rowCuts.Where(x => x >= left && x <= right), 2.4);
                allColumns.AddRange(cuts);
                bands.Add(Tuple.Create(row, cuts, within));
            }
            Columns = Positions(allColumns, 2.4);

            foreach (var band in bands)
            {
                PdfGridRow row = band.Item1;
                var indices = band.Item2.Select(CutIndex).Distinct().OrderBy(index => index).ToArray();
                for (int i = 0; i + 1 < indices.Length; i++)
                {
                    int from = indices[i], to = indices[i + 1];
                    double x1 = Columns[from], x2 = Columns[to];
                    PdfMark[][] content = band.Item3.Select(line => line.Where(mark =>
                        (mark.Left + mark.Right) / 2 >= x1 && (mark.Left + mark.Right) / 2 < x2).ToArray())
                        .Where(line => line.Length > 0).ToArray();
                    PdfMark[] ink = content.SelectMany(line => line).ToArray();
                    double min = ink.Select(mark => mark.Left).DefaultIfEmpty(x1).Min();
                    double max = ink.Select(mark => mark.Right).DefaultIfEmpty(x1).Max();
                    double contentWidth = x2 - x1;
                    bool centered = min - x1 > 4 && Math.Abs((x1 + x2) - (min + max)) <= Math.Max(5, contentWidth * 0.03);
                    bool alignedRight = min - x1 > 7 && x2 - max <=
                        Math.Max(6, ink.Select(mark => mark.FontSize).DefaultIfEmpty(6).Average() * 1.15);
                    row.Cells.Add(new PdfGridCell
                    {
                        First = from,
                        Last = to,
                        Lines = content.Select(Combine).ToArray(),
                        Size = ink.Length == 0 ? 8 : Math.Max(5, Math.Min(32, ink.Select(mark => mark.FontSize)
                            .OrderBy(size => size).ElementAt(ink.Length / 2))),
                        Bold = ink.Length != 0 && ink.Count(mark => mark.Bold) * 2 >= ink.Length,
                        Align = centered ? "center" : (alignedRight ? "right" : "left"),
                        Borders = (HasRule(horizontal, row.Top, x1, x2) ? 1 : 0) |
                            (HasRule(vertical, x2, row.Top, row.Bottom) ? 2 : 0) |
                            (HasRule(horizontal, row.Bottom, x1, x2) ? 4 : 0) |
                            (HasRule(vertical, x1, row.Top, row.Bottom) ? 8 : 0)
                    });
                }
                Rows.Add(row);
            }
        }

        private static bool HasRule(IEnumerable<PdfRule> rules, double position, double first, double last)
        {
            return rules.Any(rule => Near(rule.Position, position, 2.7) &&
                Math.Min(rule.End, last) - Math.Max(rule.Start, first) >= (last - first) * 0.84);
        }

        private static IEnumerable<PdfRule> Crossing(IEnumerable<PdfRule> rules, double top, double bottom)
        {
            double center = (top + bottom) / 2;
            return rules.Where(rule => rule.Start <= center && rule.End >= center &&
                Math.Min(rule.End, bottom) - Math.Max(rule.Start, top) >= (bottom - top) * 0.75);
        }

        private int CutIndex(double point)
        {
            int nearest = 0;
            for (int i = 1; i < Columns.Length; i++)
                if (Math.Abs(Columns[i] - point) < Math.Abs(Columns[nearest] - point))
                    nearest = i;
            return nearest;
        }

        private static bool Near(double a, double b, double tolerance) { return Math.Abs(a - b) <= tolerance; }

        private static double[] Positions(IEnumerable<double> items, double tolerance)
        {
            var result = new List<double>();
            foreach (double value in items.OrderBy(x => x))
                if (result.Count == 0 || value - result[result.Count - 1] > tolerance)
                    result.Add(value);
            return result.ToArray();
        }

        private static PdfMark[][] LinesWithin(IEnumerable<PdfMark[]> lines, double first, double last)
        {
            return lines.Where(line => line[0].Baseline - line[0].FontSize * 0.35 >= first &&
                line[0].Baseline - line[0].FontSize * 0.35 < last).ToArray();
        }

        private static List<PdfMark[]> TextRows(List<PdfMark> marks)
        {
            var output = new List<PdfMark[]>();
            var bucket = new List<PdfMark>();
            double line = 0;
            foreach (PdfMark mark in marks.OrderBy(mark => mark.Baseline))
            {
                if (bucket.Count > 0 && mark.Baseline - line > Math.Max(1.8, Math.Min(4.7, mark.FontSize * 0.31)))
                {
                    output.Add(bucket.OrderBy(item => item.Left).ToArray());
                    bucket.Clear();
                }
                if (bucket.Count == 0)
                    line = mark.Baseline;
                bucket.Add(mark);
            }
            if (bucket.Count > 0)
                output.Add(bucket.OrderBy(item => item.Left).ToArray());
            return output;
        }

        private static string Combine(PdfMark[] line)
        {
            var result = new StringBuilder();
            PdfMark previous = null;
            foreach (PdfMark mark in line)
            {
                if (previous != null)
                {
                    double gap = mark.Left - previous.Right;
                    bool continuous = previous.SourceIndex >= 0 && previous.SourceIndex == mark.PreviousIndex;
                    if (continuous ? mark.LeadingSpace : gap > Math.Max(3.8, mark.FontSize * 0.37))
                        result.Append(' ');
                }
                result.Append(mark.Text);
                previous = mark;
            }
            return result.ToString();
        }
    }
}
