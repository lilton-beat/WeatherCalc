using Microsoft.Office.Interop.MSProject;
using MigraDoc.DocumentObjectModel;
using MigraDoc.DocumentObjectModel.Tables;
using MigraDoc.Rendering;
using PdfSharp.Pdf;
using PdfSharp.Pdf.IO;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;

// NuGet: PDFsharp-MigraDoc (6.1 or later; pulls in PdfSharp automatically)
// Works on .NET Framework 4.7.2 (Core build uses the .NET Standard 2.0 package).

namespace WeatherCalc
{
   



    public class DelayStat
    {
        public int Hours { get; set; }
        public double Days { get; set; }

        public DelayStat(double h)
        {
            // Claude suggests:
            Hours = (int)Math.Round(h, MidpointRounding.AwayFromZero);
            //Hours = (int)h;
            Days = Math.Round(h / 24.0 * 2.0, MidpointRounding.AwayFromZero) / 2.0;
        }
    }

    public class MigraWeatherImpactReportData
    {
        public string OutputDirectory { get; set; } = string.Empty;
        public int TotalSteps { get; set; }
        public SortedSet<string> CalendarSet { get; set; }
        public string Schedule { get; set; }
        public string Northing { get; set; }
        public string Easting { get; set; }
        public DateTime ProjectStartDate { get; set; }
        public string StartTaskName { get; set; }
        public string EndTaskName { get; set; }
        public DateTime StartTaskStart { get; set; }
        public DateTime EndTaskEnd { get; set; }
        public int DurationHours { get; set; }
        public int DurationDays { get; set; }
        public List<string> Calendars { get; set; }
        public DelayStat Mean { get; set; }
        public DelayStat Max { get; set; }
        public DelayStat Min { get; set; }
        public DelayStat MeanE90 { get; set; }
        public DelayStat E0 { get; set; }
        public DelayStat E10 { get; set; }
        public DelayStat E20 { get; set; }
        public DelayStat E30 { get; set; }
        public DelayStat E40 { get; set; }
        public DelayStat E50 { get; set; }
        public DelayStat E60 { get; set; }
        public DelayStat E70 { get; set; }
        public DelayStat E80 { get; set; }
        public DelayStat E90 { get; set; }
        public DelayStat E100 { get; set; }

    }

    public class MigraTaskRangeReportData
    {
        public string OutputDirectory { get; set; } = string.Empty;
        public int TotalSteps { get; set; }
        public string StartTaskName { get; set; }
        public string EndTaskName { get; set; }
        public DateTime StartTaskStart { get; set; }
        public DateTime EndTaskEnd { get; set; }
        public int RangeDurationHours { get; set; }
        public int RangeDurationDays { get; set; }
        public DelayStat Mean { get; set; }
        public DelayStat Max { get; set; }
        public DelayStat Min { get; set; }
        public DelayStat MeanE90 { get; set; }
        public DelayStat E0 { get; set; }
        public DelayStat E10 { get; set; }
        public DelayStat E20 { get; set; }
        public DelayStat E30 { get; set; }
        public DelayStat E40 { get; set; }
        public DelayStat E50 { get; set; }
        public DelayStat E60 { get; set; }
        public DelayStat E70 { get; set; }
        public DelayStat E80 { get; set; }
        public DelayStat E90 { get; set; }
        public DelayStat E100 { get; set; }

    }
    public static class PdfMerger
    {
        public static void Merge(IEnumerable<byte[]> pdfs, string outputPath)
        {
            using (var output = new PdfDocument())
            {
                foreach (var bytes in pdfs)
                {
                    using (var ms = new MemoryStream(bytes))
                    using (var input = PdfReader.Open(ms, PdfDocumentOpenMode.Import))
                    {
                        foreach (PdfPage page in input.Pages)
                            output.AddPage(page);
                    }
                }
                output.Save(outputPath);
            }
        }
    }

    public static class MigraRangeImpactReport
    {
        // Same colour as QuestPDF's Colors.Blue.Lighten5 (#E3F2FD)
        private static readonly Color PaleBlue = new Color(227, 242, 253);

        // Builds the report and saves it as a PDF file.
        public static string Generate(
            MigraTaskRangeReportData data,
            string histogramImagePath,
            string outputPdfPath)
        {
            var document = CreateRangeDocument(data, histogramImagePath);

            var renderer = new PdfDocumentRenderer { Document = document };
            renderer.RenderDocument();
            renderer.PdfDocument.Save(outputPdfPath);

            return outputPdfPath;
        }
        public static Document CreateRangeDocument(
            MigraTaskRangeReportData data,
            string histogramImagePath)
        {
            // Read images into memory up front so no file lock is held.
            // MigraDoc accepts images as "base64:..." strings instead of file paths.
            string histogramSource = "base64:" + Convert.ToBase64String(File.ReadAllBytes(histogramImagePath));

            var document = new Document();
            document.Info.Title = "Task Range Impact Report";

            // Default text style (12pt)
            var normal = document.Styles[StyleNames.Normal];
            normal.Font.Name = "Arial";
            normal.Font.Size = 12;

            var section = document.AddSection();
            section.PageSetup.PageFormat = PageFormat.A4;
            section.PageSetup.LeftMargin = Unit.FromCentimeter(1.5);
            section.PageSetup.RightMargin = Unit.FromCentimeter(1.5);
            section.PageSetup.TopMargin = Unit.FromCentimeter(1.5);
            section.PageSetup.BottomMargin = Unit.FromCentimeter(1.5);

            const double contentWidthCm = 21.0 - 3.0; // A4 width minus left/right margins

            // #2 Report title, centred
            var title = section.AddParagraph("Task Range Impact Report");
            title.Format.Alignment = ParagraphAlignment.Center;
            title.Format.SpaceBefore = 14;
            title.Format.SpaceAfter = 14;
            title.Format.Font.Size = 12;
            title.Format.Font.Bold = true;

            // Histogram: 13cm x 9cm PNG, centred
            var imagePara = section.AddParagraph();
            imagePara.Format.Alignment = ParagraphAlignment.Center;
            imagePara.Format.SpaceAfter = 14;
            var histogram = imagePara.AddImage(histogramSource);
            histogram.LockAspectRatio = false;
            histogram.Width = Unit.FromCentimeter(13);
            histogram.Height = Unit.FromCentimeter(9);

            // #3 Two-column details table (7cm + 9cm = 16cm), centred
            var table = section.AddTable();
            table.Borders.Visible = false;
            table.Rows.LeftIndent = Unit.FromCentimeter((contentWidthCm - 16) / 2);
            table.AddColumn(Unit.FromCentimeter(7));   // labels
            table.AddColumn(Unit.FromCentimeter(9));   // values

            // Lets very long names with no spaces (such as file names) wrap inside the cell
            string Breakable(string s) =>
                s?.Replace("_", "_\u200B").Replace("\\", "\\\u200B").Replace("-", "-\u200B").Replace(".", ".\u200B");

            void Row(string label, string value, bool boldLabel = false)
            {
                var row = table.AddRow();
                var labelPara = row.Cells[0].AddParagraph(label);
                if (boldLabel) labelPara.Format.Font.Bold = true;
                row.Cells[1].AddParagraph(Breakable(value));
            }

            void Blank()
            {
                var row = table.AddRow();
                row.Cells[0].AddParagraph("");
                row.Cells[1].AddParagraph("");
            }
            Row("SampleSize:", $"{data.TotalSteps}", boldLabel: true);
            Blank();
            Row("Output Directory:", data.OutputDirectory, boldLabel: true);
            Blank();
            Row("Range Start Task:", data.StartTaskName, boldLabel: true);
            // change next row to show hours and minutes as well as days, e.g. "123 (5.0)" becomes "123h 0m (5.0)"
            Row("Range Start Date:", data.StartTaskStart == DateTime.MinValue ? "N/A" : data.StartTaskStart.ToString("dd/MM/yyyy HH:mm"));
            Blank();
            Row("Range Finish Task:", data.EndTaskName, boldLabel: true);
            Row("Range Finish Date:", data.EndTaskEnd == DateTime.MinValue ? "N/A" : data.EndTaskEnd.ToString("dd/MM/yyyy HH:mm"));
            Blank();
            Row("Task Range Duration hours (days):", $"{data.RangeDurationHours} ({data.RangeDurationDays})", boldLabel: true);
            Blank();
            Row("Delay:", "hours (days)", boldLabel: true);
            Row("Mean", $"{Math.Round((double)data.Mean.Hours):0} ({Math.Round(data.Mean.Days * 2) / 2.0:0.0})");
            Row("CVar at 90% confidence", $"{Math.Round((double)data.MeanE90.Hours):0} ({Math.Round(data.MeanE90.Days * 2) / 2.0:0.0})");
            Row("Minimum", $"{Math.Round((double)data.Min.Hours):0} ({Math.Round(Math.Abs(data.Min.Days) * 2) / 2.0 * Math.Sign(data.Min.Days):0.0})");
            Row("90% Exceedance", $"{Math.Round((double)data.E10.Hours):0} ({Math.Round(data.E10.Days * 2) / 2.0:0.0})");
            Row("70% Exceedance", $"{Math.Round((double)data.E30.Hours):0} ({Math.Round(data.E30.Days * 2) / 2.0:0.0})");
            Row("50% Exceedance", $"{Math.Round((double)data.E50.Hours):0} ({Math.Round(data.E50.Days * 2) / 2.0:0.0})");
            Row("30% Exceedance", $"{Math.Round((double)data.E70.Hours):0} ({Math.Round(data.E70.Days * 2) / 2.0:0.0})");
            Row("10% Exceedance", $"{Math.Round((double)data.E90.Hours):0} ({Math.Round(data.E90.Days * 2) / 2.0:0.0})");
            Row("Maximum", $"{Math.Round((double)data.Max.Hours):0} ({Math.Round(data.Max.Days * 2) / 2.0:0.0})");

            return document;
        }

        // Convenience: render an already-built document to a stream.
        public static void RenderToStream(Document document, Stream output)
        {
            var renderer = new PdfDocumentRenderer { Document = document };
            renderer.RenderDocument();
            renderer.PdfDocument.Save(output, false);
        }
    }

    public static class MigraImpactReport
    {
        private static readonly Color PaleBlue = new Color(227, 242, 253);

        // Builds the report and saves it as a PDF file.
        public static string Generate(
            MigraWeatherImpactReportData data,
            string logoPath,
            string histogramImagePath,
            string outputPdfPath)
        {
            var document = CreateDocument(data, logoPath, histogramImagePath);

            var renderer = new PdfDocumentRenderer { Document = document };
            renderer.RenderDocument();
            renderer.PdfDocument.Save(outputPdfPath);

            return outputPdfPath;
        }

        // Builds the report as a MigraDoc Document without rendering it.
        // The caller decides what to do with it (render to a file, a stream, etc.).
        public static Document CreateDocument(
            MigraWeatherImpactReportData data,
            string logoPath,
            string histogramImagePath)
        {
            // Read images into memory up front so no file lock is held.
            // MigraDoc accepts images as "base64:..." strings instead of file paths.
            string logoSource = "base64:" + Convert.ToBase64String(File.ReadAllBytes(logoPath));
            string histogramSource = "base64:" + Convert.ToBase64String(File.ReadAllBytes(histogramImagePath));

            var document = new Document();
            document.Info.Title = "Impact Report";

            // Default text style (12pt)
            var normal = document.Styles[StyleNames.Normal];
            normal.Font.Name = "Arial";
            normal.Font.Size = 12;

            var section = document.AddSection();
            section.PageSetup.PageFormat = PageFormat.A4;
            section.PageSetup.LeftMargin = Unit.FromCentimeter(1.5);
            section.PageSetup.RightMargin = Unit.FromCentimeter(1.5);
            section.PageSetup.TopMargin = Unit.FromCentimeter(1.5);
            section.PageSetup.BottomMargin = Unit.FromCentimeter(1.5);

            const double contentWidthCm = 21.0 - 3.0; // A4 width minus left/right margins

            // #1 Title + logo on a shared pale-blue band
            var banner = section.AddTable();
            banner.Borders.Visible = false;
            banner.Shading.Color = PaleBlue;
            banner.TopPadding = 10;
            banner.BottomPadding = 10;
            banner.LeftPadding = 10;
            banner.RightPadding = 10;
            banner.AddColumn(Unit.FromCentimeter(2.5));
            banner.AddColumn(Unit.FromCentimeter(contentWidthCm - 2.5));

            var bannerRow = banner.AddRow();
            bannerRow.VerticalAlignment = VerticalAlignment.Center;

            var logo = bannerRow.Cells[0].AddParagraph().AddImage(logoSource);
            logo.LockAspectRatio = true;
            logo.Width = Unit.FromPoint(60);

            var bannerText = bannerRow.Cells[1].AddParagraph("Weather Navigator V1.0.0");
            bannerText.Format.LeftIndent = Unit.FromCentimeter(0.5);
            bannerText.Format.Font.Size = 18;
            bannerText.Format.Font.Bold = true;

            // #2 Report title, centred
            var title = section.AddParagraph("Impact Report");
            title.Format.Alignment = ParagraphAlignment.Center;
            title.Format.SpaceBefore = 14;
            title.Format.SpaceAfter = 14;
            title.Format.Font.Size = 18;
            title.Format.Font.Bold = true;

            // Histogram: 13cm x 9cm PNG, centred
            var imagePara = section.AddParagraph();
            imagePara.Format.Alignment = ParagraphAlignment.Center;
            imagePara.Format.SpaceAfter = 14;
            var histogram = imagePara.AddImage(histogramSource);
            histogram.LockAspectRatio = false;
            histogram.Width = Unit.FromCentimeter(13);
            histogram.Height = Unit.FromCentimeter(9);

            // #3 Two-column details table (7cm + 9cm = 16cm), centred
            var table = section.AddTable();
            table.Borders.Visible = false;
            table.Rows.LeftIndent = Unit.FromCentimeter((contentWidthCm - 16) / 2);
            table.AddColumn(Unit.FromCentimeter(7));   // labels
            table.AddColumn(Unit.FromCentimeter(9));   // values

            // Lets very long names with no spaces (such as file names) wrap inside the cell
            string Breakable(string s) =>
                s?.Replace("_", "_\u200B").Replace("\\", "\\\u200B").Replace("-", "-\u200B").Replace(".", ".\u200B");

            void Row(string label, string value, bool boldLabel = false)
            {
                var row = table.AddRow();
                var labelPara = row.Cells[0].AddParagraph(label);
                if (boldLabel) labelPara.Format.Font.Bold = true;
                row.Cells[1].AddParagraph(Breakable(value));
            }

            void Blank()
            {
                var row = table.AddRow();
                row.Cells[0].AddParagraph("");
                row.Cells[1].AddParagraph("");
            }

            Row("Schedule File:", data.Schedule, boldLabel: true);
            Row("Location:", $"{data.Northing}, {data.Easting}");
            Row("Project Start Date:", data.ProjectStartDate.ToString("dd/MM/yyyy"));
            Row("Project Duration hours (days):", $"{data.DurationHours} ({data.DurationDays})");
            Blank();
            Row("Sample Size:", $"{data.TotalSteps}", boldLabel: true);
            Blank();
            Row("Output Directory:", data.OutputDirectory, boldLabel: true);
            Blank();
            Row("Calendars:", "", boldLabel: true);
            // revise the next 2 rows to use both columns for calendar names, and wrap long names with no spaces
            var calendars = data.CalendarSet.ToList();
            for (int i = 0; i < calendars.Count; i += 2)
            {
                var row = table.AddRow();
                row.Cells[0].AddParagraph(Breakable(calendars[i]));
                if (i + 1 < calendars.Count)
                    row.Cells[1].AddParagraph(Breakable(calendars[i + 1]));
                else
                    row.Cells[1].AddParagraph("");
            }

            Blank();
            Row("Delay:", "hours (days)", boldLabel: true);
            Row("Mean", $"{Math.Round((double)data.Mean.Hours):0} ({Math.Round(data.Mean.Days * 2) / 2.0:0.0})");
            Row("CVar at 90% confidence", $"{Math.Round((double)data.MeanE90.Hours):0} ({Math.Round(data.MeanE90.Days * 2) / 2.0:0.0})");
            Row("Minimum", $"{Math.Round((double)data.Min.Hours):0} ({Math.Round(Math.Abs(data.Min.Days) * 2) / 2.0 * Math.Sign(data.Min.Days):0.0})");
            Row("90% Exceedance", $"{Math.Round((double)data.E10.Hours):0} ({Math.Round(data.E10.Days * 2) / 2.0:0.0})");
            Row("70% Exceedance", $"{Math.Round((double)data.E30.Hours):0} ({Math.Round(data.E30.Days * 2) / 2.0:0.0})");
            Row("50% Exceedance", $"{Math.Round((double)data.E50.Hours):0} ({Math.Round(data.E50.Days * 2) / 2.0:0.0})");
            Row("30% Exceedance", $"{Math.Round((double)data.E70.Hours):0} ({Math.Round(data.E70.Days * 2) / 2.0:0.0})");
            Row("10% Exceedance", $"{Math.Round((double)data.E90.Hours):0} ({Math.Round(data.E90.Days * 2) / 2.0:0.0})");
            Row("Maximum", $"{Math.Round((double)data.Max.Hours):0} ({Math.Round(data.Max.Days * 2) / 2.0:0.0})");

            return document;
        }

        // Convenience: render an already-built document to a stream.
        public static void RenderToStream(Document document, Stream output)
        {
            var renderer = new PdfDocumentRenderer { Document = document };
            renderer.RenderDocument();
            renderer.PdfDocument.Save(output, false);
        }
    }
}

