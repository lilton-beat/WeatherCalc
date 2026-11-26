// Copyright 2026 Derek Birnie
//
// Licensed under the Apache License, Version 2.0 (the "License");
// you may not use this file except in compliance with the License.
// You may obtain a copy of the License at
//
//     http://www.apache.org/licenses/LICENSE-2.0
//
// Unless required by applicable law or agreed to in writing, software
// distributed under the License is distributed on an "AS IS" BASIS,
// WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.
// See the License for the specific language governing permissions and
// limitations under the License.

using ScottPlot;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;

namespace WeatherCalc
{

    public static class ScottWaveChart
    {
        /// <summary>
        /// Entry point: parse the file, filter by date range, and generate the plot.
        /// </summary>
        public static void PlotWavesFromFile(
            string txtPath,
            DateTime start,
            DateTime end)
        {
            // parse the file and filter by date

            List<DateTime> dateTimes = new List<DateTime>();
            List<double> waveH = new List<double>();
            List<double> waveD = new List<double>();
            List<double> waveP = new List<double>();

            ParseFile(txtPath, start, end, dateTimes, waveH, waveD, waveP);

            if (dateTimes.Count == 0)
                throw new InvalidOperationException("No data in the requested time range.");

            // ScottPlot uses numeric X values; convert DateTime to OADate
            double[] xs = dateTimes.Select(d => d.ToOADate()).ToArray();
            double[] ysH = waveH.ToArray();
            double[] ysD = waveD.ToArray();
            double[] ysP = waveP.ToArray();

            // create and style the plot
            Plot plot = CreatePlot(
                xs,
                ysH,
                ysD,
                ysP,
                dateTimes[0],
                dateTimes[dateTimes.Count - 1]);

            // save PNG beside the text file with A4-like sizing and border
            SavePlotAsA4PngBesideTxt(plot, txtPath);
        }

        /// Parse the text file and populate lists.

        private static void ParseFile(
            string txtPath,
            DateTime start,
            DateTime end,
            List<DateTime> dateTimes,
            List<double> waveH,
            List<double> waveD,
            List<double> waveP)
        {
            string[] lines = File.ReadAllLines(txtPath);
            if (lines.Length <= 2)
                return;

            // File format:
            //  line 0: Criterion is: WaveH <= 2.0
            //  line 1: DateTime     T/F   WaveH  WaveD    WaveP   WindS  WindD   WindG
            //  line 2+: data rows
            string[] dataLines = lines
                .Skip(2) // skip the two header lines explicitly
                .Where(l => !string.IsNullOrWhiteSpace(l))
                .ToArray();

            CultureInfo culture = CultureInfo.InvariantCulture;
            const string IsoFormat = "yyyy-MM-dd'T'HH:mm:ss"; // 2000-01-01T00:00:00

            foreach (string line in dataLines)
            {
                // split by whitespace, ignore empty pieces
                string[] parts = line.Split((char[])null, StringSplitOptions.RemoveEmptyEntries);

                // expected columns:
                // 0: DateTime (ISO, e.g., 2000-01-01T00:00:00)
                // 1: T/F
                // 2: WaveH
                // 3: WaveD
                // 4: WaveP
                // 5: WindS
                // 6: WindD
                // 7: WindG
                if (parts.Length < 8)
                    continue;

                // parse DateTime strictly as ISO 8601 without timezone
                if (!DateTime.TryParseExact(
                        parts[0],
                        IsoFormat,
                        culture,
                        DateTimeStyles.None,
                        out DateTime dt))
                {
                    continue;
                }

                // filter by requested period (inclusive)
                if (dt < start || dt > end)
                    continue;

                if (!double.TryParse(parts[2], NumberStyles.Any, culture, out double s))
                    continue;

                if (!double.TryParse(parts[3], NumberStyles.Any, culture, out double d))
                    continue;

                if (!double.TryParse(parts[4], NumberStyles.Any, culture, out double g))
                    continue;

                dateTimes.Add(dt);
                waveH.Add(s);
                waveD.Add(d);
                waveP.Add(g);
            }
        }

        /// <summary>
        /// Build the ScottPlot figure with axes, labels, line styles, etc.
        /// </summary>
        private static Plot CreatePlot(
            double[] xs,
            double[] ysH,
            double[] ysD,
            double[] ysP,
            DateTime first,
            DateTime last)
        {
            Plot plot = new Plot();

            // X-axis as DateTime: format bottom axis labels as dates/times
            plot.Axes.DateTimeTicksBottom(); // ScottPlot 5 helper for DateTime X-axis [web:12][web:17]

            // Title with requested format
            string title = $"Wave Statistics for Period {first:yyyy-MM-dd HH:mm} to {last:yyyy-MM-dd HH:mm}";
            plot.Title(title); // helper for figure title [web:21]

            // Configure axes
            var bottomAxis = plot.Axes.Bottom;

            var leftAxis = plot.Axes.Left;
            leftAxis.Label.Text = "Significant Wave Height and Period"; // left Y-axis label [web:21]

            var rightAxis = plot.Axes.Right;
            rightAxis.Label.Text = "Wave Direction"; // right Y-axis label [web:21]
            rightAxis.IsVisible = true;

            // Make title and axis labels larger
            plot.Axes.Title.Label.FontSize = 48;        // bigger title [web:43][web:45]
            leftAxis.Label.FontSize = 36;              // left Y label larger [web:43][web:45]
            rightAxis.Label.FontSize = 36;             // right Y label larger [web:43][web:45]
            bottomAxis.Label.FontSize = 36;            // X-axis label (if you set one) 

            // WaveH (solid line, left axis)
            var waveHLine = plot.Add.SignalXY(xs, ysH);
            waveHLine.Axes.XAxis = bottomAxis;
            waveHLine.Axes.YAxis = leftAxis;
            waveHLine.LegendText = "WaveH";
            waveHLine.LineWidth = 4; // 2× thicker [web:20]
            waveHLine.LinePattern = ScottPlot.LinePattern.Solid; // continuous [web:20][web:22]

            // WaveP (dashed line, left axis)
            var wavePLine = plot.Add.SignalXY(xs, ysP);
            wavePLine.Axes.XAxis = bottomAxis;
            wavePLine.Axes.YAxis = leftAxis;
            wavePLine.LegendText = "WaveP";
            wavePLine.LineWidth = 4;
            wavePLine.LinePattern = ScottPlot.LinePattern.Dashed; // dashed [web:20][web:22]

            // WaveD (dotted line, right axis)
            var waveDLine = plot.Add.SignalXY(xs, ysD);
            waveDLine.Axes.XAxis = bottomAxis;
            waveDLine.Axes.YAxis = rightAxis;
            waveDLine.LegendText = "WaveD";
            waveDLine.LineWidth = 4;
            waveDLine.LinePattern = ScottPlot.LinePattern.Dotted; // dotted [web:20][web:22]

            // Legend
            plot.Legend.IsVisible = true;
            plot.Legend.Alignment = ScottPlot.Alignment.UpperRight; // place legend in upper-right corner
            plot.Legend.FontSize = 48; // make legend text larger [web:43][web:45]

            // Explicit X limits to exactly the requested date range
            plot.Axes.SetLimitsX(first.ToOADate(), last.ToOADate());

            return plot;
        }

        /// <summary>
        /// Save the plot as a PNG with an A4-like landscape aspect and borders.
        /// </summary>
        private static void SavePlotAsA4PngBesideTxt(Plot plot, string txtPath)
        {
            // 300 DPI A4: 2480 x 3508 (portrait). For landscape, swap.
            // So figure size is 3508 (width) x 2480 (height). [web:29][web:25]
            int width = 3508;
            int height = 2480;

            // 2 cm ≈ 0.787 inches. At 300 DPI that's about 236 pixels.
            // We'll use 240 px for simplicity. [web:29][web:25]
            int borderPx = 240;

            // Fix layout so the data area has fixed pixel padding from the edge of the figure. [web:29]
            // This ensures a true border in physical units when printed.
            var padding = new ScottPlot.PixelPadding(
                left: borderPx,
                right: borderPx,
                bottom: borderPx,
                top: borderPx);

            plot.Layout.Fixed(padding); // ScottPlot 5 layout API [web:29][web:25]

            string dir = Path.GetDirectoryName(txtPath) ?? Directory.GetCurrentDirectory();
            string fileNameWithoutExt = Path.GetFileNameWithoutExtension(txtPath);
            string pngPath = Path.Combine(dir, fileNameWithoutExt + "_WavePlot.png");

            // Save at full A4 landscape resolution.
            plot.SavePng(pngPath, width, height); // [web:26][web:20]
        }
    }
}