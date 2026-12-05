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

// Use of ScottPlot library for generating histograms of weather delay data
// is subject to the terms of the Apache License, Version 2.0. Reference: https://github.com/ScottPlot/ScottPlot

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
        public static void PlotWavesFromFile(
            string txtPath,
            DateTime start,
            DateTime end)
        {

            List<DateTime> dateTimes = new List<DateTime>();
            List<double> waveH = new List<double>();
            List<double> waveD = new List<double>();
            List<double> waveP = new List<double>();

            ParseFile(txtPath, start, end, dateTimes, waveH, waveD, waveP);

            if (dateTimes.Count == 0)
                throw new InvalidOperationException("No data in the requested time range.");

            double[] xs = dateTimes.Select(d => d.ToOADate()).ToArray();
            double[] ysH = waveH.ToArray();
            double[] ysD = waveD.ToArray();
            double[] ysP = waveP.ToArray();

            Plot plot = CreatePlot(
                xs,
                ysH,
                ysD,
                ysP,
                dateTimes[0],
                dateTimes[dateTimes.Count - 1]);

            SavePlotAsA4PngBesideTxt(plot, txtPath);
        }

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

            string[] dataLines = lines
                .Skip(2)
                .Where(l => !string.IsNullOrWhiteSpace(l))
                .ToArray();

            CultureInfo culture = CultureInfo.InvariantCulture;
            const string IsoFormat = "yyyy-MM-dd'T'HH:mm:ss"; // 2000-01-01T00:00:00

            foreach (string line in dataLines)
            {
                string[] parts = line.Split((char[])null, StringSplitOptions.RemoveEmptyEntries);

                if (parts.Length < 8)
                    continue;

                if (!DateTime.TryParseExact(
                        parts[0],
                        IsoFormat,
                        culture,
                        DateTimeStyles.None,
                        out DateTime dt))
                {
                    continue;
                }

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

        private static Plot CreatePlot(
            double[] xs,
            double[] ysH,
            double[] ysD,
            double[] ysP,
            DateTime first,
            DateTime last)
        {
            Plot plot = new Plot();

            plot.Axes.DateTimeTicksBottom();

            string title = $"Wave Statistics for Period {first:yyyy-MM-dd HH:mm} to {last:yyyy-MM-dd HH:mm}";
            plot.Title(title);

            var bottomAxis = plot.Axes.Bottom;

            var leftAxis = plot.Axes.Left;
            leftAxis.Label.Text = "Significant Wave Height and Period"; 

            var rightAxis = plot.Axes.Right;
            rightAxis.Label.Text = "Wave Direction"; 
            rightAxis.IsVisible = true;

            plot.Axes.Title.Label.FontSize = 48;       
            leftAxis.Label.FontSize = 36;              
            rightAxis.Label.FontSize = 36;            
            bottomAxis.Label.FontSize = 36;          

            var waveHLine = plot.Add.SignalXY(xs, ysH);
            waveHLine.Axes.XAxis = bottomAxis;
            waveHLine.Axes.YAxis = leftAxis;
            waveHLine.LegendText = "WaveH";
            waveHLine.LineWidth = 4; 
            waveHLine.LinePattern = ScottPlot.LinePattern.Solid; 

            var wavePLine = plot.Add.SignalXY(xs, ysP);
            wavePLine.Axes.XAxis = bottomAxis;
            wavePLine.Axes.YAxis = leftAxis;
            wavePLine.LegendText = "WaveP";
            wavePLine.LineWidth = 4;
            wavePLine.LinePattern = ScottPlot.LinePattern.Dashed; 

            var waveDLine = plot.Add.SignalXY(xs, ysD);
            waveDLine.Axes.XAxis = bottomAxis;
            waveDLine.Axes.YAxis = rightAxis;
            waveDLine.LegendText = "WaveD";
            waveDLine.LineWidth = 4;
            waveDLine.LinePattern = ScottPlot.LinePattern.Dotted; 

            plot.Legend.IsVisible = true;
            plot.Legend.Alignment = ScottPlot.Alignment.UpperRight; 
            plot.Legend.FontSize = 48; 

            plot.Axes.SetLimitsX(first.ToOADate(), last.ToOADate());

            return plot;
        }
        private static void SavePlotAsA4PngBesideTxt(Plot plot, string txtPath)
        {
            int width = 3508;
            int height = 2480;
            int borderPx = 240;

            var padding = new ScottPlot.PixelPadding(
                left: borderPx,
                right: borderPx,
                bottom: borderPx,
                top: borderPx);

            plot.Layout.Fixed(padding);

            string dir = Path.GetDirectoryName(txtPath) ?? Directory.GetCurrentDirectory();
            string fileNameWithoutExt = Path.GetFileNameWithoutExtension(txtPath);
            string pngPath = Path.Combine(dir, fileNameWithoutExt + "_WavePlot.png");

            plot.SavePng(pngPath, width, height);
        }
    }
}