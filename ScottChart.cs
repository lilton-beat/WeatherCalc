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


using System;
using System.Collections.Generic;
using System.Linq;

namespace WeatherCalc
{
    public static class HistogramGenerator
    {
        private const double TargetWidthCm = 13.0;
        private const double TargetHeightCm = 9.0;
        private const int Dpi = 300;

        public static string SaveDelayHistogram(
            List<int> delay,
            string outputPath,
            ScottPlot.Color barColor,
            double gapFraction = 0.2)
        {
            if (delay is null || delay.Count == 0)
            {
                delay = new List<int> { 0 };
            }

            double[] values = delay.Select(d => (double)d).ToArray();

            // construction of histogram with fixed bin size of 24 hours (1 day)
            // and allowing for negative values (delays) to be included in the histogram
            const double binSize = 24;

            double min = values.Min();
            double max = values.Max();

            double firstBin = Math.Floor(min / binSize) * binSize;

            int binCount = Math.Max(
                1,
                (int)Math.Ceiling((max - firstBin) / binSize));

            double lastBin = firstBin + binCount * binSize;

            var hist = ScottPlot.Statistics.Histogram.WithBinSize(
                binSize,
                firstBin,
                lastBin);

            hist.AddRange(values);

            var plt = new ScottPlot.Plot();
            var barPlot = plt.Add.Bars(hist.Bins, hist.Counts);

            foreach (var bar in barPlot.Bars)
            {
                bar.Size = binSize * (1.0 - gapFraction);
                bar.FillColor = ScottPlot.Colors.White;
                bar.LineColor = barColor;
                bar.LineWidth = 4;
                bar.FillHatch = new ScottPlot.Hatches.Striped(
                    ScottPlot.Hatches.StripeDirection.DiagonalDown);
                bar.FillHatchColor = barColor;
            }

            plt.XLabel("Schedule Impact (Hours)");
            plt.YLabel("Frequency");

            plt.Axes.Title.Label.FontSize = 56;
            plt.Axes.Bottom.Label.FontSize = 44;
            plt.Axes.Left.Label.FontSize = 44;
            plt.Axes.Bottom.TickLabelStyle.FontSize = 36;
            plt.Axes.Left.TickLabelStyle.FontSize = 36;

            plt.Axes.Margins(bottom: 0);

            int widthPx = (int)Math.Round(TargetWidthCm / 2.54 * Dpi);
            int heightPx = (int)Math.Round(TargetHeightCm / 2.54 * Dpi);

            plt.SavePng(outputPath, widthPx, heightPx);

            return outputPath;
        }
    }
}

