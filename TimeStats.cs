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

using System;
using System.Collections.Generic;
using System.Linq;

public class TimeStats
{
    public struct StatsResult
    {
        public double Mean, Max, Min, P10, P30, P50, P70, P90, ShapeK, ScaleLambda;
    }

    public struct ResultExceedance
    {
        public double Mean, Max, Min, MeanE90, E0, E10, E20, E30, E40, E50, E60, E70, E80, E90, E100;
    }

    public static ResultExceedance Calculate(List<double> data)
    {
        if (data == null || data.Count == 0) throw new ArgumentException("Empty data.");

        var sorted = data.OrderBy(x => x).ToList();
        int n = sorted.Count;

        // Basic Stats (Zeros are naturally included here)
        double mean = sorted.Average();
        double max = sorted[n - 1];
        double min = sorted[0];
        double p10 = GetPercentile(sorted, 0.10);
        double p30 = GetPercentile(sorted, 0.30);
        double p50 = GetPercentile(sorted, 0.50);
        double p70 = GetPercentile(sorted, 0.70);
        double p90 = GetPercentile(sorted, 0.90);
        // the E values are percentages of exceedance, since the results are non-linear and
        // not a mathematical distribution
        double e0 = GetPercentile(sorted, 0.0);
        double e10 = GetPercentile(sorted, 0.10);
        double e20 = GetPercentile(sorted, 0.20);
        double e30 = GetPercentile(sorted, 0.30);
        double e40 = GetPercentile(sorted, 0.40);
        double e50 = GetPercentile(sorted, 0.50);
        double e60 = GetPercentile(sorted, 0.60);
        double e70 = GetPercentile(sorted, 0.70);
        double e80 = GetPercentile(sorted, 0.80);
        double e90 = GetPercentile(sorted, 0.90);
        double e100 = GetPercentile(sorted, 1.0);

        // calculate the mean of the highest 10% of the data (E90)
        double meanE90 = sorted.Skip((int)(0.9 * n)).Average();

        // Weibull MLE with Zero-Handling
        // We use a tiny offset for the Log operations to prevent Infinity errors.
        // For time delays in hours, 1e-7 (0.3 milliseconds) is usually negligible.
        double eps = 1e-7;

        double shapeK = EstimateShape(sorted, eps);
        double scaleLambda = Math.Pow(sorted.Select(x => Math.Pow(Math.Max(x, eps), shapeK)).Average(), 1.0 / shapeK);

        return new ResultExceedance
        {
            Mean = mean,
            Max = max,
            Min = min,
            MeanE90 = meanE90,
            E0 = e0,
            E10 = e10,
            E20 = e20,
            E30 = e30,
            E40 = e40,
            E50 = e50,
            E60 = e60,
            E70 = e70,
            E80 = e80,
            E90 = e90,
            E100 = e100
        };
    }

    private static double EstimateShape(List<double> data, double eps)
    {
        double k = 1.0;
        for (int i = 0; i < 100; i++)
        {
            double sumPowK = 0, sumPowKLog = 0, sumPowKLog2 = 0, sumLog = 0;

            foreach (var val in data)
            {
                double x = Math.Max(val, eps); // The "Zero-Fix"
                double lnX = Math.Log(x);
                double x_k = Math.Pow(x, k);

                sumPowK += x_k;
                sumPowKLog += x_k * lnX;
                sumPowKLog2 += x_k * lnX * lnX;
                sumLog += lnX;
            }

            double f = (sumPowKLog / sumPowK) - (1.0 / k) - (sumLog / data.Count);
            double df = (sumPowKLog2 / sumPowK) - Math.Pow(sumPowKLog / sumPowK, 2) + (1.0 / (k * k));

            double nextK = k - f / df;
            if (Math.Abs(nextK - k) < 1e-6) return nextK;
            k = nextK;
        }
        return k;
    }

    private static double GetPercentile(List<double> sorted, double p)
    {
        double index = p * (sorted.Count - 1);
        int low = (int)Math.Floor(index);
        int high = (int)Math.Ceiling(index);
        if (low == high) return sorted[low];
        return sorted[low] + (index - low) * (sorted[high] - sorted[low]);
    }
}