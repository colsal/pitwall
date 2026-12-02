using System;

namespace Pitwall.Addin
{
    /// <summary>
    /// Pure, allocation-light reducers over a window of recent numeric samples
    /// (ordered oldest -> newest). This is where every PW.Stat calculation lives - no
    /// Excel or HH types - so it is unit-tested directly (see SeriesTests). Deterministic
    /// and defensive: each reduce reports whether it could produce a number rather than
    /// inventing one, and a short or empty window can never throw on race day.
    /// </summary>
    public static class Series
    {
        /// <summary>
        /// Outcome of a reduce. Distinguishes "not enough data yet" (blank the cell) from
        /// "you asked for a statistic that doesn't exist" (a formula typo worth surfacing),
        /// so a mistyped stat name never masquerades as a quiet feed.
        /// </summary>
        public enum Result { Ok, InsufficientData, UnknownStat }

        /// <summary>Apply a named statistic to <paramref name="xs"/> (oldest..newest).</summary>
        public static Result Reduce(string stat, double[] xs, out double value)
        {
            value = 0;
            string s = Normalize(stat);
            int n = xs?.Length ?? 0;

            if (s == "count") { value = n; return Result.Ok; }   // the one stat valid on an empty window

            int need = (s == "slope" || s == "delta") ? 2 : 1;
            switch (s)
            {
                case "sum": case "last": case "first": case "min": case "max":
                case "range": case "mean": case "median": case "var": case "std":
                case "slope": case "delta":
                    if (n < need) return Result.InsufficientData;
                    break;
                default:
                    return Result.UnknownStat;
            }

            switch (s)
            {
                case "sum":    value = Sum(xs); break;
                case "last":   value = xs[n - 1]; break;
                case "first":  value = xs[0]; break;
                case "min":    value = Min(xs); break;
                case "max":    value = Max(xs); break;
                case "range":  value = Max(xs) - Min(xs); break;
                case "mean":   value = Sum(xs) / n; break;
                case "median": value = Median(xs); break;
                case "var":    value = Variance(xs); break;
                case "std":    value = Math.Sqrt(Variance(xs)); break;
                case "delta":  value = xs[n - 1] - xs[0]; break;   // net change across the window
                case "slope":  value = Slope(xs); break;           // per-sample trend (least squares)
            }
            return Result.Ok;
        }

        // Common shorthand a strategist will type; map to the canonical name.
        private static string Normalize(string stat)
        {
            string s = (stat ?? "").Trim().ToLowerInvariant();
            switch (s)
            {
                case "avg": case "average":  return "mean";
                case "stdev": case "sd":     return "std";
                case "variance":             return "var";
                default:                     return s;
            }
        }

        private static double Sum(double[] xs) { double t = 0; foreach (double x in xs) t += x; return t; }
        private static double Min(double[] xs) { double m = xs[0]; foreach (double x in xs) if (x < m) m = x; return m; }
        private static double Max(double[] xs) { double m = xs[0]; foreach (double x in xs) if (x > m) m = x; return m; }

        // Population variance (we hold the whole window, not a sample of it).
        private static double Variance(double[] xs)
        {
            double mean = Sum(xs) / xs.Length, s = 0;
            foreach (double x in xs) { double d = x - mean; s += d * d; }
            return s / xs.Length;
        }

        private static double Median(double[] xs)
        {
            double[] c = (double[])xs.Clone();
            Array.Sort(c);
            int n = c.Length;
            return (n % 2 == 1) ? c[n / 2] : (c[n / 2 - 1] + c[n / 2]) / 2.0;
        }

        // Least-squares slope over sample index 0..n-1 (denominator > 0 for n >= 2).
        private static double Slope(double[] xs)
        {
            int n = xs.Length;
            double sx = 0, sy = 0, sxy = 0, sxx = 0;
            for (int i = 0; i < n; i++) { sx += i; sy += xs[i]; sxy += i * xs[i]; sxx += (double)i * i; }
            double denom = n * sxx - sx * sx;
            return denom == 0 ? 0 : (n * sxy - sx * sy) / denom;
        }
    }
}
