using Xunit;
using Pitwall.Addin;

namespace Pitwall.Tests
{
    public class SeriesTests
    {
        private static double Ok(string stat, double[] xs)
        {
            Assert.Equal(Series.Result.Ok, Series.Reduce(stat, xs, out double v));
            return v;
        }

        [Fact]
        public void Basic_reducers()
        {
            var xs = new[] { 2.0, 4.0, 6.0, 8.0 };
            Assert.Equal(4, Ok("count", xs), 6);
            Assert.Equal(20, Ok("sum", xs), 6);
            Assert.Equal(5, Ok("mean", xs), 6);
            Assert.Equal(2, Ok("min", xs), 6);
            Assert.Equal(8, Ok("max", xs), 6);
            Assert.Equal(6, Ok("range", xs), 6);
            Assert.Equal(8, Ok("last", xs), 6);
            Assert.Equal(2, Ok("first", xs), 6);
            Assert.Equal(6, Ok("delta", xs), 6);   // 8 - 2, net change across the window
        }

        [Fact]
        public void Median_handles_even_and_odd_lengths()
        {
            Assert.Equal(5, Ok("median", new[] { 1.0, 9.0, 5.0 }), 6);         // odd -> middle
            Assert.Equal(5, Ok("median", new[] { 1.0, 9.0, 4.0, 6.0 }), 6);    // even -> mean of middle two
        }

        [Fact]
        public void Slope_is_the_per_sample_trend()
        {
            Assert.Equal(3, Ok("slope", new[] { 1.0, 4.0, 7.0, 10.0 }), 6);    // clean +3/sample ramp
            Assert.Equal(0, Ok("slope", new[] { 5.0, 5.0, 5.0 }), 6);          // flat -> zero trend
        }

        [Fact]
        public void Std_and_var_are_population_statistics()
        {
            var xs = new[] { 2.0, 4.0, 6.0 };   // mean 4, deviations -2/0/+2 -> var 8/3
            Assert.Equal(8.0 / 3.0, Ok("var", xs), 6);
            Assert.Equal(System.Math.Sqrt(8.0 / 3.0), Ok("std", xs), 6);
        }

        [Fact]
        public void Aliases_map_to_canonical_stats()
        {
            var xs = new[] { 2.0, 4.0 };
            Assert.Equal(3, Ok("avg", xs), 6);
            Assert.Equal(Ok("std", xs), Ok("stdev", xs), 6);
            Assert.Equal(Ok("var", xs), Ok("variance", xs), 6);
        }

        [Fact]
        public void Count_is_valid_on_empty_but_value_stats_are_not()
        {
            Assert.Equal(Series.Result.Ok, Series.Reduce("count", new double[0], out double c));
            Assert.Equal(0, c, 6);
            Assert.Equal(Series.Result.InsufficientData, Series.Reduce("mean", new double[0], out _));
            Assert.Equal(Series.Result.InsufficientData, Series.Reduce("last", new double[0], out _));
        }

        [Fact]
        public void Slope_and_delta_need_two_points()
        {
            Assert.Equal(Series.Result.InsufficientData, Series.Reduce("slope", new[] { 5.0 }, out _));
            Assert.Equal(Series.Result.InsufficientData, Series.Reduce("delta", new[] { 5.0 }, out _));
        }

        [Fact]
        public void Unknown_stat_is_flagged_not_blanked()
        {
            Assert.Equal(Series.Result.UnknownStat, Series.Reduce("bogus", new[] { 1.0, 2.0 }, out _));
        }

        [Fact]
        public void Single_sample_range_and_std_are_zero()
        {
            Assert.Equal(0, Ok("range", new[] { 7.0 }), 6);
            Assert.Equal(0, Ok("std", new[] { 7.0 }), 6);
        }
    }
}
