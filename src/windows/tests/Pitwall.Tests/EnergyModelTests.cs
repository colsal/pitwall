using Xunit;
using Pitwall.Addin;

namespace Pitwall.Tests
{
    public class EnergyModelTests
    {
        [Fact]
        public void Estimate_is_linear_in_laps()
        {
            // 10 laps in, 25 MJ/lap, 900 MJ stint -> used 250, 650 left.
            Assert.True(EnergyModel.TryEstimate(10, 25, 900, out EnergyModel.Estimate e));
            Assert.Equal(250, e.UsedMj, 6);
            Assert.Equal(650, e.RemainingMj, 6);
            Assert.Equal(650.0 / 900.0, e.RemainingPct, 6);
            Assert.Equal(650.0 / 25.0, e.LapsRemaining, 6);   // 26 laps of energy left
        }

        [Fact]
        public void Fresh_stint_is_full()
        {
            // Lap 0 of the stint: nothing used, full allocation, 100%.
            Assert.True(EnergyModel.TryEstimate(0, 25, 900, out EnergyModel.Estimate e));
            Assert.Equal(0, e.UsedMj, 6);
            Assert.Equal(900, e.RemainingMj, 6);
            Assert.Equal(1.0, e.RemainingPct, 6);
        }

        [Fact]
        public void Overrun_clamps_to_empty_not_negative()
        {
            // 50 laps * 25 = 1250 MJ demanded against a 900 MJ stint: clamps to empty,
            // never negative energy (the actionable signal is "out / must pit").
            Assert.True(EnergyModel.TryEstimate(50, 25, 900, out EnergyModel.Estimate e));
            Assert.Equal(900, e.UsedMj, 6);
            Assert.Equal(0, e.RemainingMj, 6);
            Assert.Equal(0.0, e.RemainingPct, 6);
            Assert.Equal(0.0, e.LapsRemaining, 6);
        }

        [Theory]
        [InlineData(10, 0, 900)]     // no per-lap rate
        [InlineData(10, 25, 0)]      // no stint allocation
        [InlineData(10, -5, 900)]    // negative rate
        [InlineData(-1, 25, 900)]    // negative laps
        [InlineData(double.NaN, 25, 900)]
        public void Rejects_unusable_inputs(double laps, double perLap, double stint)
        {
            Assert.False(EnergyModel.TryEstimate(laps, perLap, stint, out _));
        }
    }
}
