using Xunit;
using Pitwall.Addin;

namespace Pitwall.Tests
{
    public class PitModelTests
    {
        [Fact]
        public void Laps_on_energy_is_remaining_over_burn()
        {
            Assert.True(PitModel.TryLapsOnEnergy(300, 25, 0, out double laps));
            Assert.Equal(12, laps, 6);
        }

        [Fact]
        public void Reserve_reduces_usable_energy()
        {
            Assert.True(PitModel.TryLapsOnEnergy(300, 25, 50, out double laps));   // (300-50)/25
            Assert.Equal(10, laps, 6);
        }

        [Fact]
        public void Runway_never_goes_negative()
        {
            Assert.True(PitModel.TryLapsOnEnergy(20, 25, 50, out double laps));    // below the reserve
            Assert.Equal(0, laps, 6);
        }

        [Theory]
        [InlineData(300, 0)]      // no burn rate
        [InlineData(300, -5)]     // negative burn
        public void Rejects_unusable_burn(double remain, double burn)
        {
            Assert.False(PitModel.TryLapsOnEnergy(remain, burn, 0, out _));
        }

        [Fact]
        public void Rejects_non_finite_energy()
        {
            Assert.False(PitModel.TryLapsOnEnergy(double.NaN, 25, 0, out _));
            Assert.False(PitModel.TryLapsOnEnergy(double.PositiveInfinity, 25, 0, out _));
        }

        [Fact]
        public void PitBy_lap_floors_the_partial_lap()
        {
            // On lap 44 with 92.5 MJ at 25 MJ/lap -> 3.7 laps of runway -> runs dry mid-lap 48,
            // so the last full lap is 47.
            Assert.True(PitModel.TryPitByLap(44, 92.5, 25, 0, out double pitBy));
            Assert.Equal(47, pitBy, 6);
        }

        [Fact]
        public void PitBy_is_now_when_energy_is_spent()
        {
            Assert.True(PitModel.TryPitByLap(44, 0, 25, 0, out double pitBy));
            Assert.Equal(44, pitBy, 6);
        }
    }
}
