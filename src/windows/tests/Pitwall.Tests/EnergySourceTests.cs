using System;
using Xunit;
using Pitwall.Addin;

namespace Pitwall.Tests
{
    public class EnergySourceTests
    {
        // A reader with a fresh heartbeat, so the feed is considered live (not OFFLINE).
        private static JournalReader LiveReader()
        {
            var r = new JournalReader();
            string now = DateTime.UtcNow.ToString("o");
            r.Apply("1," + now + ",hh,*,plugin_heartbeat," + now);
            return r;
        }

        [Fact]
        public void No_data_resolves_to_None()
        {
            var r = LiveReader();
            Assert.Equal(EnergyKind.None, EnergySource.Resolve(r, "96"));
            Assert.Equal("NONE", EnergySource.Label(EnergySource.Resolve(r, "96")));
        }

        [Fact]
        public void Lap_only_resolves_to_Estimated()
        {
            var r = LiveReader();
            r.Apply("2,t,hh,96,lap,10");
            Assert.Equal(EnergyKind.Estimated, EnergySource.Resolve(r, "96"));
            Assert.Equal("EST", EnergySource.Label(EnergySource.Resolve(r, "96")));
        }

        [Fact]
        public void Fresh_measured_energy_wins_over_the_estimate()
        {
            var r = LiveReader();
            r.Apply("2,t,hh,96,lap,10");
            r.Apply("3,t,hh,96,energy_remaining_mj,600");   // telemetry started flowing
            Assert.Equal(EnergyKind.Measured, EnergySource.Resolve(r, "96"));
            Assert.Equal("HH", EnergySource.Label(EnergySource.Resolve(r, "96")));
        }

        [Fact]
        public void Offline_feed_is_None_even_with_energy_rows()
        {
            var r = new JournalReader();                    // no heartbeat -> OFFLINE
            r.Apply("2,t,hh,96,energy_remaining_mj,600");
            Assert.Equal(EnergyKind.None, EnergySource.Resolve(r, "96"));
        }

        [Fact]
        public void Source_is_per_car()
        {
            var r = LiveReader();
            r.Apply("2,t,hh,96,energy_remaining_mj,600");   // 96 has telemetry
            r.Apply("3,t,hh,12,lap,8");                     // 12 only has laps
            Assert.Equal(EnergyKind.Measured, EnergySource.Resolve(r, "96"));
            Assert.Equal(EnergyKind.Estimated, EnergySource.Resolve(r, "12"));
        }
    }
}
