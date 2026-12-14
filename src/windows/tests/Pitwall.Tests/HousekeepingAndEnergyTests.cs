using System.IO;
using Xunit;
using HHTiming.JournalPlugin;

namespace Pitwall.Tests
{
    public class HousekeepingTests
    {
        private static string WriteTemp(string contents)
        {
            string path = Path.Combine(Path.GetTempPath(), "jrnl_" + System.Guid.NewGuid().ToString("N") + ".csv");
            File.WriteAllText(path, contents);
            return path;
        }

        [Fact]
        public void HasRealData_false_for_header_and_heartbeats_only()
        {
            string p = WriteTemp("seq,ts_utc,source,car,channel,value\r\n"
                               + "1,2026-06-29T18:30:00Z,hh,*,plugin_heartbeat,2026-06-29T18:30:00Z\r\n"
                               + "2,2026-06-29T18:30:05Z,hh,*,plugin_heartbeat,2026-06-29T18:30:05Z\r\n");
            try { Assert.False(JournalHousekeeping.HasRealData(p)); }
            finally { File.Delete(p); }
        }

        [Fact]
        public void HasRealData_false_for_session_wide_reset_placeholders()
        {
            // What HH writes on each reset while a replay loads (seen 2026-12-13).
            string p = WriteTemp("seq,ts_utc,source,car,channel,value\r\n"
                               + "1,2026-12-14T01:05:24Z,hh,*,time_remaining,-1\r\n"
                               + "2,2026-12-14T01:05:24Z,hh,*,session_time,-1\r\n"
                               + "3,2026-12-14T01:05:24Z,hh,*,flag,Green\r\n"
                               + "4,2026-12-14T01:05:29Z,hh,*,plugin_heartbeat,x\r\n");
            try { Assert.False(JournalHousekeeping.HasRealData(p)); }
            finally { File.Delete(p); }
        }

        [Fact]
        public void HasRealData_true_when_a_real_channel_row_exists()
        {
            string p = WriteTemp("seq,ts_utc,source,car,channel,value\r\n"
                               + "1,2026-06-29T18:30:00Z,hh,*,plugin_heartbeat,x\r\n"
                               + "2,2026-06-29T18:30:01Z,hh,96,lap,11\r\n");
            try { Assert.True(JournalHousekeeping.HasRealData(p)); }
            finally { File.Delete(p); }
        }
    }

    public class EnergyNumberishTests
    {
        private sealed class Wrapper { public double Value { get; set; } }   // mimics HH's TimeDataType shape

        [Fact]
        public void Numberish_formats_primitive_double()
        {
            Assert.Equal("12.5", EnergyReader.Numberish(12.5));
        }

        [Fact]
        public void Numberish_rejects_hh_unset_sentinels()
        {
            Assert.Null(EnergyReader.Numberish(double.MaxValue));     // ~1.79e308, HH "unset"
            Assert.Null(EnergyReader.Numberish(double.NaN));
            Assert.Null(EnergyReader.Numberish(double.PositiveInfinity));
        }

        [Fact]
        public void Numberish_unwraps_a_value_bearing_struct()
        {
            Assert.Equal("4.2", EnergyReader.Numberish(new Wrapper { Value = 4.2 }));
        }

        [Fact]
        public void Numberish_returns_null_when_nothing_numeric()
        {
            Assert.Null(EnergyReader.Numberish(new object()));
        }
    }
}
