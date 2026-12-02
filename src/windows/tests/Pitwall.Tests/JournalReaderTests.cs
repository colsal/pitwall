using System;
using Xunit;
using Pitwall.Addin;

namespace Pitwall.Tests
{
    public class JournalReaderTests
    {
        [Fact]
        public void Apply_ignores_header_and_malformed_rows()
        {
            var r = new JournalReader();
            r.Apply("seq,ts_utc,source,car,channel,value");   // header
            r.Apply("garbage,with,too,few");                  // < 6 fields

            Assert.False(r.TryGetByKey(r.Key("96", "lap"), out _));
        }

        [Fact]
        public void Apply_stores_latest_value_per_car_channel()
        {
            var r = new JournalReader();
            r.Apply("1,2026-06-29T18:30:01Z,hh,96,lap,11");
            r.Apply("2,2026-06-29T18:31:01Z,hh,96,lap,12");   // newer wins

            Assert.True(r.TryGetByKey(r.Key("96", "lap"), out JournalReader.Cell cell));
            Assert.Equal("12", cell.Value);
        }

        [Fact]
        public void Apply_heartbeat_advances_LastHeartbeat_but_is_not_a_value()
        {
            var r = new JournalReader();
            Assert.Equal(DateTime.MinValue, r.LastHeartbeatUtc);

            r.Apply("3,2026-06-29T18:30:05Z,hh,*,plugin_heartbeat,2026-06-29T18:30:05Z");

            Assert.NotEqual(DateTime.MinValue, r.LastHeartbeatUtc);
            Assert.False(r.TryGetByKey(r.Key("*", "plugin_heartbeat"), out _));   // heartbeat isn't a cell value
        }

        [Fact]
        public void Apply_keeps_a_stray_comma_with_the_value()
        {
            // split-into-6 means a comma inside the value column stays attached to it.
            var r = new JournalReader();
            r.Apply("4,2026-06-29T18:30:01Z,hh,96,note,a,b,c");

            Assert.True(r.TryGetByKey(r.Key("96", "note"), out JournalReader.Cell cell));
            Assert.Equal("a,b,c", cell.Value);
        }

        [Fact]
        public void History_accumulates_numeric_samples_in_order()
        {
            var r = new JournalReader();
            r.Apply("1,t,hh,96,last_lap_s,95.5");
            r.Apply("2,t,hh,96,last_lap_s,94.0");
            r.Apply("3,t,hh,96,last_lap_s,93.5");

            Assert.Equal(new[] { 95.5, 94.0, 93.5 }, r.History("96", "last_lap_s", 0));   // 0 = all, oldest->newest
            Assert.Equal(new[] { 94.0, 93.5 }, r.History("96", "last_lap_s", 2));         // last 2
        }

        [Fact]
        public void History_skips_non_numeric_values()
        {
            var r = new JournalReader();
            r.Apply("1,t,hh,*,flag,Green");
            Assert.Empty(r.History("*", "flag", 0));
        }

        [Fact]
        public void History_is_bounded_by_capacity()
        {
            var r = new JournalReader();
            for (int i = 0; i < JournalReader.HistoryCap + 50; i++)
                r.Apply(i + ",t,hh,96,last_lap_s," + i);

            double[] all = r.History("96", "last_lap_s", 0);
            Assert.Equal(JournalReader.HistoryCap, all.Length);
            Assert.Equal(JournalReader.HistoryCap + 49, all[all.Length - 1], 6);   // newest kept
            Assert.Equal(50, all[0], 6);                                            // oldest 50 evicted
        }

        [Fact]
        public void TryGetDouble_parses_latest_numeric_value()
        {
            var r = new JournalReader();
            r.Apply("1,t,hh,96,lap,11");

            Assert.True(r.TryGetDouble("96", "lap", out double v));
            Assert.Equal(11, v, 6);
            Assert.False(r.TryGetDouble("96", "missing", out _));
        }
    }
}
