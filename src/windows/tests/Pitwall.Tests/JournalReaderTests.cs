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
    }
}
