using System.IO;
using Xunit;
using HHTiming.JournalPlugin;

namespace Pitwall.Tests
{
    public class ChannelMapTests
    {
        private enum Flag { Green, Yellow, Red }

        private sealed class Msg
        {
            public int LapNumber { get; set; }
            public double Laptime { get; set; }
            public Flag TrackStatus { get; set; }
            public string Note { get; set; }
        }

        [Fact]
        public void ReadValue_formats_double_invariantly()
        {
            var m = new Msg { Laptime = 98.425 };
            Assert.Equal("98.425", ChannelMap.ReadValue(m, "Laptime"));
        }

        [Fact]
        public void ReadValue_emits_enum_name_for_flag()
        {
            var m = new Msg { TrackStatus = Flag.Yellow };
            Assert.Equal("Yellow", ChannelMap.ReadValue(m, "TrackStatus"));
        }

        [Fact]
        public void ReadValue_strips_commas_so_the_csv_stays_six_columns()
        {
            var m = new Msg { Note = "a,b\r\nc" };
            string v = ChannelMap.ReadValue(m, "Note");
            Assert.DoesNotContain(",", v);
            Assert.DoesNotContain("\n", v);
        }

        [Fact]
        public void ReadValue_returns_null_for_absent_property()
        {
            Assert.Null(ChannelMap.ReadValue(new Msg(), "DoesNotExist"));
        }

        [Fact]
        public void Load_parses_channels_energy_block_and_skips_disabled()
        {
            string path = Path.Combine(Path.GetTempPath(), "ch_" + System.Guid.NewGuid().ToString("N") + ".jsonc");
            File.WriteAllText(path, @"{
                // a comment the loader must tolerate
                ""discovery"": true,
                ""channels"": [
                    { ""type"": ""LapUIUpdateMessage"", ""property"": ""LapNumber"", ""channel"": ""lap"",  ""enabled"": true },
                    { ""type"": ""LapUIUpdateMessage"", ""property"": ""Laptime"",   ""channel"": ""last"", ""enabled"": false },
                    { ""type"": ""SessionStatusUIUpdateMessage"", ""property"": ""TrackStatus"", ""channel"": ""flag"", ""enabled"": true }
                ],
                ""energy"": {
                    ""enabled"": true,
                    ""diagnostic"": false,
                    ""pollSeconds"": 2.0,
                    ""channels"": { ""EnergyRemaining"": ""energy_remaining_mj"" }
                }
            }");
            try
            {
                ChannelMap map = ChannelMap.Load(path);

                Assert.True(map.Discovery);

                // Enabled rows are indexed by type; the disabled Laptime row is excluded.
                var lap = map.For("LapUIUpdateMessage");
                Assert.Single(lap);
                Assert.Equal("lap", lap[0].Channel);
                Assert.Single(map.For("SessionStatusUIUpdateMessage"));
                Assert.Empty(map.For("UnmappedMessage"));

                Assert.True(map.Energy.Enabled);
                Assert.False(map.Energy.Diagnostic);
                Assert.Equal(2.0, map.Energy.PollSeconds);
                Assert.Equal("energy_remaining_mj", map.Energy.Channels["EnergyRemaining"]);
            }
            finally { File.Delete(path); }
        }

        [Fact]
        public void Load_defaults_energy_when_block_absent()
        {
            string path = Path.Combine(Path.GetTempPath(), "ch_" + System.Guid.NewGuid().ToString("N") + ".jsonc");
            File.WriteAllText(path, @"{ ""channels"": [] }");
            try
            {
                ChannelMap map = ChannelMap.Load(path);
                Assert.NotNull(map.Energy);
                Assert.False(map.Energy.Enabled);     // safe default: off
            }
            finally { File.Delete(path); }
        }
    
        private enum Kind { CurrentStint, PreviousStint }
        private sealed class StintMsg { public Kind StintMessageType { get; set; } public double? EnergyAtStintStart { get; set; } }

        [Fact]
        public void When_filter_keeps_only_matching_messages()
        {
            var def = new ChannelDef { Type = "StintMsg", Property = "EnergyAtStintStart", Channel = "e", When = "StintMessageType=CurrentStint" };
            Assert.True(ChannelMap.Matches(new StintMsg { StintMessageType = Kind.CurrentStint }, def));
            Assert.False(ChannelMap.Matches(new StintMsg { StintMessageType = Kind.PreviousStint }, def));
            Assert.True(ChannelMap.Matches(new StintMsg(), new ChannelDef { Property = "x" }));            // no filter
            Assert.True(ChannelMap.Matches(new StintMsg(), new ChannelDef { Property = "x", When = "junk" })); // malformed -> keep
        }

        [Fact]
        public void ReadValue_handles_nullable_numbers()
        {
            Assert.Null(ChannelMap.ReadValue(new StintMsg(), "EnergyAtStintStart"));
            Assert.Equal("97.6", ChannelMap.ReadValue(new StintMsg { EnergyAtStintStart = 97.6 }, "EnergyAtStintStart"));
        }
    }
}
