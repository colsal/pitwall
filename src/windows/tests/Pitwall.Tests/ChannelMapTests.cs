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

        private sealed class DriverMsg
        {
            public string DriverName { get; set; }
            public double DrivingTime { get; set; }
            public double? TimeUntilMinDrivingTimeReached { get; set; }
        }

        [Fact]
        public void Channel_names_can_carry_a_property_of_the_message()
        {
            var m = new DriverMsg { DriverName = " Neil Verhagen ", DrivingTime = 1234.5 };
            var def = new ChannelDef { Channel = "drive_s:{DriverName}" };
            Assert.Equal("drive_s:Neil Verhagen", ChannelMap.ResolveChannel(m, def));
            Assert.Equal("lap", ChannelMap.ResolveChannel(m, new ChannelDef { Channel = "lap" }));
        }

        [Fact]
        public void A_channel_name_whose_property_is_empty_is_skipped()
        {
            var m = new DriverMsg { DriverName = "" };
            Assert.Null(ChannelMap.ResolveChannel(m, new ChannelDef { Channel = "drive_s:{DriverName}" }));
            Assert.Null(ChannelMap.ResolveChannel(m, new ChannelDef { Channel = "drive_s:{Nope}" }));
            Assert.Null(ChannelMap.ResolveChannel(m, new ChannelDef { Channel = "drive_s:{DriverName" }));
        }

        [Fact]
        public void A_pipe_in_a_name_cannot_split_the_add_ins_key()
        {
            var m = new DriverMsg { DriverName = "A|B" };
            Assert.Equal("drive_s:A/B", ChannelMap.ResolveChannel(m, new ChannelDef { Channel = "drive_s:{DriverName}" }));
        }

        [Fact]
        public void HHs_not_set_numbers_never_reach_the_journal()
        {
            var m = new Msg { Laptime = double.MaxValue };
            Assert.Null(ChannelMap.ReadValue(m, "Laptime"));
            m.Laptime = double.MinValue;
            Assert.Null(ChannelMap.ReadValue(m, "Laptime"));
            var d = new DriverMsg { TimeUntilMinDrivingTimeReached = 1.7976931348623157E+308 };
            Assert.Null(ChannelMap.ReadValue(d, "TimeUntilMinDrivingTimeReached"));
            d.TimeUntilMinDrivingTimeReached = -12.5;
            Assert.Equal("-12.5", ChannelMap.ReadValue(d, "TimeUntilMinDrivingTimeReached"));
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
