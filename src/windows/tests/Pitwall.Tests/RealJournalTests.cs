using System;
using System.IO;
using System.Linq;
using Xunit;
using Xunit.Abstractions;
using Pitwall.Addin;

namespace Pitwall.Tests
{
    /// <summary>
    /// Opt-in: replays a recorded journal through the reader and prints what the strategy tools
    /// make of it, so the maths can be eyeballed on a real race. Set PITWALL_JOURNAL to a
    /// journal.csv (and optionally PITWALL_CAR, default 96); without it the test does nothing.
    ///   $env:PITWALL_JOURNAL="...\journal.csv"; dotnet test --filter RealJournal --logger "console;verbosity=detailed"
    /// </summary>
    public class RealJournalTests
    {
        private readonly ITestOutputHelper _out;
        public RealJournalTests(ITestOutputHelper output) { _out = output; }

        [Fact]
        public void Strategy_tools_on_a_recorded_journal()
        {
            string path = Environment.GetEnvironmentVariable("PITWALL_JOURNAL");
            if (string.IsNullOrEmpty(path) || !File.Exists(path)) return;
            string us = Environment.GetEnvironmentVariable("PITWALL_CAR") ?? "96";

            var r = new JournalReader();
            foreach (string line in File.ReadLines(path)) r.Apply(line);
            string cls = r.ClassOf(us);
            _out.WriteLine($"car {us} class {cls} lap {RaceView.Lap(r, us)} pace {RaceView.Pace(r, us):0.000}");

            foreach (string car in RaceView.ClassCars(r, cls).OrderBy(c => c))
            {
                var stops = RaceView.Stops(r, car);
                var st = RaceView.StintOf(r, car);
                _out.WriteLine($"#{car,-4} lap {RaceView.Lap(r, car),3} pace {RaceView.Pace(r, car),8:0.000} " +
                    $"stint {st.StartLap,3}+{st.Laps,-3} green {st.GreenLaps,2} trend {st.Trend,7:0.000} tires {st.TireAge,3}{(st.TireAgeKnown ? "" : "?")} " +
                    $"stops: " + string.Join("  ", stops.Select(s =>
                        $"L{s.InLap}{(s.Yellow ? "Y" : "")} loss {s.LossS:0.0} stat {s.StopS:0.0} lane {s.LaneS:0.0} {(s.FuelOnly == true ? "fuel" : s.FuelOnly == false ? "tires" : "?")}")));
            }
            foreach (string flag in new[] { "green", "yellow" })
                _out.WriteLine($"{cls} median {flag}: drive {RaceView.PitLoss(r, cls, flag == "yellow", "drive")} " +
                               $"loss {RaceView.PitLoss(r, cls, flag == "yellow", "loss")} " +
                               $"stationary {RaceView.PitLoss(r, cls, flag == "yellow", "stationary")}");
            _out.WriteLine($"tire change {RaceView.Tires(r, cls, "change_s")} class trend {RaceView.Tires(r, cls, "trend")}");
            foreach (double loss in new[] { 30.0, 60, 90 })
                _out.WriteLine($"box now, loss {loss}: P{RaceView.PitExit(r, us, loss, "now", 2)} -> P{RaceView.PitExit(r, us, loss, "position", 2)} " +
                    $"behind #{RaceView.PitExit(r, us, loss, "ahead", 2)} by {RaceView.PitExit(r, us, loss, "ahead_gap", 2)}, " +
                    $"#{RaceView.PitExit(r, us, loss, "behind", 2)} {RaceView.PitExit(r, us, loss, "behind_gap", 2)} back; " +
                    $"traffic {RaceView.PitExit(r, us, loss, "traffic_cars", 2)}");
            for (int i = 1; i <= 4; i++)
                if (RaceView.Driver(r, us, i, "name") is string n)
                    _out.WriteLine($"driver {n} {RaceView.Driver(r, us, i, "category")} {RaceView.Driver(r, us, i, "time")} min_left {RaceView.Driver(r, us, i, "min_left")} {RaceView.Driver(r, us, i, "in_car")}");
        }
    }
}
