using System;

namespace Pitwall.Addin
{
    /// <summary>
    /// Pure pit-window math from a car's MEASURED energy remaining (the raw
    /// energy_remaining_mj channel - live telemetry for your own car, or the simulator's
    /// synthetic rows in a dry run). Distinct from EnergyModel, which ESTIMATES a rival's
    /// stint energy from lap counts: this one consumes a real remaining-MJ reading plus a
    /// burn rate to answer "how many laps of running are left, and by which lap must we pit?".
    ///
    /// Deterministic and clamped: no negative runway, no divide-by-zero, and it reports when
    /// the inputs can't yield a number (returns false) rather than inventing one.
    /// </summary>
    public static class PitModel
    {
        /// <summary>Laps of running left before energy reaches the reserve floor.</summary>
        /// <param name="energyRemainingMj">Measured MJ remaining (finite).</param>
        /// <param name="burnPerLapMj">MJ burned per lap (&gt; 0).</param>
        /// <param name="reserveMj">MJ to keep in hand; negative is treated as 0.</param>
        /// <returns>false when the inputs can't produce a meaningful number.</returns>
        public static bool TryLapsOnEnergy(double energyRemainingMj, double burnPerLapMj, double reserveMj, out double laps)
        {
            laps = 0;
            if (!(burnPerLapMj > 0)) return false;
            if (double.IsNaN(energyRemainingMj) || double.IsInfinity(energyRemainingMj)) return false;
            if (double.IsNaN(reserveMj) || double.IsInfinity(reserveMj)) return false;

            double usable = energyRemainingMj - Math.Max(0, reserveMj);
            laps = Math.Max(0, usable / burnPerLapMj);   // never negative: 0 laps left = "pit now"
            return true;
        }

        /// <summary>
        /// The last lap the car can complete before energy runs dry: laps completed now plus
        /// the WHOLE laps of runway remaining. A partial runway floors down - 3.7 laps left
        /// means 3 more full laps, so the car must pit at the end of that lap.
        /// </summary>
        /// <param name="currentLap">Laps completed so far (finite).</param>
        public static bool TryPitByLap(double currentLap, double energyRemainingMj, double burnPerLapMj, double reserveMj, out double pitByLap)
        {
            pitByLap = 0;
            if (double.IsNaN(currentLap) || double.IsInfinity(currentLap)) return false;
            if (!TryLapsOnEnergy(energyRemainingMj, burnPerLapMj, reserveMj, out double laps)) return false;
            pitByLap = Math.Floor(currentLap + laps);
            return true;
        }
    }
}
