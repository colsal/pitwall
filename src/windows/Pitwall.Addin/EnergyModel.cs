using System;

namespace Pitwall.Addin
{
    /// <summary>
    /// A transparent estimate of a car's stint energy from observed lap progress.
    ///
    /// This is an ESTIMATE, never measured telemetry. Competitor energy is *always*
    /// modelled - HH Timing itself only estimates rivals' energy remaining, because the
    /// real per-car telemetry only exists for your own entry. So we do the same thing,
    /// honestly and in the open: the strategist supplies the two numbers they already
    /// know for the event from the BoP sheet (energy allowed per stint, energy burned
    /// per lap); the live feed supplies the one thing it actually observes - how many
    /// laps each car has run since its last pit (HH broadcasts the stint's starting lap).
    ///
    /// Linear, deterministic, and clamped: no negative energy, no divide-by-zero, no
    /// surprise value in a cell on race day. When the inputs can't yield a number it
    /// says so (TryEstimate -> false) rather than inventing one.
    /// </summary>
    public static class EnergyModel
    {
        public struct Estimate
        {
            public double UsedMj;         // energy spent so far this stint
            public double RemainingMj;    // energy left in the stint allocation (>= 0)
            public double RemainingPct;   // RemainingMj / stintEnergy, in [0, 1]
            public double LapsRemaining;  // laps of energy left at this burn rate (>= 0)
        }

        /// <param name="lapsThisStint">Laps completed since the stint began (&gt;= 0).</param>
        /// <param name="energyPerLap">MJ burned per lap (&gt; 0).</param>
        /// <param name="stintEnergy">MJ allowed in a full stint (&gt; 0).</param>
        /// <returns>false when the inputs can't produce a meaningful estimate.</returns>
        public static bool TryEstimate(double lapsThisStint, double energyPerLap, double stintEnergy, out Estimate e)
        {
            e = default;
            if (!(energyPerLap > 0) || !(stintEnergy > 0)) return false;
            if (double.IsNaN(lapsThisStint) || double.IsInfinity(lapsThisStint) || lapsThisStint < 0) return false;

            double used = Math.Min(lapsThisStint * energyPerLap, stintEnergy);   // can't burn more than the allocation
            double remaining = stintEnergy - used;                              // therefore never negative

            e.UsedMj = used;
            e.RemainingMj = remaining;
            e.RemainingPct = remaining / stintEnergy;
            e.LapsRemaining = remaining / energyPerLap;
            return true;
        }
    }
}
