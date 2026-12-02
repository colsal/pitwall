namespace Pitwall.Addin
{
    /// <summary>Which energy picture is live for a car right now.</summary>
    public enum EnergyKind
    {
        None,       // feed offline, or the car has no usable energy data at all
        Measured,   // real HH telemetry is flowing (fresh energy_remaining_mj rows)
        Estimated   // no telemetry - fall back to the modelled stint estimate
    }

    /// <summary>
    /// The single source-of-truth decision for a car's energy provenance, shared by PW.Energy
    /// (the value) and PW.EnergySource (the flag) so they can never disagree. Pure - depends only
    /// on the reader - so the HH/EST/NONE choice is unit-tested directly.
    ///
    /// Rule: prefer MEASURED telemetry when a fresh energy_remaining_mj reading exists (present AND
    /// updated within the stale window, so a dropped telemetry feed reverts to the estimate instead
    /// of freezing a stale number); else ESTIMATED when the car at least has lap data to model from;
    /// else NONE. When real telemetry starts flowing mid-session the choice flips to Measured on the
    /// next tick - the seamless replacement the strategist wants, with the flag tracking it exactly.
    /// </summary>
    public static class EnergySource
    {
        public const string Hh = "HH";      // real HH telemetry
        public const string Est = "EST";    // rough estimate (model)
        public const string None = "NONE";  // nothing usable / feed down

        public static EnergyKind Resolve(JournalReader reader, string car)
        {
            if (reader == null || reader.IsOffline) return EnergyKind.None;
            if (reader.TryGetFreshDouble(car, "energy_remaining_mj", JournalReader.StaleAfterSeconds, out _))
                return EnergyKind.Measured;
            if (reader.TryGetDouble(car, "lap", out _))
                return EnergyKind.Estimated;
            return EnergyKind.None;
        }

        public static string Label(EnergyKind kind)
        {
            switch (kind)
            {
                case EnergyKind.Measured:  return Hh;
                case EnergyKind.Estimated: return Est;
                default:                   return None;
            }
        }
    }
}
