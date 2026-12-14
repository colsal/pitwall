using System.Collections.Generic;
using System.Linq;

namespace Pitwall.App.Setup
{
    /// <summary>
    /// Updates that wait for HH Timing or Excel to close. Pitwall leaves a small background
    /// copy of itself running that applies them the moment that program closes, so nobody has
    /// to remember to close HH and open Pitwall again.
    /// </summary>
    public static class PendingUpdates
    {
        public static bool Any(IEnumerable<StepResult> results) => results.Any(r => r.Waits != WaitsFor.Nothing);

        /// <summary>True once a program something waits for has closed: time to run setup again.</summary>
        public static bool ReadyToApply(IEnumerable<StepResult> results, IProcessProbe processes)
            => results.Any(r => r.Waits switch
            {
                WaitsFor.HHTiming => !processes.HHTimingRunning,
                WaitsFor.Excel => !processes.ExcelRunning,
                _ => false,
            });
    }
}
