namespace Pitwall.App.Setup
{
    public enum StepStatus
    {
        /// <summary>Already correct; nothing done.</summary>
        Ok,
        /// <summary>Was wrong or out of date and has been fixed (or would be, in check mode).</summary>
        Changed,
        /// <summary>Not applicable on this PC (e.g. HH Timing not installed).</summary>
        Skipped,
        /// <summary>Couldn't finish, but Pitwall still works (e.g. update waits for Excel to close).</summary>
        Warning,
        /// <summary>Pitwall can't work until this is fixed.</summary>
        Failed,
    }

    /// <summary>The outcome of one setup step, in words a strategist can act on.</summary>
    public sealed record StepResult(string Step, StepStatus Status, string Message)
    {
        public static StepResult Ok(string step, string msg) => new(step, StepStatus.Ok, msg);
        public static StepResult Changed(string step, string msg) => new(step, StepStatus.Changed, msg);
        public static StepResult Skipped(string step, string msg) => new(step, StepStatus.Skipped, msg);
        public static StepResult Warning(string step, string msg) => new(step, StepStatus.Warning, msg);
        public static StepResult Failed(string step, string msg) => new(step, StepStatus.Failed, msg);

        public bool NeedsAttention => Status is StepStatus.Warning or StepStatus.Failed;

        public override string ToString() => $"{Status,-8} {Step}: {Message}";
    }
}
