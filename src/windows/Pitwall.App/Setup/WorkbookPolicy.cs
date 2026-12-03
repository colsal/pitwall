namespace Pitwall.App.Setup
{
    public enum WorkbookAction
    {
        /// <summary>No workbook yet: copy the shipped one in.</summary>
        Create,
        /// <summary>The strategist's copy is from the current version: leave it alone.</summary>
        Keep,
        /// <summary>A new version shipped: move the strategist's copy to Archive, install the new one.</summary>
        ArchiveAndReplace,
    }

    /// <summary>
    /// When to replace the strategist's workbook. He types into his copy, so it is only ever
    /// replaced when a NEW version ships, and then his copy is archived first, never lost.
    ///
    /// "Which version is installed" is remembered by keeping a pristine copy of what we last
    /// installed (Template\Pitwall.xlsx). Comparing against that, not against his edited
    /// copy, is what stops every launch from mistaking his typing for an old version.
    /// </summary>
    public static class WorkbookPolicy
    {
        /// <param name="shippedHash">Hash of the workbook in this build's payload.</param>
        /// <param name="templateHash">Hash of the pristine copy we last installed; null if none.</param>
        /// <param name="userHash">Hash of the strategist's workbook; null if it doesn't exist.</param>
        public static WorkbookAction Decide(string shippedHash, string templateHash, string userHash)
        {
            if (userHash == null) return WorkbookAction.Create;
            if (userHash == shippedHash) return WorkbookAction.Keep;

            // Without a remembered version (installed by an older setup), a differing copy is
            // treated as old: archive-and-replace loses nothing.
            bool newVersionShipped = templateHash == null || templateHash != shippedHash;
            return newVersionShipped ? WorkbookAction.ArchiveAndReplace : WorkbookAction.Keep;
        }
    }
}
