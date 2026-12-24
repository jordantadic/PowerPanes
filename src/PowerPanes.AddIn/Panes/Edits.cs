using System;

namespace PowerPanes.AddIn.Panes
{
    /// <summary>
    /// Making a change through the object model that Ctrl+Z can undo as ONE thing.
    ///
    /// ## The bug this exists for (owner, 2026-12-01)
    ///
    /// "If I add 2 animations, delete one, and then click Ctrl+Z, I would expect the deleted
    /// animation to return, but instead the remaining animation vanishes. Actually Ctrl+Z
    /// just deleted 10 animations and I can't Ctrl+Z to get them back."
    ///
    /// Both halves of that are the same thing. **PowerPoint keeps ONE undo entry open and
    /// folds whatever happens next into it until something marks a new one.** A user action
    /// marks one; an add-in writing through the object model does not. So a pane's changes
    /// get merged into whichever entry was open at the time -- usually the owner's own last
    /// action -- and one Ctrl+Z then undoes a mixture of his work and ours, in one step,
    /// with no way to separate them.
    ///
    /// `Application.StartNewUndoEntry` is the method that marks the boundary. **Confirmed
    /// present on this build 2026-12-01** by inspecting the running instance -- read-only,
    /// no calls made into the owner's session.
    ///
    /// ## How to use it
    ///
    /// Call it ONCE, immediately before the first write of an operation, and not between
    /// the writes that belong together. Deleting five animations is one thing the owner did
    /// and should be one thing he can undo; calling this per effect would make him press
    /// Ctrl+Z five times.
    ///
    /// **It is deliberately silent on failure.** A missing or refused undo boundary must
    /// never stop the edit itself: the worst case is the old behavior, which is a muddled
    /// undo stack, and failing the write instead would turn a cosmetic problem into a lost
    /// edit.
    ///
    /// ## What it does NOT promise
    ///
    /// It groups our changes. It cannot make PowerPoint record an object-model change that
    /// PowerPoint declines to record, and whether every operation here is undoable has not
    /// been measured end to end -- that needs a visible PowerPoint and a human pressing
    /// Ctrl+Z, which could not be done while the owner's own session was open.
    /// </summary>
    internal static class Edits
    {
        internal static void NewUndoEntry(dynamic application, string what)
        {
            if (application == null) return;
            try { application.StartNewUndoEntry(); }
            catch (Exception ex)
            {
                Log.Write("could not start an undo entry for " + what + ": " + ex.Message);
            }
        }
    }
}
