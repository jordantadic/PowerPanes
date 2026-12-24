# What PowerPoint actually does

Measured against **PowerPoint 16.0.17932 (Microsoft 365, 64-bit)** on **2026-11-24**, by
driving the object model and then reading the saved XML. Everything here was observed, not
taken from documentation. Where a result contradicts what seems reasonable, that is the point.

Re-check these with `tools/verify_segments.py` after any change to the video commands.

## A ZOOM TILE'S BORDER IS AN ORDINARY Shape.Line

Measured 2026-12-01, and worth knowing because almost nothing else about a Zoom is
ordinary. The object model reports a tile as `Type = -2` and has no Zoom API at all, but
`Shape.Line` on one maps straight to the tile's own Zoom Border.

Proved by setting `Line.Visible = msoTrue`, `Line.ForeColor.RGB = 255` and `Line.Weight = 6`
on one tile and reading the saved file: `<a:ln w="76200"><a:solidFill><a:srgbClr
val="FF0000"/>` appears inside the zoom's `p166:spPr` (and in the `mc:Fallback` picture).
`Line.Visible = msoFalse` is therefore how to clear Zoom borders in bulk.

Note `Line.Weight` reads back as the mixed sentinel (-2147483648) on a tile with no
border, so test for that before using it as a number.

## ppPlaceholderMediaClip IS 10, AND A SLIDE CANNOT BE GIVEN ONE

Two separate traps, measured 2026-12-01.

**The enum.** `ppPlaceholderMediaClip` is **10**. 16 is `ppPlaceholderDate`. Asking for 16
succeeds and hands back a shape named "Date Placeholder 1", so code that keeps "the media
placeholder" by that number keeps the date and deletes the media one. Read back what the
call produced rather than trusting the number.

**The scope.** `Shapes.AddPlaceholder` on a SLIDE only restores a placeholder its layout
already defines; asked for one the layout does not have, it answers "Slide already contains
maximum placeholders of this type". To get a media placeholder where the template has none:

    layouts = slide.Design.SlideMaster.CustomLayouts
    made    = layouts.Add(layouts.Count + 1)
    (delete the inherited title/date/footer/number placeholders)
    made.Shapes.AddPlaceholder(10, 0, 0, slideWidth, slideHeight)

A slide built on that layout carries `type=14 phType=10 L=0 T=0 W=960 H=540`, and a video
dragged onto it snaps to the whole slide.

**`CustomLayout.Parent` is NOT the master.** `layout.Parent.CustomLayouts` answers
`Master.CustomLayouts : Invalid request`. Go through `Slide.Design.SlideMaster`, which is
also correct for a deck with more than one design.

## A NEW TEXT BOX AUTO-SIZES BEFORE YOU PUT ANYTHING IN IT

`Shapes.AddTextbox(orientation, left, top, width, height)` does not keep the height you
asked for. The box auto-sizes to its text, has none, and collapses to a single empty line
immediately -- measured at 29 pt against a requested 432.

Setting `TextFrame2.AutoSize = msoAutoSizeNone` before the text goes in does NOT fix it: it
freezes the box at the collapsed height instead. The order that works is text, then
auto-size off, then set Left/Top/Width/Height explicitly.

It is worth knowing because the failure looks like success. The slide is built, the text is
on it, and the only sign is text spilling past the edges of a shape whose size nobody set
wrongly.

## Selection.ShapeRange IS in the order the shapes were selected

Measured 2026-12-01. Six shapes, laid out so that position order, creation order and
z-order all disagreed, selected with `Shape.Select(replace: false)` -- the object-model
equivalent of a ctrl-click -- in two different deliberate orders. `ShapeRange.Item(1..n)`
came back in exactly the order they were added, both times.

- **`SelectAll()` comes back in z-order instead** (creation order, bottom shape first).
- So the order is meaningful for a click-built selection and arbitrary for a wholesale
  one, and **nothing in the range itself says which kind it is**. Watching the selection
  across polls does: a box select appears whole and never grows, while clicking always
  passes through a smaller selection.
- `Shape.Id` is stable across reads and is the cheap way to compare one reading of a
  selection with the next.
- Measuring this needs a real window, because there is no `Selection` without one -- but
  it does NOT need synthesised clicks, which is the thing worth knowing: `Select(replace:
  false)` is the same mechanism and is scriptable.

## A ZOOM IS A SHAPE THE OBJECT MODEL CANNOT MAKE, AND BARELY RECOGNIZES

Measured 2026-12-01 against a Summary/Section Zoom deck.

A Section Zoom tile is a `p:graphicFrame` whose `graphicData` carries the 2016
`psez:sectionZm` payload, with an `mc:Fallback` picture for older PowerPoint. To the object
model it is `Shape.Type = -2` -- not a picture, not a chart, not a placeholder, just
"something".

- **The ribbon ids, checked against this build**: `SectionZoomInsert` and
  `SlideZoomInsert` exist; `ZoomInsert`, `SummaryZoomInsert`, `InsertSectionZoom`,
  `InsertSlideZoom`, `InsertSummaryZoom` and `InsertZoomGallery` are not idMso values at
  all. `SectionZoomInsert` reports DISABLED until the deck has sections, which is a
  useful thing to gray a button on.
- **There is no Add for it.** `Shapes.AddZoom`, `AddSectionZoom`, `AddSlideZoom`,
  `AddSummaryZoom`, `AddZoomObject` -- none of them exist. The only way to make one is
  PowerPoint's own `SectionZoomInsert` ribbon command, which does exist (probe by whether
  `GetEnabledMso` THROWS, not by what it returns) and which raises a dialog.
- **Almost every ordinary shape property still works on it**: position, size, aspect lock,
  z-order, name, tags, rotation, visibility, fill, line, picture format, action settings.
  So a zoom can be arranged, renamed and animated; it just cannot be created.
- **`Duplicate()` keeps it a zoom, pointing at the SAME section.** The target `sectionId`
  lives in XML the object model cannot reach, so duplication is no way around the missing
  Add.
- **`SectionProperties.SectionID(i)` returns the GUID** the zoom XML keys on, along with
  `FirstSlide`, `SlidesCount`, `AddBeforeSlide`, `Rename` and `Delete`. Sections are fully
  scriptable even though the tiles that point at them are not.
- **Return to Zoom is recorded by ABSENCE.** The zoom XML carries `transitionDur` and
  sometimes `showBg`, and no `returnToParent` at all when it is on. Do not look for an
  attribute to confirm a default.

## ARTISTIC EFFECTS ARE INVISIBLE TO THE OBJECT MODEL, AND PickUp/Apply LIE ABOUT IT

A picture blurred with Format Picture > Artistic Effects stores
`<a14:imgEffect><a14:artisticBlur radius="21"/>` plus a cached pre-blurred copy of the
image as a second `imgLayer`. There is no artistic-effect API on `PictureFormat`.

**`Shape.PickUp()` on the blurred picture followed by `Shape.Apply()` on a clean one
returns successfully and transfers nothing.** Verified by saving the result and reading the
XML: no `artisticBlur`, no `imgLayer`. Both calls report success.

The lesson is the general one for this codebase: a format-copy call that cannot fail is not
evidence that anything was copied. Read the file back, or compare a property you can see.

## A ZOOM TILE IS ACCEPTED AS AN ANIMATION TRIGGER

`TimeLine.InteractiveSequences.Add()`, then `AddEffect(shape, msoAnimEffectAppear, 0,
msoAnimTriggerOnShapeClick)`, then assigning `Timing.TriggerShape` to a zoom tile: all
accepted, and the saved XML wires the trigger's `spTgt` to the tile's `spid`.

**Accepted is not fired.** Whether PowerPoint runs that animation during a show, given the
same click also launches the zoom, cannot be measured from COM -- `View.GotoSlide` bypasses
the zoom, and clicking the tile means synthesising input into a running slide show.

## Poster frames are possible from code (this was the wall the AI skill hit)

`MediaFormat` has two methods for the poster frame:

```
void SetDisplayPicture(int)             the frame at a time in milliseconds
void SetDisplayPictureFromFile(string)  an image file
```

So no `ffmpeg`, no frame grabbing, no "set it by hand in ten seconds" instructions.

**But the argument is validated against the TRIMMED length while the seek runs from absolute
zero.** That inconsistency is the trap:

| What was done | Result |
|---|---|
| Untrimmed, `SetDisplayPicture(30000)` | frame at 30000 |
| Trim 50000-100000, **then** `SetDisplayPicture(30000)` | the same frame at 30000, not 80000 |
| `SetDisplayPicture(30000)` **then** trim 100000-110000 | the same frame, and it survives the trim |
| Trim 100000-110000 (length 10000), then `SetDisplayPicture(100000)` | **rejected**: `Invalid request. Illegal value.` |

A rejected call leaves the previous poster in place and changes nothing else, so a segment
late in a video would silently keep the wrong frame.

**Therefore: set the poster BEFORE applying the trim**, while the clip is still full length and
any absolute time is in range. `Ppt.SetSegment` clears the trim, sets the poster, then trims.

## Trim

* `MediaFormat.Length`, `StartPoint` and `EndPoint` are all **absolute milliseconds** in the
  untrimmed video. `EndPoint` reads as the full length on an untrimmed clip.
* In the file format, `p14:trim` `end` is milliseconds cut **from the end**, so
  `end = Length - EndPoint`. The two are not the same thing.
* **A zero attribute is omitted entirely.** Segment 1 writes `<p14:trim end="146212"/>` with no
  `st`, and the last segment writes `<p14:trim st="21732"/>` with no `end`. A parser that
  requires both attributes reports perfectly good slides as untrimmed.

## Timing falls out of one number

The approved deck's timing block is reproduced by the object model with no XML surgery:

* The gradient bar's effect is triggered **after previous**, so setting the video play effect's
  `Timing.Duration` to the segment length makes PowerPoint write **both** the play duration and
  the bar's delay. On a 18844 ms segment both came out `18844`.
* `MainSequence.AddEffect(shape, 2, 0, 3)` — `msoAnimEffectFly`, after previous — writes
  `presetID="2" presetClass="entr" presetSubtype="4"`, which is exactly the Fly In from bottom
  in the tested recipe. **The default direction is already "from bottom"**; setting
  `EffectParameters.Direction` is unnecessary, and invalid values are silently coerced (11 and 5
  both read back as 3).
* The video play effect is `msoAnimEffectMediaPlay` = **83**, trigger with previous.
* Fade transition is `EntryEffect` = **3849**, `Duration` 0.7, which writes
  `<p:fade/>` with `p14:dur="700"`.

## The gradient bar

`TwoColorGradient(1, 1)` — `msoGradientHorizontal` — is the one that runs **top to bottom**
(`<a:lin ang="5400000"/>`). `msoGradientVertical` (2) runs left to right (`ang="0"`), which is
not what the recipe wants. The naming refers to the bands, not the direction of the color.

`Line.Visible = msoFalse` does write `<a:ln><a:noFill/></a:ln>`. It is required: without it the
rectangle inherits an outline from its `<p:style>` `lnRef`, and the shape has no `a:ln` at all.

## Duplicating shares the video

`Slide.Duplicate()` shares the embedded media part rather than copying it. Splitting a 15 MB
video into 4 slides grew the file by 2.8 MB — the three new poster images — and all four slides
reference the same `../media/media1.mp4`. Bookmarks, however, are per shape: clearing them on
one slide left the others untouched.

## Loading a COM add-in into PowerPoint

Two separate things cost real time here.

**1. The interface declarations must match the primary interop assemblies exactly.**
`IDTExtensibility2` and `IRibbonExtensibility` are declared by hand in `Interop/OfficeInterfaces.cs`
so the build needs only the .NET SDK. They were originally declared with
`[InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]` and a `ref object[] custom`. Both are
wrong:

* Neither interface carries `[InterfaceType]` in the PIA, so both default to **dual**. Declaring
  dispatch-only leaves the wrapper with no vtable past `IDispatch`.
* `custom` is a ByRef `SAFEARRAY(VARIANT)`: `ref Array` with
  `SafeArraySubType = VarEnum.VT_VARIANT`.

Neither mistake fails the build. PowerPoint simply declines to load the add-in, **nothing is
written to our log** (the failure is in the interop stub before any of our code runs), and the
only outward sign is Office quietly setting `LoadBehavior` to 2.

The correct shape was read out of the real PIAs by reflection rather than guessed:
`C:\Windows\assembly\GAC\Extensibility\7.0.3300.0__b03f5f7f11d50a3a\Extensibility.dll` and
`C:\Windows\assembly\GAC_MSIL\office\15.0.0.0__71e9bce111e9429c\office.dll`. Do that again
rather than guessing if either interface ever needs to change.

**2. PowerPoint does not load COM add-ins on the Start screen.** Launching `POWERPNT.EXE` with
no file, letting it sit on the recent-files screen, loads nothing and leaves `LoadBehavior` at 3
with the add-in absent from `Application.COMAddIns` entirely. Launch it **with a presentation**
and it connects immediately. This is a testing trap, not a product problem.

Related traps while testing:

* **`New-Object -ComObject PowerPoint.Application` does not load COM add-ins**, and a PowerPoint
  started that way lingers and absorbs later `Start-Process` launches, so every "fresh" start
  silently reuses the add-in-free instance. Confirm the process is actually gone first.
* `New-Object -ComObject PowerPanes.AddIn` from PowerShell proves very little: PowerShell is a
  .NET process and creates the class directly. To test activation the way PowerPoint does it,
  through `mscoree`, use a native host — `cscript` and a two-line `.vbs` works.
* Ribbon callbacks are invoked **by name through IDispatch**, which is why `Connect` is
  `ClassInterfaceType.AutoDual`. With `ClassInterfaceType.None` the buttons do nothing at all,
  silently. `cscript` calling `o.OnSplit Nothing` is a quick check that they are reachable.

## OPEN, INTERMITTENT: a flash of the video's first frame during the Fade

Reported 2026-11-24: presenting a split deck showed the first frame of the WHOLE video during
the Fade, instead of that slide's poster frame, going 2->3 and 3->4 but apparently not 1->2.
Not reproducible since, by either of us. Parked deliberately -- **if it recurs, the agreed
answer is to set the segment slides to None instead of Fade** and accept the loss.

What was established, so nobody re-runs it:

- **The file is not the difference.** A deck that flashed and a deck that did not were compared
  part by part. They differed ONLY in `p14:creationId`, the random number PowerPoint stamps on
  each new slide. Same trims, same posters, same timing, same transition, identical media.
  Two functionally identical files behaved differently, so the cause is outside the file.
- **The apparent 1->2 exemption is probably an illusion.** The owner noticed that this video's
  frame 0 and the frame at 2.9 s look nearly the same, so a flash there would not be visible.
  That fits "every transition flashes" far better than "slide 1 is special".
- **Toggling the transition to None and back does not repair anything in the file** -- diffing
  before and after showed only a namespace-placement change. It most likely just forced
  PowerPoint to re-render the slides for that session.
- Frames captured during a real 2->3 fade were compared against the video's frame 0 and against
  that slide's own poster. Every captured frame was much closer to the correct poster
  (~20 vs ~74). **Treat that as inconclusive, not as a negative**: the capture clock starts
  after `View.Next()` returns, and if that call blocks through the transition the fade was
  never sampled. A sharper test would have to capture concurrently with the advance.
- `Ppt.ApplyFadeTransition` now writes the transition rather than inheriting it, so our output
  is byte-identical to a hand-applied Fade. That was a tidy-up, not a fix.

## The selection enum is not what it looks like

`PpSelectionType` numbers slides **1**, not 2:

```
ppSelectionNone = 0   ppSelectionSlides = 1   ppSelectionShapes = 2   ppSelectionText = 3
```

Getting this wrong is quiet rather than loud. `Selection.SlideRange` returns the slide whatever
is selected on it, so a command that only needs "the current slide" keeps working while a
command that needs *several* slides silently sees none and reports that nothing is selected.
Split was written against the wrong value and worked anyway, through its fallback to
`Window.View.Slide`; Merge is what exposed it.

**Selecting slides from code only registers as a slide selection when the thumbnail pane is
active.** `Slides.Range(...).Select()` in Normal view leaves `Selection.Type` at 0 unless
`Window.Panes.Item(1).Activate()` is called first, or the window is in Slide Sorter view. A
person clicking thumbnails is already in that state, so this is a testing detail rather than a
product one — but a test that skips it fails in a way that looks like a bug in the command.

## getEnabled is a trap for selection-dependent buttons

Office calls `getEnabled` when the ribbon loads and when it is explicitly invalidated. Changing
the slide selection invalidates nothing, so a button whose availability depends on the selection
is left showing whatever it decided earlier — grayed out exactly after the change that should
have enabled it. Both buttons are therefore always enabled, and each command explains what it
needs. Making this work properly would mean handling `WindowSelectionChange` and calling
`IRibbonUI.Invalidate`, which needs COM event plumbing that late binding makes awkward.

## Where to get real idMso values: PowerPoint's own customisation file

Built-in commands can be hosted on a custom tab with `<control idMso="..."/>`, but the id has
to be right. Unlike `imageMso`, where a wrong value just renders blank, a wrong `idMso` is not
a silent no-op and can cost the whole tab. Guessing is not worth it, and searching the web for
the Playback tab's bookmark commands turned up nothing usable.

**PowerPoint will tell you itself.** Customising the ribbon or the Quick Access Toolbar writes
`%LOCALAPPDATA%\Microsoft\Office\PowerPoint.officeUI`, and every built-in command in it is
recorded with its real identifier. Note the attribute is **`idQ="mso:Name"`**, not `idMso=`, so
searching that file for `idMso` finds nothing and looks like a dead end -- strip the `mso:`
prefix and the rest is what goes in `idMso`.

That file gave, verified rather than guessed:

| Command | idMso |
|---|---|
| Add Bookmark | `VideoBookmarkAdd` |
| Remove Bookmark | `VideoBookmarkRemove` |
| Trim Video | `VideoToolsTrim` |
| Volume | `VideoVolumeGallery` |
| Animation Pane | `AnimationCustom` |
| Selection Pane | `SelectionPane` |

These are contextual commands from the Playback tab, and they keep their contextual behavior
on a custom tab: with a video selected and the playhead not on a bookmark, Add Bookmark is
enabled and Remove Bookmark is grayed; click Add and the two swap over. Confirmed end to end on
2026-11-24 -- clicking Add Bookmark on the PowerPanes tab took the video from 3 bookmarks to 4,
with the new one at 0 ms.

## imageMso

`TableSplitCells` renders **blank** — an invalid id fails silently rather than erroring.
`ObjectsUngroup` and `ObjectsGroup` both render, and read as splitting apart and joining
together. Verify any `imageMso` by looking at the button; nothing else will tell you.

## Dialogs need an owner window

`MessageBox.Show` without an owner opened the report **on a different monitor** — in this case a
display output that shows nothing. PowerPoint appears to freeze,
because the box is modal and invisible. Every message box now passes
`Application.HWND` as its owner, which centers it on PowerPoint's own window.

## ANY COM REFERENCE STOPS POWERPOINT EXITING, AND THAT WILL MISLEAD YOU

`New-Object -ComObject PowerPoint.Application` -- or touching ANY child object off it,
`Presentations`, `COMAddIns`, a `Slide` -- hands the calling process a reference, and while one
is held **PowerPoint cannot exit**. It sits there with no documents, ignores `Quit()`, and
absorbs the next `Start-Process` launch instead of starting fresh. Releasing the Application
object is not enough: every child object is its own reference.

This cost real time twice on 2026-11-24, in two different disguises:

1. **"The add-in will not load."** Launch after launch reported no add-in, because each launch
   was being handed to a surviving automation instance that never loads COM add-ins. The add-in
   was fine; the process was not.
2. **"PowerPoint will not quit, so something on this machine is broken."** A test asked, over
   COM, whether PowerPoint had exited -- while holding the references that stopped it exiting.
   It could only ever answer no, including in Safe Mode, which produced a confident and wrong
   conclusion about add-ins being at fault.

**So: a test of whether PowerPoint exits must not touch COM.** Use
`(Get-Process POWERPNT).CloseMainWindow()`, which is what clicking the X does, and check with
`Get-Process`. If a guard needs COM -- "is anything open before I stop this?" -- run it as a
SEPARATE process whose exit releases the references (`tools/who-launched-powerpoint.ps1` and
the check beside it are built that way). Measured with no COM involved: PowerPoint closes
cleanly in about 6 seconds with every add-in loaded, confirmed by this add-in's own log showing
`disconnected (ext_dm_HostShutdown)`.

## A "new blank session" after closing PowerPoint can be a crash

Seen on 2026-11-26: closing the last presentation brought up a fresh start screen, and
dismissing that led to an offer of Safe Mode. It looked like something relaunching PowerPoint.
The Windows Application log showed PowerPoint faulting on exit in `VBE7.DLL`, the VBA engine,
and Office's crash recovery starting a new instance ten seconds later.

- **Read the Application Error records first** for anything that smells like a crash or restart.
  They settled in seconds what watching processes could not settle at all.
- **One clean exit proves nothing about an intermittent crash.** An earlier note here cleared
  the VBA add-ins on that basis, and it was wrong.
- **Unloading a VBA add-in mid-session does not help.** The engine is already initialized, so a
  test that turns one off only means something after a full restart.
- **A crash-restarted PowerPoint did not load our COM add-in**, with `LoadBehavior` still 3 and
  nothing disabled. "The add-in is missing" after a crash is a symptom of the crash.
- **Two crashes in `clr.dll` were ours**, on 2026-11-24, while the add-in still had the wrong
  `IDTExtensibility2` declaration. There were none after it was corrected.

`tools/who-launched-powerpoint.ps1` tells a surviving process from a newly launched one.

## Driving PowerPoint from PowerShell

Not add-in behavior, but it cost time twice:

* PowerPoint rejects COM calls while busy (`RPC_E_CALL_REJECTED`, `0x80010001`). Retry with a
  short wait. Code inside the add-in never sees this.
* PowerShell **unrolls an enumerable return value**, so returning an empty COM collection from a
  function yields `$null`, and **indexing a COM object with `[0]`** calls its DISPID 0 property
  instead. Both look like the object model misbehaving and are not.
* `$ppt.Visible = $true` fails; it wants `msoTrue` (-1).

## Custom task panes, measured end to end 2026-11-26

The Size & Position pane works: it renders, follows the selection, writes values back, and
reads them again. What follows is what had to be true for that, because almost none of it
fails loudly.

### The control is a SECOND COM class, and it must be an ActiveX control

`ICTPFactory.CreateCTP` takes a **ProgID**, not an object. Office calls `CoCreateInstance`
itself, so the pane's control is registered in its own right beside the add-in class --
same DLL, different CLSID. On top of the ordinary managed-class keys it needs:

* a `Control` subkey (empty),
* `Implemented Categories\{40FC6ED5-2438-11CF-A3DB-080036F12502}`, the control category,
* `MiscStatus\1` = `131473`, the OLEMISC flags a windowed inside-out control reports.

`regasm /codebase` writes these for a `Control`-derived class; `tools\install.ps1` writes
them by hand, in `Register-ManagedClass -AsControl`.

**Prove the registration without Office.** `New-Object -ComObject PowerPanes.SizePositionPane`
from a `-STA` PowerShell either creates the control or reports exactly why not. That caught a
`NullReferenceException` in the constructor in seconds, where through PowerPoint it would have
been a pane that silently never appeared.

### `EApplication` is a DUAL interface, so declare all 33 events in order

The sink mirrors the PIA the same way `IDTExtensibility2` does: `[ComImport]`, GUID
`914934C2-5A91-11CF-8700-00AA0060263B`, no `[InterfaceType]`. Because it is dual, Office may
call through the **vtable**, which is positional -- so every event is declared, in the
original order, with its original dispid, even the twenty-odd we ignore. Leaving one out
would shift every slot after it.

`AfterShapeSizeChange` (2033) is the only event for a shape changing, and it covers
**resize only**. There is no move event. A drag, an arrow-key nudge, an undo and a
redo all change `Left`/`Top` with nothing raised, which is why the pane polls five
properties every 300 ms as well as listening. Events make it feel instant; the poll makes
it correct.

### `DocumentWindow.HWND` throws while PowerPoint is starting

Measured: PowerPoint hands over the pane factory **before** it has a usable document window,
and reading `HWND` on the window it does return fails with `MissingMemberException: Error
while invoking HWND`. A pane is per-window, so something has to identify a window --
**use RCW reference identity** (`ReferenceEquals`), since two RCWs for one COM object are the
same object in an apartment, and unlike `HWND` it cannot throw back out of PowerPoint.
`PaneHost` then retries once a second until the window exists.

### Smaller traps, each of which cost a run

* **`&` in a task pane title is an accelerator.** "Size & Position" renders as `Size _Position`.
  `&&` gives one ampersand.
* **Setting `Size` in a `Control` constructor raises `OnResize` before the children exist.**
  A layout method that touches a child field then throws `NullReferenceException` from inside
  `CoCreateInstance`, where nothing explains it.
* **`TextBox.SelectAll()` on `Enter` does not survive the click that caused it** -- the mouse
  up afterwards puts the caret where the pointer was. Typing `10` into a box reading `20.00"`
  gave `20.0100"`, which is a valid number, so it was applied. Select again on `MouseUp`.
* **A single-line `TextBox` does not handle Ctrl+A.** It has to be done in `KeyDown`.
* **`Shape.Left` and `Shape.Top` are ALWAYS the top-left corner.** The Format pane's
  "From: Center" is a display convention with nothing behind it in the object model, so the
  conversion lives in `ShapeBox` and has to be exactly reversible.
* **Writing `0` reads back as `-7.874016E-05`.** PowerPoint stores geometry in EMUs and
  converts, so a value written as a double never comes back identical. Comparing exactly
  reports a change on every poll, forever; `ShapeBox.Matches` allows 0.005 pt.
* `Shape.LockAspectRatio` does the aspect-ratio work for us: with it set, writing `Width`
  moves `Height` too. Verified live -- 16.00" gave 9.00".

### A change test has to cover everything the pane shows

The pane only repaints its boxes when something has moved, so that typing is never
interrupted. The first version compared geometry and the shape's name -- and not
`LockAspectRatio`. Turning the lock off and back on at the same size therefore left the
padlock drawn open on a shape that was locked, and nothing would correct it until the shape
was next resized. Caught by reading the state back out of PowerPoint and comparing it with
what was on screen, which is the only check that would have found it.

## Drawing the pane, measured 2026-11-26

The second pass put every field inside the drawing and dropped the separate rows beneath it.
Five things came out of doing that which were not obvious beforehand.

**Place the BOXES first and run the dimension lines through their centers**, not the other
way round. The obvious order -- decide where each dimension line goes, then center its box on
it -- means a box clamped away from something it would collide with leaves its line behind.
Inverting it makes a collision impossible: the line is drawn at the box's center, wherever the
box ended up, and it still measures the same two points. A dotted tick carries the shape's
edge out to meet a line that had to move off it.

**A span too short for its box needs a leader, not a smaller box.** Measuring from the center
turns both position dimensions into the gap between two center lines -- about forty pixels
across and twenty down on a 300-pixel pane. The box stays where it was and a leader runs out
to the span, which is what a drawing does and what the owner's own sketch drew.

**Guides drawn before the shape are erased by its fill**, and the failure is quietly
asymmetric: the slide's center lines survive outside the shape, so the picture looks almost
right, while the shape's own center lines -- entirely inside it -- vanish completely. It read
as "the red guides are not implemented". Draw them after.

**A tooltip set on a container is invisible when a child fills it.** `DimField` is a `Panel`
with a `TextBox` covering all but a four-pixel border, so `SetToolTip(field, ...)` showed
almost nowhere and the first set of tooltips went unnoticed entirely. Set it on both.

**And a WinForms `ToolTip` does not wrap.** It lays the string out as given, so a
two-sentence explanation becomes a single line most of the screen wide -- nothing like the
tooltips Office itself shows. The wrapping has to be done in the string, and a fixed column
(44 characters, which is about what PowerPoint's own run to) is what makes every tip the same
width. Office's shape is a name, a blank line, then the paragraphs.

**The wheel works on hover because WINDOWS routes it there, not because the control has
focus.** "Scroll inactive windows when I hover over them" is on by default and sends
`WM_MOUSEWHEEL` to whatever is under the pointer. Worth knowing before building anything to
replace it -- and worth handling on the panel as well as the text box, since the pointer can
be on the border.

**A drawn handle is not a control**, so it has no hit testing, no hover state and nowhere to
hang a tooltip. All three are a few lines in `OnMouseMove`/`OnMouseDown` -- but size the hit
area to the FINGER, not to the drawing. An 18-pixel circle is a 9-pixel target, which on this
4K screen at 100% is about two millimeters of glass; it was missed twice by three pixels
while being tested. The circle stays small because the drawing has no room for a big one, and
the rectangle that answers to the mouse is inflated by seven.

### Checking a drawing without starting PowerPoint

`tools\preview-pane.ps1` hosts the pane in a plain form, fakes a selection through reflection
and saves a PNG. Install, start PowerPoint, open a deck, select a shape and screenshot is
about a minute a look; this is about a second, which is the difference between arguing with a
layout and accepting the first one that compiles. It loads a COPY of the DLL, because loading
the built one locks it and the next build fails.

It proves nothing about PowerPoint -- geometry, writes and events still have to be tried for
real, and the draw-order bug above was found in a preview while the clamping arithmetic was
only settled live.

## The Format pane, measured 2026-11-26

Everything here came from calling PowerPoint and reading what came back, not from
documentation. Three of the answers are the opposite of what the Format Shape pane implies.

### What the object model will not give you

* **`LineFormat` has NO `JoinStyle` and NO `EndCap`.** PowerPoint's own Format Shape pane
  offers Cap type and Join type; the object model does not expose either. A late-bound read
  returns **null**, which is how a property that does not exist answers -- not an error. They
  are in the file format and out of reach, so the Line section leaves them out rather than
  pretending.
* **`CommandBars.GetImageMso` fails outright** with `E_UNEXPECTED`, so Office's own icons
  cannot be borrowed for a pane. Anything a pane needs to show has to be drawn.
* **There is no way to add a shape to an existing group**, and `Shapes.Range(...).Group()`
  given a range that contains a group **FLATTENS it** rather than nesting -- measured: a
  3-member group plus one shape came back as a 4-member group, not a group of two. Ungroup
  and regroup also **loses the group's name** (`Group 4` became `Group 5`).

### Sentinels that look like values

* **`-2147483648` is "the shapes disagree"**, and it is a perfectly ordinary int. A
  `ShapeRange` whose shapes differ answers it for any property.
* **So does a LINE THAT IS NOT VISIBLE.** `Line.Weight`, `Line.DashStyle` and
  `Line.Transparency` all return it on a shape with `Line.Visible = 0`. A pane that grays
  those rows instead of hiding them shows a two-billion-point line.
* **`EndArrowheadStyle` is 2 (Triangle) on a plain rectangle**, and always has been -- it is
  the stored default, not something the shape draws. Showing the arrow rows for every shape
  tells people their rectangle has an arrow on it. Only `msoLine` (9), `msoFreeform` (5) and
  connectors have ends.

### Two enums for one idea

* **"No fill" is NOT a fill type.** `Fill.Visible = 0` leaves `Fill.Type` reading 1 (solid),
  so a section that reads `Type` alone reports an unfilled shape as a filled one -- and the
  first thing anybody does to it is give it a color it did not have. Read `Visible` first.
* **Theme colors have two different indexes.** A shape's `ObjectThemeColor` calls
  Background 1 `14`; the theme's own `ThemeColorScheme` calls it `2`. Reading the scheme with
  the writing enum returns the wrong colors and never fails. Also note the accessor is
  `scheme.Colors(i)`, not `scheme.Item(i)`.
* **Writing a theme color as RGB looks identical and quietly severs the shape from the
  theme.** `ObjectThemeColor` plus `Brightness` is the write; `RGB` is a different thing that
  happens to produce the same pixels today.
* An Office color is **BGR**: `Fill.ForeColor.RGB = 255` is RED.

### WinForms traps, all three silent

* **`Control.Visible` reports the EFFECTIVE visibility.** A child of a parent that is not yet
  shown answers `false` however its own flag is set. A section laying itself out before the
  pane was on screen therefore skipped every row and collapsed to nothing. Keep the wanted
  state in your own field. Found by rendering the pane off-screen, where nothing is shown yet
  and so everything was hidden.
* **`TextRenderer.DrawText` treats `&` as an accelerator**, exactly as a task pane title does.
  "Size & Position" drew as `Size _Position`. `TextFormatFlags.NoPrefix`. That is the same
  trap twice in two unrelated APIs.
* **A re-layout guard needs more than one pass.** Giving a section its width makes its body
  re-layout, which changes the body's height -- and the restack that asks for is the one the
  guard just swallowed. The first pass necessarily uses the old height, and the drawing was
  clipped by exactly that much. Loop until nothing moves.

### A diagnosis that was probably wrong, kept as a warning

A `ToolStripDropDown` hosting the color grid rendered it and appeared to swallow every
click: no hover, no selection, and the popup did not even close. A borderless top-level
`Form` behaved identically. **Both were then shown to be a measuring error**: the same
synthetic clicks also failed on an ordinary `ContextMenuStrip`, which certainly works, and
driving that menu from the KEYBOARD selected an item immediately. Automated clicks in this
setup do not reach top-level popup windows owned by the add-in.

The color grid is inline under its swatch now, and that is the right design for a pane
docked against the edge of the screen -- there is no room to the right of it for a popup --
but the evidence that the popup was broken does not stand up. **When a control takes no
input, check the test before changing the code**: drive it from the keyboard, which goes
through a different path entirely.

## Round two on the Format pane, measured 2026-11-26

* **A `ProfessionalColorTable` does not reliably decide the selected row's color.**
  `MenuItemSelected`, the gradient pair and `UseSystemColors = false` were all set, and a
  dropdown still highlighted with the Windows accent and near-white text on it -- unreadable,
  and reported as such. Overriding `OnRenderMenuItemBackground` and painting the row is the
  only way to be sure what lands on screen. Pick the TEXT color from the background's
  luminance rather than from the theme: a fixed one cannot serve both light and dark, and
  choosing by eye is how the unreadable pairing got there.

* **A slider that is polled fights the hand holding it.** The pane re-reads the shape several
  times a second, the shape does not change until the drag ends, so every poll yanked the
  thumb back -- which reads exactly like a slider snapping to one value and refusing to
  leave. Ignore external updates while the control is being used. Same shape as the text box
  rule already here, and worth stating generally: **anything a poll writes to needs a "not
  while the user is in it" guard.**

* **Showing a row is not the same as placing it.** Flipping `Visible` without re-running the
  layout leaves the control at 0,0 -- the gradient's angle box drew on top of the fill
  dropdown. Every show or hide has to be followed by an arrange.

* **An eyedropper cannot be built from mouse events.** Once the pointer leaves PowerPoint
  there are none, and a control cannot capture the mouse across another application. Polling
  `GetCursorPos` and `GetPixel` gets the color, but polling the button misses a click shorter
  than the interval -- and, worse, the click still reaches whatever is underneath, so
  sampling a color from the slide deselected the shape being formatted. A **low-level mouse
  hook** (`WH_MOUSE_LL`) solves both: it sees every click whatever its length, and returning
  1 stops the event dead. Keep the delegate in a FIELD -- one that only Windows holds a
  pointer to is collectable, and the process then dies on the next mouse move with nothing
  in any log.

* It samples what is DRAWN, so a semi-transparent shape samples as the blend rather than as
  its own fill. That is the same behavior as PowerPoint's own eyedropper and worth saying in
  the tooltip rather than treating as a defect.

## Text formatting, measured 2026-11-26

* **`Application.FontNames` reports a COUNT OF ZERO from an add-in.** PowerPoint's own font
  list is simply not reachable. Windows' `InstalledFontCollection` is the same set and does
  work. (`CommandBars.GetImageMso` fails outright too, so nothing of Office's own furniture
  can be borrowed: see the Format pane notes above.)

* **A HIGHLIGHT CAN BE SET BUT NOT REMOVED.** `Font.Highlight` has no `Visible`; setting
  `RGB` to -1 gives WHITE rather than none; `Type` is read-only; `ObjectThemeColor = 0` is
  rejected as out of range; and `CommandBars.ExecuteMso` refuses every plausible id for it
  (`TextHighlightColorNone`, `TextHighlightNoColor`, `TextHighlightColorPicker` and others
  all answer "Value does not fall within the expected range") even though `GetEnabledMso`
  works fine on the same object. The pane sets highlights and says in its tooltip that only
  Ctrl+Z or the Home tab takes one off.

* **`Highlight.RGB` answers 0 -- BLACK -- when there is no highlight at all.** The swatch has
  to be decided by `Highlight.Type`: 1 is msoColorTypeRGB, and an unhighlighted run reports
  -2. Reading the color alone paints a black square over "none", which is both wrong and the
  sort of wrong somebody acts on.

* **`Bullet.Visible` must be set BEFORE `Bullet.Type`.** Switching Visible on restores
  whatever type was last stored -- measured: a run that had never been a list came back as
  type 2, numbered -- so setting the type first and Visible second gets the wrong list.

* **`Shape.PickUp` and `Shape.Apply` exist**, which is PowerPoint's format painter without
  the mode. They carry the WHOLE of a shape's formatting, fill and line included, not just
  text. Two buttons say that honestly and can be used more than once.

* **Font2 tri-states are -1 on, 0 off and -2 mixed**, so `if (bold)` is true for a mixed
  selection. Compare against -1. Same family as the sentinel traps above.

* **All caps and small caps are ONE property**, `Font.Caps` (0 none, 1 small, 2 all), so two
  buttons for them have to clear each other rather than both light up.

* **`Font.Caps` is also the honest way to do Change Case.** PowerPoint's own Change Case
  REWRITES the text, which loses per-run formatting and cannot be undone once that
  formatting is gone. Caps changes only how it is drawn and can be switched off.

### A four-second pane, from nine hundred menu items

The font dropdown built a `ToolStripMenuItem` per installed font -- about 300 -- and three
panes are created at startup, so **the pane took four seconds to appear**, measured from the
add-in's own log (`ribbon loaded` at :00, `format pane created` at :04). Building the menu on
first open instead puts both lines in the same second. Almost nobody opens the font list, and
the one who does will not notice the fraction of a second it costs then.

**Check the gap between the log lines after adding anything to a pane's constructor.** A pane
that is late is indistinguishable from one that failed to load.

## Grouping, measured 2026-11-26: a shape CANNOT be added to an existing group

Four routes were tried on a scratch deck, each
against a named three-member group carrying one Appear animation, plus one loose shape:

| Route | Result |
|---|---|
| `Shapes.Range("MyGroup","D").Group()` | **flattened** -- four loose members, no nesting |
| `Selection.ShapeRange.Group()` | **flattened** -- identical, so the Selection path is not a different code path |
| `CommandBars.ExecuteMso("ObjectsGroup")` | **flattened**, name became `Group 6`, and `MainSequence.Count` went 1 -> 0 |
| `shape.Cut()`, select a GroupItem to enter the group, `Shapes.Paste()` | pasted at SLIDE level; the group was untouched |

The third one is the important measurement: that is the ribbon command the UI itself runs,
so **PowerPoint's own Ctrl+G flattens here too**, and it destroys both the group's name and
its timeline entries while doing it. Adding to a group would most likely take
surgery on the saved file.

So the Selection pane can reorder within a container, but **dragging a row INTO a group is
not implementable through the object model.** Do not spend another session looking for the
call; look at the file format instead.

## There is no idMso for More Columns, measured 2026-11-26

`GetLabelMso` was tried against 33 candidate ids -- `TextColumns`, `TextColumnsMore`,
`TextColumnsPowerPoint`, `AddOrRemoveColumns`, `ParagraphColumns`, `ColumnsDialog` and the
rest. **Every one throws**, while `ObjectRotateRight90`, `ObjectRotateLeft90`,
`ObjectFlipVertical`, `ObjectFlipHorizontal` and `ParagraphDistributed` all answer with
their labels on the same call. So the misses are real absences, not a disabled control.

The dialog sets exactly two things and both are in the object model:
`TextFrame2.Column.Number` (1-16) and `TextFrame2.Column.Spacing` (points). Verified by
writing 2 and 18 and reading them back. Offering those two fields is better than launching
a modal anyway.

`MsoParagraphAlignment` 5 is Distribute, confirmed by writing it and reading it back.

## Rotation has to be written SHAPE BY SHAPE

`ShapeRange.Rotation = x` gives every selected shape the SAME angle. A quarter turn is
therefore a loop over `Range.Item(i)`, each read-then-written, or a mixed selection snaps
into alignment instead of rotating. `ShapeRange.Flip` has no such problem -- it mirrors
each shape in place and leaves Left and Top alone.

## Icons: center on the INK, not on the line box

Every text API -- `DrawString` with `LineAlignment.Center`, `TextRenderer` with
`VerticalCenter` -- centers the font's LINE BOX, which reserves room under the baseline for
descenders. `A`, `AA` and `Aa` have none, so that reserved space is all below the letter and
the glyph rides visibly high. Beside `B`, `I` and `U` it reads as a misaligned button.

Correcting it with a descent-derived fudge factor does not work either: the error depends on
cap height, so the 11pt and the 8pt glyphs need different corrections. **Measure the glyph
outline instead** -- `GraphicsPath.AddString` then `GetBounds()` -- and translate so the ink
rectangle lands in the middle of the cell. No constants, and the returned rectangle is also
what the underline and the strikethrough should be placed against.

Two side effects worth knowing: `FillPath` gives grayscale antialiasing rather than
ClearType, which actually looks cleaner on a dark pane, and the glyphs come out a touch
lighter.

## An icon that cannot be told apart from its neighbour is a BUG, so render them together

`tools\icon-sheet.ps1` draws every `Icon` at its real size and magnifies the lot. Three
failures showed up only there and would have shipped otherwise:

- The three vertical-anchor icons were **identical at a glance**. Inset like every other
  icon they come out a 12-pixel square, and a block of text inside that leaves two or three
  pixels of slack whichever end it sits at. They now use the whole cell and two lines of
  text rather than three.
- The strikethrough stroke hid inside the `S`'s own middle stroke, so the button read as a
  plain `S`.
- The eyedropper's barrel was nearly as wide as its bulb, so it read as a torch.

Still known-weak and not worth fixing yet: `ArrowSmall`/`Medium`/`Large` are nearly
identical, and so are `DashSquareDot`/`DashRoundDot`.

## The Selection pane, measured 2026-11-26

**GroupItems comes back in CREATION order, not z-order.** Bringing a child to the front
changes its `ZOrderPosition` and leaves the collection order exactly as it was -- measured:
children at z 2,3,4 became 4,2,3 while `GroupItems` still enumerated B, C, A. The top-level
`Shapes` collection happens to agree with z-order, which is what makes this easy to miss.
Sort by `ZOrderPosition` everywhere.

**`ZOrderPosition` is unique across the whole slide, children included.** A slide with four
top-level shapes and one three-member group numbers 1 to 7. That makes it a far better
identity than the name: names are not unique and the owner renames things.

**A selected group CHILD does not appear in `Selection.ShapeRange`.** That reports the
GROUP. The child arrives separately, in `Selection.ChildShapeRange`, guarded by
`Selection.HasChildShapeRange`. Reading only ShapeRange highlights the group row whenever
anybody clicks into a group -- the wrong row, and it looks like a bug in the pane.

- `GroupItems.Item(n).Select(true)` is how a child is selected from code: ShapeRange becomes
  the group and ChildShapeRange becomes the child.
- `GroupItems.Range(new object[]{1,3}).Select(true)` selects several children at once.
- **Extending a selection ACROSS a group boundary fails**: selecting the group and then a
  child with `Replace:=false` answers `Shape.Select : Invalid request. To select a shape,
  its view must be active.` So shift and ctrl have to stay inside one container.

**`Locked` blocks the EDIT, not the click.** A locked shape still selects fine; moving it
answers `The specified value is out of range.` (An earlier note here had this backwards.)

**Hiding a shape DESELECTS it.** `Visible = 0` on the selection empties the selection there
and then, so a bulk visibility button can never be a toggle -- press it twice and the second
press has nothing to act on. The pane offers Hide-the-selection plus a separate Show-all,
which is also what PowerPoint does.

**A hidden shape still enumerates** -- it is in `Shapes` and readable -- it simply cannot be
selected.

**One `ZOrder` step really does move a shape past exactly one sibling**, even when that
sibling is a group occupying several z slots. There is no settable `ZOrderPosition`, so
reordering is a loop of `ZOrder(msoBringForward)` / `ZOrder(msoSendBackward)`. Verified by
dragging a row down two places and reading the slide's shape order back.

## A DRAG THAT STARTS ON A LOCKED SHAPE IS EATEN BY IT

Measured on a slide with a locked rectangle covering the whole of it and three small
shapes on top:

| | drag starting on the big shape |
|---|---|
| unlocked | selects it AND MOVES it -- `BIG@499,205` from `0,0` |
| locked | **selects it and refuses to move it** -- `BIG@0,0`, selection `[BIG]` |

So `Locked` blocks the edit, not the click, and the click is the part that matters here:
the shape still takes the mouse down, so the rubber band never starts. A slide with a
locked background has no reachable empty canvas at all.

**`ObjectsSelect` IS NOT A FIX, and it is worth knowing before writing a rival.** There is
a real command -- "Select Objects: select objects including ink, shapes, and text areas"
-- but `GetPressedMso("ObjectsSelect")` answers **True before anything is executed**. It
is the ordinary arrow pointer, not a mode. Executing it changed nothing and the drag still
took the locked shape.

**PowerPoint's marquee rule is full enclosure**, and a box enclosing nothing clears the
selection. Both are worth matching rather than improving on.

**A box selection must SKIP locked shapes**, and not for tidiness: a `ShapeRange`
containing a locked shape cannot be moved, so a selection that includes the locked
background throws on the first nudge. Hidden shapes are skipped too -- a hidden shape
enumerates but cannot be selected.

**A hit test needs the ROTATED bounding box.** `Left`/`Top`/`Width`/`Height` describe the
shape unrotated, so a rotated shape's real extent is wider and shorter than those four
numbers say. Testing the unrotated box refuses a shape plainly inside the rectangle, and
takes one that pokes out of it.

## A SHADED MARQUEE NEEDS THREE WINDOWS, BECAUSE OPACITY IS A PROPERTY OF A WHOLE FORM

A window that is hit-tested has to be opaque enough to be a window -- 2% is the floor, and
a fully transparent layered window is not reliably hit-tested. `Opacity` applies to the
WHOLE form, so anything painted on the capture window is 2% visible too, which is to say
invisible. `TransparencyKey` does not rescue it either: a keyed-out region stops being
hit-tested, which is the one thing the window exists for.

So the capture window shows nothing, and the marquee is drawn by windows of its own,
`WS_EX_TRANSPARENT` so the mouse falls through them to the capture window underneath.

**It takes TWO of those, not one, as soon as the marquee is shaded.** A single window
cannot hold a 28% fill and a solid edge, because the edge would be 28% too -- which is the
faint single line this replaced. Per-pixel alpha through `UpdateLayeredWindow` could do it
in one window, at the cost of painting the bitmap by hand.

**Shape them so they do not overlap**: the fill window to the INTERIOR, the border window
to the RING. Nothing is drawn twice, neither tints the other, and their z-order stops
mattering -- worth having, because both are topmost and the order of topmost windows is not
something to depend on.

Pick a mid-toned fill. A light gray vanishes on a white slide and a dark one vanishes on
the canvas, so the shade has to sit between the two and lean on opacity rather than color.

## A SWALLOWED BARE KEY CAN BE GIVEN BACK IF NOTHING CAME OF IT

The pan swallows its spacebar unconditionally and loses it, which is affordable because a
space is not how anybody starts a word. Any other character is. So the box select replays
the key with `keybd_event` when the hold ends with no drag -- a tap types exactly what it
used to, and only a hold-and-drag costs anything.

`keybd_event` is asynchronous, so the claim must stay down for a moment afterwards.
Re-claiming on the next 40ms tick was close enough to the post to swallow the replay.

**REPLAY THE VIRTUAL KEY, NOT THE CHARACTER.** Sending the same VK and letting the real
keyboard state decide what it means keeps a backtick a backtick and a tilde a tilde,
with no need to know or synthesise Shift. Measured both ways round.

**A SHIFTED CHARACTER NEEDS THE HOTKEY REGISTERED TWICE.** `~` is Shift+backtick, and
`RegisterHotKey` with no modifiers does not fire while Shift is held -- so a gesture named
after the shifted character fails for anyone who reaches for it with Shift down, and works
for everyone who does not. Register the bare key AND the Shift variant, and keep Shift out
of the list of modifiers that stand the key down. (Ctrl and Alt stay in it.)

## BUILD THE OVERLAY WINDOWS BEFORE THE GESTURE, NOT ON THE FIRST ONE

**The first box select of every session was lost, and it did not fail quietly.**

Creating a Form and showing it costs long enough that a press and the start of a drag
can both happen first. The overlay armed, the mouse-down went to PowerPoint instead of
to the overlay, the hold therefore ended with no drag at all -- and the key was replayed
as a tap, typing a backtick into whatever was selected and leaving the caret in text,
which then refused the NEXT gesture as well. One slow window, two failed gestures and a
stray character in the deck.

The trace is unmistakable once it is switched on, and meaningless without it:

```
13:43:20  box: ~ was already down on arrival
13:43:20  box: armed over {X=3832,...}
13:43:22  box: ~ tapped, not dragged -- replaying it
13:43:23  box: not box selecting -- the caret is in text -- handing ~ back
```

Armed, then two seconds later "not dragged", with nothing between them.

- **Every gesture after the first worked**, which is what makes this the kind of defect
  that survives being used and being liked. It was found by a six-step test, not by
  using the feature.
- The fix is to create the windows and force their handles on the first timer tick that
  finds PowerPoint in front -- long before anybody reaches for the key.
- **A lazily created window is a latency bug wherever the gesture is timed by a human.**
  Anything that must be ready the instant a key goes down has to exist already.

**Switch the trace on before theorising.** Three of six boxes failed in a pattern that
looked like the modifier was at fault -- one Ctrl box worked, another did not -- and the
real cause had nothing to do with modifiers. Two guesses were wrong before the log said
what actually happened.

## A KEYLESS GESTURE WOULD MEAN REIMPLEMENTING POWERPOINT'S HIT TESTING

Worth writing down because it looks easy. To rubber-band without a held key, an add-in has
to own EVERY mouse-down on the canvas and decide, before PowerPoint sees it, whether to
pass it through.

- Shape outlines are not bounding boxes. The corner of a circle's box is empty canvas.
- **The RESIZE AND ROTATE HANDLES SIT OUTSIDE A SHAPE'S BOUNDS**, so a drag beginning on
  one reads as empty canvas and would rubber-band instead of resizing. That alone settles
  it.
- Text carets, connectors, tables, charts, SmartArt and ink each have their own rules.
- Passing a click through means hiding the overlay and re-synthesising the press, which
  costs latency and breaks double-click and drag thresholds.
- Any bug in the middle of that leaves PowerPoint unclickable.

The held key is not a compromise; it is what keeps the add-in out of the way.

## POWERPOINT STARTED FROM A SCRIPT COMES UP MINIMIZED

This cost two probe runs that looked like a sandbox problem and were not.
`PointsToScreenPixelsX(0)` answered **-31675**, every synthetic click landed nowhere, and
every test reported "nothing happened" -- which is indistinguishable from the feature
being broken.

- `IsIconic` was True and `GetWindowRect` read **-32000,-32000**, which is where Windows
  parks a minimized window.
- **`DocumentWindow.WindowState = ppWindowMaximized` does not fix it.** That is the
  DOCUMENT window inside the frame. `ShowWindow` on the FRAME is what restores it.
- `New-Object -ComObject PowerPoint.Application` then `$app.Visible = $true` fails with
  "Cannot convert True to MsoTriState". It wants **-1**.
- **Check the readback before trusting a probe**: one line printing where slide 0,0 landed
  turned a confusing result into an obvious one.

**Dragging from outside the slide at high zoom lands in the THUMBNAIL STRIP**, and
dragging a thumbnail onto the slide inserts a Slide Zoom. A test doing that reports a
selection of `[Slide Zoom 6]` and looks like a bug in whatever was being tested. Zoom out
first if a test needs canvas around the slide.

## A PASTE IS OFFSET BY EXACTLY 12,12 -- BUT ONLY WHEN A TWIN IS ALREADY THERE

Measured on a shape at 150,90:

| | where it lands |
|---|---|
| paste onto the SAME slide | **162,102** -- offset 12,12 |
| paste onto another slide with nothing like it | **150,90** -- already in place |
| paste a SECOND copy onto that slide | 162,102 -- offset 12,12 |
| `Shape.Duplicate()` | 162,102 -- offset 12,12 |

So PowerPoint is not "always offsetting a paste": it offsets when the target slide
already holds the thing being pasted. Cross-slide paste into an empty slide needs no
help at all, which is half the problem gone before any code is written.

- **`Shapes.Paste()` RETURNS the pasted ShapeRange**, so there is no hunting for what
  just appeared.
- **The NAME survives the paste.** A shape called ORIGINAL pastes as ORIGINAL, giving a
  slide with two shapes of that name -- which is what makes the source findable, and
  also why a name is not a unique key on a slide.
- Matching the twin on name AND size, then snapping the pasted shape onto it, puts the
  copy exactly where the original is without depending on the 12,12 constant being
  stable across builds or units.

**THE OFFSET ACCUMULATES.** Pasting the same thing three times running gives **12,12
then 24,24 then 36,36** — each paste steps a further nudge from the last, and it keeps
counting even after the earlier copies have been moved back. So subtracting 12 once is
not the fix: look for a twin sitting up-left on the diagonal by a WHOLE NUMBER of
12-point nudges.

**A FULL-SCREEN VIDEO SHOWS IT WHERE A RECTANGLE DOES NOT.** The owner reported a paste
shifting across slides; a rectangle pasted onto an empty slide does not shift, which
read as the report being wrong. It was not: his slides 2 and 3 BOTH held a video of the
same name at 0,0, so the target slide had a twin and PowerPoint offset exactly as the
rule says. Reproduced on his deck at 12,12. **"It only happens sometimes" meant "it
happens when the target slide already holds it" — believe the report and find the
condition.**

**`Ctrl+Alt+V` IS TAKEN: it opens Paste Special.** Verified by sending the keystroke with
PowerPoint genuinely frontmost and reading the window that appeared — class `NUIDialog`,
title "Paste Special". Note the trap: a check written for the classic `#32770` dialog
class reports nothing happened, because Office dialogs are not `#32770`. **Read the
window TITLE as well as the class.**

**USE `Application.Activate()` TO BRING POWERPOINT FORWARD, NOT A CLICK.**
`SetForegroundWindow` alone silently failed and the keystroke went to whatever was in
front — the measurement looked clean and was about another application entirely. A
throwaway click on the title bar is the obvious workaround and it is still a gamble: it
landed on a stray topmost WinForms window instead, and the test aborted. The COM call has
neither problem.

**Check `GetForegroundWindow` is what you expect BEFORE sending any keystroke, and abort
if it is not.** That one guard caught both failures; without it each would have been
recorded as a measurement of PowerPoint.

**`Ctrl+Shift+Alt+V` IS FREE** and is what PowerPaste uses. `RegisterHotKey` accepted it,
and the add-in logs `could not claim ...` when a combination is refused — so a silent
log there is evidence, not an assumption.

## DISTRIBUTE EQUALISES THE GAPS BETWEEN SHAPES AND IGNORES THE PADDING

`ShapeRange.Distribute` pins the two END shapes where they are and spaces everything
between them. Measured on four boxes at 120, 250, 400 and 640: afterwards they sat at
120, **270**, **470**, 640 — the ends untouched.

That is the right answer when the shapes are all there is, and the wrong one when they
sit inside something. A row of boxes in a panel has two more gaps that matter — the
panel's left and right padding — and Distribute cannot see them, so the result is evenly
spaced boxes with uneven margins, which reads as crooked.

**PowerSpace** therefore does the arithmetic itself when exactly one selected shape
CONTAINS all the others: `gap = (containerSpan - sum(shapeSpans)) / (count + 1)`, laying
them out in their existing order. Measured on a 700-wide panel holding boxes of 60, 110,
80 and 140: every gap, both paddings included, came out at **62**.

- **Recognize the boundary, do not ask for it.** No extra button, no modifier, no mode —
  a container is a thing you can see, and it is already in the selection.
- **Two containers, or none, falls through to PowerPoint's Distribute.** Two happens when
  two shapes are the same size and stacked; neither case has an answer worth guessing at,
  and silently picking one would be worse than the old behavior.
- Tolerance of 0.05pt on the containment test, so a shape drawn flush to an edge still
  counts.

## TEXT BECOMES VECTOR OUTLINES WITH **SUBTRACT**, NOT FRAGMENT

Measured against all five merge verbs on one text box reading "Bog" at 96pt Arial, with
a helper rectangle to merge against:

| verb | helper clear of the text | result |
|---|---|---|
| **Subtract** | yes | **one freeform, 215 nodes, 157x89** — the text's own bounds. Helper consumed. |
| Subtract | no, across the text | one freeform of **128 nodes** — the helper ate part of the letters |
| Union | yes | one freeform of **626x312** — the helper's area is welded into the bounds |
| Combine | yes | same as Union |
| Fragment | yes | **eight shapes** — one per letter piece plus the helper |

- **Fragment is the by-hand method and it is the wrong verb.** It is what produces the
  counters-to-delete and the leftover helper that make this a chore.
- **The counters come out as real holes.** Verified by putting a bright shape behind the
  result: the background shows through both bowls of the B, the o and the loop of the g,
  with nothing deleted by hand.
- **PARK THE HELPER OFF THE SLIDE.** Anywhere it can touch the glyphs, Subtract cuts
  them, and the damage looks like a font problem rather than a geometry one.

**THE MERGE DOES NOT KEEP THE ORIGINAL'S NAME.** A text box named `TEXT` came back as
`TextBox 3`: the result is a NEW shape. Looking it up afterwards by the name that went in
throws, which is a failure AFTER the destructive step -- the merge has happened and the
original is gone. Take the shape the merge leaves SELECTED, with a name-diff against the
slide as the fallback.

**The result is a merged freeform, not a group.** It reads as a single object in the
Selection pane, but `Ungroup` refuses it: *"This member can only be accessed for a
group."* So it cannot be taken apart again -- duplicate first if the words may be needed.

## Shape.Type DOES NOT TELL A RECTANGLE FROM AN OVAL

Both are **msoAutoShape (1)**. Everything drawn with the shape tools therefore
collapses to one generic glyph unless `AutoShapeType` is read as well, and that second
property only means anything when `Type` is msoAutoShape -- on a picture or a group it
answers **-2 (msoShapeMixed)** and tells you nothing.

Measured, on one slide:

| shape | `Type` | `AutoShapeType` |
|---|---|---|
| rectangle | 1 | 1 |
| rounded rectangle | 1 | **5** |
| oval | 1 | **9** |
| triangle | 1 | 7 |
| line | 9 | -2 |
| text box | **17** | **1** |
| freeform | **5** | 138 |
| group | 6 | -2 |

- **A TEXT BOX REPORTS AutoShapeType 1**, the same as a rectangle. So `Type` has to be
  tested FIRST and `AutoShapeType` consulted only when it is msoAutoShape, or every text
  box on the slide turns into a rectangle.
- **THERE ARE TWO FIVES AND THEY ARE DIFFERENT ENUMERATIONS.** `msoFreeform` is SHAPE
  type 5; `msoShapeRoundedRectangle` is AUTO-shape type 5. They sit one line apart in
  any switch that handles both.
- `msoFreeform` had been mapped to the same glyph as a line, so a freeform and a straight
  connector were identical rows -- worse than generic, because the list asserted they
  were the same thing.
- Read `AutoShapeType` ONLY for auto shapes. It is one COM call per row, and the list
  rebuilds for every shape on the slide each time the selection changes.

**Name only the few worth naming.** There are 180-odd auto shapes; a glyph for each is a
list nobody can read. Four are worth it -- line, oval, rounded rectangle, freeform -- and
they are deliberately the four the Shapes section can draw. What the pane offers, the
list identifies.

## AN ICON RADIUS THAT IS FIXED IN PIXELS BREAKS AT THE OTHER SIZE IT IS DRAWN AT

The rounded-rectangle glyph used a corner radius of 4px. That is right in the 26px
Shapes strip and **wrong in the 20px Selection pane row**, where the drawing box is
12x8: corners of 4 consume the entire height, so it came out a stadium and was
indistinguishable from the oval one row below it. The fix is a radius proportional to
the box, floored so it never vanishes.

The general version: **a glyph drawn at more than one size cannot carry absolute
measurements.** It was only caught by zooming into a screenshot of the real pane --
at 1:1 the two rows look merely similar, and "similar" is exactly what an icon must
not be.

## A pane that rebuilds its model invalidates everything it remembered

The Selection pane rebuilds its whole node tree whenever the selection changes. A
shift-click anchor held as a NODE was therefore always a different object from the
same-named node in the list now, so `anchor.Parent == node.Parent` was false, the shift
branch never ran, and shift-click behaved exactly like an ordinary click -- indistinguishable
from the feature never having been written. Anchors, parents and anything else held across a
refresh must be held as a VALUE, here `ZOrderPosition`.

## Office docks each new right-hand pane CLOSER TO THE SLIDE

Two right-docked custom task panes appear in the reverse of creation order: the one created
first ends up furthest from the slide. So the pane you want on the outside is the one to ask
for first. Nothing in `CreateCTP` or `_CustomTaskPane` controls this.

## A synthetic click lands on the window BEFORE it lands on the control

When PowerPoint is not already in front, the first `mouse_event` click activates the window
and never reaches the task pane, so the first step of an automated test silently does
nothing and every step after it is measured in the wrong state. `SetForegroundWindow` first,
or spend one throwaway click.

## A SHAPE THAT STICKS TO THE CURSOR IS THE ADD-IN READING THE OBJECT MODEL MID-CLICK

Reported 2026-11-30: on a fresh PowerPoint, the first single click on an existing shape left
it stuck to the cursor, following the mouse with no button held. Not a drag -- a click, then
a move. Always on the first click of a session, about half the time afterwards.

**The mechanism.** PowerPoint arms a shape drag on the mouse DOWN, finishes it on the UP,
and holds the mouse capture in between. `WindowSelectionChange` fires on the DOWN, so an
add-in handling that event runs INSIDE PowerPoint's click handling with the button still
held -- and reading the object model from there costs PowerPoint the capture. It never sees
the UP, so it goes on dragging.

**Why the first click always and later ones sometimes.** The event fires on every click that
changes the selection, but the FIRST read of a session is by far the slowest it will ever be:
nothing is JIT-compiled, no shape has been read, and all three panes build their rows from
scratch. Later reads are milliseconds and often return early on an unchanged signature, so
the window in which the capture can be lost is much smaller. One cause, both frequencies.

**The fix is one rule in four places**: the add-in does not touch PowerPoint while a mouse
button is held (`Panes/Mouse.cs`). The selection-change refresh skips, each pane's 300ms poll
skips a tick, and pane docking waits on a 120ms settle timer. Nothing is lost -- the object
model does not report a half-finished drag anyway, and each pane polls, so the read lands
within 300ms of the button coming up.

- **`GetAsyncKeyState`, not `Control.MouseButtons`.** WinForms answers for messages THIS
  process has seen, and the click in question belongs to PowerPoint's window. Ask the OS.
- **The settle timer is separate from the retry timer on purpose.** The retry budget is
  twenty attempts for a window that is not ready yet; somebody holding the button down for
  ten seconds would otherwise spend the lot and give up for good.

**AND THE FIRST DIAGNOSIS WAS WRONG IN ITS SPECIFICS, WHICH THE LOG CAUGHT.** The leading
suspect was a window RESIZE, not a read: the add-in log shows the panes being docked **3 to
6 seconds after every cold start** (measured across 13 launches -- PowerPoint hands over the
pane factory before it has a usable document window, so the first attempt fails and a
one-second retry carries it), which is exactly where a first click lands, and docking a pane
resizes the document window. Plausible, specific, and **not what was happening**: the fix
went in with all three guards, the symptom stopped, and the pane-docking guard had **never
once fired** -- zero occurrences in the log across two clean sessions.

- **A fix that works is not a diagnosis.** Three guards went in together and only one could
  have earned it. Had the log not named them apart, the wrong cause would have been written
  down as settled -- the same shape as the Reading View correction.
- **So each guard now names itself** (`Mouse.Busy("...")`), reported once per session. The
  first version logged only the docking case, which is why the question needed asking twice.
- The 3-to-6-second docking measurement still stands and is still worth knowing. It is just
  not the cause of this.


## THERE IS NO SHAPE-INSERTED EVENT, so anything applied "on insert" needs a BASELINE

Checked against the Application event interface this add-in already sinks: there is no
`OnShapeAdd`, no equivalent on `Presentation`, and `WindowSelectionChange` says only that the
selection moved. **"Do X to every video as it is inserted" is therefore not subscribable** --
it has to be noticed by watching.

Watching is the easy half. The hard half is that the obvious state to keep -- which videos we
have already handled -- gives the WRONG answer in the case that matters most:

- Open an existing deck and every video in it is unhandled, so the first time one is clicked
  it gets muted and re-triggered. A finished deck already has deliberate volume and timing on
  its videos, so that is silent data loss dressed up as a feature.

So the first time a presentation is seen, every video already in it is recorded as KNOWN, and
only a video that appears afterwards counts as inserted. Three things fall out of that and all
three are load-bearing:

- **Key on `SlideID`, not `SlideIndex`.** An index moves when a slide is inserted above it,
  and Split at Bookmarks inserts a great many, so an index-keyed baseline makes every video
  after a split look brand new.
- **A baseline that threw part-way through must not be recorded as done**, or the slides it
  never reached contribute videos that read as inserted.
- **Baseline, then return.** Do not scan the active slide in the same pass. A video inserted
  during that half-second is then recorded as existing and left alone, which is the safe way
  to be wrong.

`FullName` is the presentation key, falling back to `Name`: an unsaved deck has no path, and a
presentation with no key at all would never be baselined -- so every video in it would read as
inserted, which is the one outcome to avoid.

## A VIDEO'S PAUSE IS IN AN `InteractiveSequence`, NOT THE MAIN SEQUENCE

**MEASURED 2026-12-01**, by inserting a real video into a windowless presentation through
COM and reading the slide's timeline back at three different moments.

```
inserted 'SCP_VPP_...' Id=2 Type=16 MediaType=3

=== immediately after AddMediaObject2 ===
MainSequence.Count = 0
InteractiveSequences.Count = 1
  seq[1][1] EffectType=84 Trigger=4 TriggerShape='SCP_VPP_...'
=== 1.5s later ===      ...identical
=== 7.5s later ===      ...identical
```

- `EffectType` **84** is the Pause; 83 is the Play. Both now in `Motion`.
- `Trigger` **4** is `msoAnimTriggerOnShapeClick`, and the trigger shape is the video
  itself -- the "Trigger: click on ..." group in the Animation Pane.
- **`MainSequence` is empty the whole time.** There is no Play there either until
  something puts one there.
- Deleting the Pause removes the empty sequence with it (`InteractiveSequences.Count`
  went 1 to 0), and the saved file is then a clean `playFrom(0.0)` with no trigger group.

**WHY A CLICK-TRIGGERED PAUSE RUINS A FULL-SLIDE VIDEO.** The trigger is the video shape,
so on a video that fills the slide EVERY click is a click on it: the first click of the
build pauses the film instead of advancing. The owner's summary is the right one -- there
is no point pausing something you cannot resume in the same gesture.

### THE WRONG FIX THAT CAME FIRST, AND WHY THE EVIDENCE ALLOWED IT

On 2026-11-30 this same symptom was diagnosed from the owner's log as a RACE: the line
`set the inserted video ... to play after previous` carries an `and removed N effect(s)`
suffix only when something was deleted, the suffix was absent, and that was read as
"PowerPoint has not written the timeline yet". A ten-second settling window was built on
it. The owner tried it the same evening and the Pause was still there.

**The log entry was true and the conclusion was wrong.** Its absence proved only that
nothing had been removed from `MainSequence`; "not there yet" and "not there at all" fit
that equally well, and the second one was the case. The window spent ten seconds
re-reading an empty list.

Three things worth keeping from it:

- **A fact that rules something out does not choose between what is left.** One reading
  was picked because it was the one already in mind -- that a shape-inserted event has to
  be approximated by watching -- and the other was never written down to be compared
  against it.
- **The measurement took five minutes and should have come first.** It needed one video
  file, one windowless presentation and one loop. Where a question can be settled by
  asking PowerPoint, a log is evidence about a past run, not a substitute for asking.
- **A mechanism that cannot work is worse than none**, because it looks like a defense.
  The window is gone rather than kept "just in case".

**WRITE ZERO DOWN AS ZERO.** The suffix that only appeared when it was non-zero is what
made silence ambiguous. The line now always says how many of each kind were removed.

## WHICH `EffectType` IS ENTRANCE, EMPHASIS, EXIT OR A MOTION PATH

**MEASURED 2026-12-01.** Effects were added by id to a windowless presentation, the file
was saved, and `presetClass` was read out of the saved XML for each one in document order.

| `EffectType` | `presetClass` |
|---|---|
| 1-53, except 52 | `entr` |
| **52** | `emph` |
| 54-82 | `emph` |
| 83, 84, 85 | media: Play, Pause, Stop |
| 86 and up | `path` |

- **EXIT IS NOT AN ID.** It is `Effect.Exit` set on an entrance id -- measured 2026-11-30,
  identical `presetID`, `presetClass` `exit`. So the flag has to be asked first, before any
  range check.
- **52 IS A REAL OUTLIER.** It sits in the middle of the entrance block and writes
  `presetID="36" presetClass="emph"`. A range check written from the SHAPE of this table
  rather than from the table itself gets exactly one effect wrong, silently and for ever,
  and nobody can say afterwards which effect 52 is. It is in `Motion.ClassOf` as a named
  special case for that reason.
- `presetID` is NOT `EffectType` above 31 -- 39 writes 42, 42 writes 47, 52 writes 36. The
  two are different numbering schemes that happen to agree at the bottom.
- 85 was refused on an ordinary shape, which is consistent with it being media: the gallery
  shows exactly three media effects, Play, Pause and Stop.

**The probe attached to the owner's RUNNING PowerPoint and never called `Quit`.** A
windowless `Presentations.Add(0)` is invisible to anything reading `ActiveWindow`, which is
all these panes ever read, so it disturbs nothing -- but `Quit` on an attached instance
closes the owner's session and whatever is unsaved in it. **Attach, measure, `Close` the
presentation, release. Never `Quit` an instance you did not start.**

## AN ADD-IN'S CHANGES JOIN WHATEVER UNDO ENTRY IS ALREADY OPEN

PowerPoint keeps one undo entry open and folds what happens next into it until something
marks a new one. A user action marks one. **An add-in writing through the object model does
not**, so its changes are merged into whichever entry was open -- usually the user's own
last action -- and a single Ctrl+Z then undoes a mixture of both in one step.

The symptom is not "undo does nothing", which is why it is easy to misread. What the owner
saw on 2026-12-01 was undo doing something confidently WRONG: add two animations, delete
one, press Ctrl+Z, and the remaining animation disappears -- because Ctrl+Z was undoing the
add, not the delete.

- **`Application.StartNewUndoEntry()` marks the boundary.** Present on this build,
  confirmed by inspecting the running instance. `Application.UndoRecord` -- Word's grouping
  API -- does NOT exist in PowerPoint; neither does an `Undo` method.
- Call it once immediately before the first write of an operation, never between writes
  that belong together, or one gesture becomes several presses of Ctrl+Z.
- **Do not try to measure undo from COM on a session you did not start.**
  `CommandBars.ExecuteMso("Undo")` acts on the ACTIVE window, which belongs to whoever is
  using PowerPoint -- probing with it would undo their work.

## READING VIEW IS A SLIDE SHOW IN A WINDOW

`SlideShowWindows.Count > 0` is true throughout a reading view, and `SlideShowBegin` /
`SlideShowEnd` both fire for it. So the event an add-in already has for a presentation is
the one to hang reading-view behavior on; there is no separate view-changed event and no
need to test `ViewType`.

**Office hides its own task panes for a reading view and leaves a custom one alone.** A
CustomTaskPane is not hidden by anything -- it sits beside the presentation being read
until the add-in hides it.

## THE ANIMATION PANE'S PLAY BUTTONS ARE NOT REACHABLE AS `idMso`

Measured 2026-12-01 with `CommandBars.GetEnabledMso`, which throws for an id that does not
exist rather than answering false:

| id | |
|---|---|
| `AnimationPreview` | exists (Animations > Preview; plays the whole slide) |
| `AnimationCustom` | exists (this is the Animation Pane toggle) |
| `AnimationPlayAll` | **does not exist** |
| `AnimationPlayFrom` | **does not exist** |
| `AnimationPlaySelected` | **does not exist** |
| `AnimationPane` | **does not exist** -- the pane's id is `AnimationCustom` |

So "play from this animation" and "play just these" cannot be offered by an add-in at all,
however obviously they belong on a pane that lists animations. PowerAnimate has one Play
button and it previews the slide.

**`GetEnabledMso` answering False is not the same as the id being wrong**, and the
difference matters: in a WINDOWLESS presentation `AnimationPreview` reports False because
there is nothing to play it in. Probe for existence by whether the call THROWS, and ignore
the boolean.

## AN EXIT ANIMATION IS THE SAME EFFECT ID WITH `Effect.Exit` SET

Measured 2026-11-30 against a live PowerPoint and then confirmed in the saved file, which
is the only way this project accepts an animation constant.

Six entrance effects and the same six with `Effect.Exit = msoTrue`:

| Read back | Entrance | Exit |
|---|---|---|
| `EffectType` | 1, 2, 10, 22, 39, 42 | **identical** |
| `Effect.Exit` | 0 | -1 |
| OOXML `presetID` | 1, 2, 10, 22, 42, 47 | **identical** |
| OOXML `presetClass` | `entr` | `exit` |

- **There are no exit-specific `MsoAnimEffect` numbers to find.** A pane offering entrances
  and exits needs one flag, not a second table of constants -- which matters here because
  ids above 31 cannot be reasoned about at all (39 writes presetID 42, 42 writes 47).
- **`Effect.DisplayName` is the SHAPE's name, not the effect's.** It answered
  "Rectangle 1" .. "Rectangle 12". It cannot be used to label an effect, which is a pity:
  it would otherwise have named the hundred-odd presets this pane has no drawing for.
- The probe ran against a windowless `Presentations.Add(0)` in its own PowerPoint instance
  and closed without saving anything of the owner's. That is the cheap, safe shape for any
  future measurement of this kind.

## CLICKING A ROW IN THE ANIMATION PANE SELECTS THE SLIDE, NOT THE SHAPE

Measured 2026-11-30, and it answers an open question rather than a guess: the Animations
section of PowerMove grayed itself out whenever the owner clicked an animation in
PowerPoint's own Animation Pane, and there were several plausible causes.

A diagnostic logging one line per distinct selection answer recorded
`selection: Selection.Type 1, so no shape` -- `ppSelectionSlides`. So the shape really is
gone from the object model, and a pane whose section needs one selected shape is correct to
hide. **There is no API for the Animation Pane's selected effect**, so nothing can be read
across from it either.

**The fix, if one is wanted, is to make the section STICKY** -- keep editing the last shape
while the selection is slide-only -- and that is a judgement call, not an obvious
improvement: clicking empty canvas also leaves a slide-only selection, and a pane that goes
on showing a shape nobody has selected is its own kind of wrong.

**PowerPoint's own default for an inserted video is a PAIR of effects**, Play on click and
Pause on click, and the Pause is what makes an autoplaying video stop dead at the first click
of the build. Removing it by matching `msoAnimEffectMediaPause` would mean writing a constant
that has NOT been measured on this build, and this project has already watched a guessed
animation constant be accepted and silently do something else (trigger types 6-10 all become
1). Deleting every effect on the shape that is not the Play is both measurable and correct for
whatever pair a future build ships. It is only safe because it runs once, within half a second
of insertion, before the shape can carry anything deliberate.

## A BUILT-IN TASK PANE CANNOT BE PLACED BY AN ADD-IN

The Animation Pane opens with `ExecuteMso("AnimationCustom")` -- the id read out of
`PowerPoint.officeUI`, not guessed -- and that is the whole of the available control. It is
**not** a `CustomTaskPane`: there is no object for it, so no `DockPosition`, no `Width`, and
nothing in the object model orders the right-hand dock. Where it lands among the panes already
open is PowerPoint's decision.

So "show it directly below our pane" is not implementable. The first substitute was to make
our own pane short -- fold the other sections away before opening it -- and **the owner had
that removed on 2026-11-30**, which is the more interesting half of this note: "no need to
collapse the other sections if we can't dock the Animation Pane under the PowerMove pane
since there's no vertical space that needs to be conserved."

**A consolation for an impossible feature is not automatically worth having.** The folding
only made sense as a way of approximating the arrangement that could not be built; once
Office is placing its pane wherever it likes, closing three sections buys nothing and costs
the user the state they left the pane in. **Say which half was arranged and which was
Office's**, in the tooltip as well as here -- a feature that claims to have positioned
something it did not will be reported as broken the first time Office puts it somewhere
else.

## A DOUBLE DASH IN A RIBBON XML COMMENT COSTS THE WHOLE TAB

XML forbids `--` inside a comment. This project writes `--` as an em dash in every other file,
so a reworked `ribbon.xml` picked up four of them and would not parse.

**The build does not catch it.** `ribbon.xml` is an `EmbeddedResource`, so malformed XML
compiles with zero warnings, ships, and fails inside PowerPoint -- where the symptom is the
PowerPanes tab simply not being there, the same symptom as a bad `idMso` and as a dozen other
things. Dashes inside an attribute VALUE are fine; only comments are affected.

Two checks, both a second long, after any edit to that file:

- parse it (`xml.etree.ElementTree.parse`), and
- cross-check that every `onAction` and `getPressed` name still has a public method on
  `Connect`. A callback Office cannot find does not raise anything the owner will see; the
  control just does nothing.

## Transitions and animations, measured 2026-11-27

### The object model answers with NUMBERS, so the names have to come from the FILE

There is no call that says what transition 3849 is. The way to find out is to set one effect
per slide, save the deck as `.pptx`, and read the transition element out of the package --
OOXML names every one of them. The same trick names animations through
`presetID` / `presetClass` / `presetSubtype`.

A full scan of `EntryEffect` from 0 to 4400 found **154 distinct transitions**. Two things
fell out of it that no amount of reasoning would have produced:

- **The value you set is not always the value you get.** Setting 3844 reads back as **257**,
  which is Cut. There are two blocks -- a legacy one around 256-2820 and a modern one around
  3844-3956 -- and they overlap in meaning.
- **Wipe and Fade are not in the same block.** Fade is 3849, in the modern range; Wipe is
  **2817**, in the legacy one. Morph is **3954** and writes a `p159:` element, so it is a
  2015-and-later addition bolted onto the end, nowhere near the rest.

| Transition | Number | OOXML |
|---|---|---|
| None | 0 | *(no element)* |
| Fade | 3849 | `<p:fade/>` |
| Morph | 3954 | `<p159:morph option="byObject"/>` (3955 byWord, 3956 byChar) |
| Push | 3852 d, **3853 (no dir)**, 3854 r, 3855 u | `<p:push dir="..."/>` |
| Wipe | **2817 (no dir)**, 2818 u, 2819 r, 2820 d | `<p:wipe dir="..."/>` |

### "From the left" and "traveling left" are OPPOSITES, and both appear

The OOXML `dir` attribute is the direction the PICTURE MOVES. PowerPoint's own Effect
Options menu names the same thing after the edge the new slide ARRIVES FROM. So
`<p:push dir="r"/>` -- 3854 -- is the one the ribbon calls **From Left**.

**Checked, not assumed**: slide set to 3854, Transitions tab, Effect Options opened, and
`From Left` was the ticked item. Worth the two minutes -- a wrong guess here makes every
direction button in the pane do the opposite of what it says, and it still looks like it
works.

### Animations: the enum and the preset id agree, and then they stop

`MsoAnimEffect` and the OOXML `presetID` are the SAME NUMBER for ids 1 to 31, and part
company after that: 39 writes presetID 42 and 42 writes presetID 47. An id above 31 cannot
be reasoned about at all.

| Animation | MsoAnimEffect | presetID |
|---|---|---|
| Appear | 1 | 1 |
| Fly In | 2 | 2 |
| Fade | 10 | 10 |
| Wipe | 22 | 22 |
| Float In (up) | **39** | 42, Ascend |
| Float In (down) | **42** | 47, Descend |

**FLOAT IN HAS ONLY TWO DIRECTIONS, and they are two different EFFECTS rather than one
effect with a direction.** There is no Float In from the left. A pane that offers four
buttons for it is offering two that cannot work.

`EffectParameters.Direction` maps to the subtype as a bit field -- the diagonals are sums --
which is what makes the set coherent: 3 = 1|2, 6 = 2|4, 9 = 1|8, 12 = 4|8 all came back as
real diagonals.

| Direction | subtype | Effect Options says |
|---|---|---|
| 1 | 1 | From Top |
| 2 | 2 | From Right |
| **3** | **4** | **From Bottom** -- PowerPoint's own default |
| 4 | 8 | From Left |

Directions 3 and 4 were read off the Effect Options menu the same way the transitions were.

### Only trigger types 1, 2 and 3 exist -- and a wrong one does NOT fail

`AddEffect`'s trigger argument accepts 1 (on click), 2 (with previous) and 3 (after
previous). **4 and 5 are rejected; 6 through 10 are accepted and silently become 1.** So a
guess at the constant for PowerPoint's "When Clicked On" does not raise -- it quietly sets
the wrong thing, which is why PowerMove's video Start dropdown offers three options and not
four, and says so in its tooltip.

### GetEnabledMso is the honest way to gray out a button that wraps a built-in command

`CommandBars.GetEnabledMso(id)` answers cleanly for a real id and raises
"Value does not fall within the expected range" for an invented one -- so it both validates
an id and reports whether PowerPoint would let the user press it right now. Of ten
candidate ids tried for the video Start setting, **nine were invented**; that ratio is the
argument for never writing one from memory.

Confirmed real on this build: `VideoBookmarkAdd`, `VideoBookmarkRemove`,
`VideoPosterFrameCurrent`, `VideoStartGallery`, `AnimationCustom`, `AnimationGallery`.

**A bookmark goes where the PLAYHEAD is, and the playhead is not in the object model.**
`MediaBookmarks.Add` takes a position in milliseconds that the add-in has no way to know, so
those buttons run PowerPoint's own command instead of inventing a position.


## Round three, measured 2026-11-26

### `Fill.GradientStyle` is READ-ONLY, and writing it fails silently

The gradient type buttons appeared to stick on Linear. They were not stuck:
every click wrote `fill.GradientStyle = <style>`, which does nothing whatever
and raises nothing, so the button lit up, the shape did not change, and the
next poll read the real style back and put the button where it had been.

The style can only be set by **re-creating the gradient**:
`fill.TwoColorGradient(style, 1)`. That throws away the existing stops and
replaces them with a default pair, so the stops have to be read first and
written back after -- otherwise changing a gradient from linear to radial also
silently discards its colors. Variant `1` is the only one every style accepts;
Path has no others.

### `GradientStops.Insert`: the index is not optional, and 0 is not "anywhere"

Measured 2026-12-24. Adding a stop had never worked. The log held 32 copies of "The index
into the specified collection is out of bounds", every one from `Insert(rgb, position,
transparency, 0)`.

| Call | Result |
|---|---|
| `Insert(..., 0)` | always throws |
| `Insert(..., -1)` | appended as the last item |
| `Insert(..., 1)` | becomes the first item |
| `Insert(..., 2)` | becomes item 2 |
| `Delete(i)` with two stops left | refused |

**ITEMS STAY IN THE ORDER THEY WERE INSERTED, NOT THE ORDER THEY SIT ON THE BAR.** Three stops
at 0, 1 and 0.5 are items 1, 2 and 3, and changing a `Position` did not reorder them. So a bar
that sorts its stops to draw them has to remember which ITEM each one is, or a color meant for
the middle stop lands on the right-hand one.

To replace a whole set: `TwoColorGradient`, append the real stops with `-1`, then delete items
2 and 1, which are the default pair. Changing the gradient's kind went through the same broken
`Insert`, so it had been losing any stops past the first two.

### Closing a task pane with its own X calls nothing

Measured 2026-12-24. There is no usable event for it through `ICTPFactory`, so an add-in's own
idea of which panes are open goes on saying "open". It surfaced as all four panes coming back
after every slide show. `PaneHost.Observe` looks instead.

### Command ids checked 2026-12-24

`ObjectsGroup`, `ObjectsUngroup`, `ObjectsRegroup`, `ThemeColorsGallery`,
`PictureBrightnessGallery`, `PictureContrastGallery` and `SlideBackgroundStylesGallery` exist.
`DarkMode`, `SwitchModernBackground`, `ViewSwitchBackground`, `ColorGrayscale`, `WeatherMoon` and
`BlackAndWhite` do not.

### The Office theme has no command and no object-model property

Read 2026-12-24 (Office LTSC 2024, 16.0.17932). `ApplicationOptionsDialog`
exists. `OfficeTheme`, `OfficeThemeGallery`, `ChangeOfficeTheme`, `OfficeThemeMenu`, `UITheme`,
`OfficeBackgroundGallery`, `ApplicationTheme`, `SwitchBackground`, `ModernBackground`,
`TabAccount` and `PlaceAccount` do not.

The setting is stored twice under `HKCU\Software\Microsoft\Office\16.0\Common`: as `UI Theme`,
and as `Data` for the signed-in account, in
`Roaming\Identities\<account>\Settings\1186\{00000000-0000-0000-0000-000000000000}`.

| `UI Theme` | Office Theme | |
|---|---|---|
| 0, and 7 in newer builds | Colorful | published, not checked here |
| 3 | Dark Gray | published, not checked here |
| 4 | Black | published, not checked here |
| 5 | White | published, not checked here |
| 6 | Use system setting | **seen here**, with Windows dark and PowerPoint black |

The add-in used to have 3 as White and 5 as Black, so its panes would have been dark in a white
Office. Published accounts agree that writing these values only counts after each app restarts,
and one reports Office overwriting `UI Theme` from the account's copy.

Changing it through the Options window is different: the other open Office apps change at once.
Seen by the owner, 2026-12-24.

### ONE wheel notch was moving every number by TWO

`DimField` and `SliderField` each handled `MouseWheel` on their own panel AND
on the text box inside it. A single-line `TextBox` has nothing to scroll, so
it does not consume `WM_MOUSEWHEEL` -- the default window procedure hands the
message to the parent, where the second handler ran and nudged the value
again.

The tell was Columns, whose step is 1 and which moved by 2. Everything else
was wrong by the same factor and nobody noticed, because 0.02 of a line and
2% of transparency both look like a reasonable step.

The fix is one line in each: the event argument is a `HandledMouseEventArgs`,
and setting `Handled = true` stops the forwarding. **Any control that listens
to the wheel on both a panel and its child text box has this bug.**

### `Effect.Exit` is read-only, so an exit animation cannot be recreated

The format painter can carry animation by reading each effect's `EffectType`,
`Timing.TriggerType`, `Duration`, `TriggerDelayTime` and `RepeatCount` and
calling `MainSequence.AddEffect` on the target. There is no `Clone`.

`AddEffect` always makes an ENTRANCE or emphasis effect. Whether an effect is
an exit one is `Effect.Exit`, which has no setter -- so an exit effect copied
this way would come back as an entrance, which is worse than not copying it.
They are skipped, and the tooltip says so.

### Curve, Freeform and Scribble have NO command id

Measured against this build by calling `CommandBars.GetEnabledMso`, which
throws "value does not fall within the expected range" for an id that does not
exist:

| works | throws |
|---|---|
| `ShapeOval`, `ShapeRectangle`, `ShapeRoundedRectangle` | `ShapeCurve`, `ShapeFreeform`, `ShapeScribble` |
| `ShapeStraightConnector`, `ShapeElbowConnector` | `ShapeLine`, `ShapeCurvedConnector` |
| `ObjectEditPoints`, `ShapesInsertGallery`, `ShapeArc` | `ShapeEditPoints`, `EditShapePoints` |
| `ShapesUnion` `ShapesCombine` `ShapesFragment` `ShapesIntersect` `ShapesSubtract` | `ShapesMergeShapes*` under every spelling |

About thirty further spellings were tried for Curve and Freeform and every one
throws. They exist only as ITEMS INSIDE the Shapes gallery, not as controls an
add-in can call, so those two buttons open `ShapesInsertGallery` and their
tooltips say why. **The line tool is `ShapeStraightConnector`, not
`ShapeLine`** -- which does not exist at all.

The merges go through `ShapeRange.MergeShapes(MsoMergeCmd)` rather than the
ribbon ids, because that takes the shapes directly and does not care which tab
is live. The ids are kept as a fallback.

### Panning the slide canvas: built and measured, 2026-11-27

Hold space, drag, and the slide moves one-for-one with the pointer. Measured:
a 140 x 90 pixel drag moves the view by 142 x 91, and a -160 x -100 drag by
-159 x -99. The slack is `PointsToScreenPixelsX` answering in whole pixels.

**OBSERVING THE SPACEBAR IS NOT ENOUGH, AND THAT COST THE FIRST BUILD.** It
watched the key with `GetAsyncKeyState` and installed no hook at all, on the
reasoning that PowerPoint ignores a space unless the caret is already in text.
That is WRONG. With a shape merely SELECTED, a space puts PowerPoint into
text-edit mode and types into the shape, and holding the key -- which is the
whole gesture -- auto-repeats. The owner got spaces poured into his objects
while the view did not move. The guard excluded `Selection.Type == 3` (already
editing) and never `== 2` (shape selected), which is the normal case.

**`WH_KEYBOARD_LL` DOES NOT WORK INSIDE POWERPOINT HERE. Do not spend another
evening on it.** `SetWindowsHookEx` returns a valid non-null handle, and the
callback is then NEVER CALLED. Measured with an unconditional `Log.Write` on
the first line of the procedure and three real keystrokes: zero invocations,
with the hook handle logged as installed in the same run. Tried with
`GetModuleHandle(null)` as the module and a thread id of 0.

**`RegisterHotKey` is the mechanism that works**, and it is the documented way
to take a key away from whatever would otherwise receive it.

- The hotkey is **claimed and released by the 40ms timer** as context changes,
  never held permanently: a bare space registered globally takes the key from
  every other application. It is held only while PowerPoint is frontmost, the
  pointer is over the slide area, the caret is not in text, and focus is not in
  one of our own boxes.
- **`MOD_NOREPEAT`** means one message per press. There is no key-up message at
  all, so release is noticed by polling `GetAsyncKeyState` -- and the hotkey
  stays claimed for the whole hold, which is what swallows the auto-repeat.
- `WM_HOTKEY` needs a window to land on. An add-in does not own the thread loop
  and cannot read it, so a `NativeWindow` parented to `HWND_MESSAGE` receives it.
- If something else already owns the space, registration fails. It is logged
  ONCE -- a timer retrying every 40ms would fill the log -- and panning is off.

**THE CANVAS IS MEASURED ON THE KEY PRESS, NOT ON THE TIMER.** Leaving it to
the timer put the three calibration scrolls in the middle of a drag that had
already started, so the drag origin captured before them no longer described
the view: a 140 x 90 drag came out as **1 x 144**. The key press is the quiet
moment -- nothing is moving yet.

### THERE ARE TWO RECTANGLES AND CONFUSING THEM COST THREE ROUNDS OF THIS BUG

This is the single most important thing on this page about panning.

**One is where the canvas is ON SCREEN.** It is the `mdiClass` window, and it
is good enough: the whole of Normal view -- thumbnail strip, rulers, slide,
notes -- lives inside that one window, so it is generous by a ruler and a
scrollbar and no more. **That is the overlay's rectangle.**

**The other is the viewport AS `ScrollIntoView` RECKONS IT**, and it can be
hundreds of pixels away from the first one. **That is the arithmetic's
rectangle, and nothing else.**

It is measured by scrolling to both corners and reading where slide (0,0)
lands:

1. `ScrollIntoView(slideWidth, slideHeight, 0, 0, msoFalse)` -- the far corner.
2. `ScrollIntoView(0, 0, 0, 0, msoFalse)` -- the origin.
3. A rectangle of the now-known size, back at the old position.

**But a scroll stops at the SCROLL LIMIT, and the limit is set by the outermost
CONTENT on the slide, not by the slide.** In a deck whose shapes all sit on the
canvas the two coincide, which is why this read as a screen rectangle for so
long and worked. Measured on a deck with shapes parked off the slide: scrolling
to the origin left slide y=0 at screen **794** while the canvas really began at
**200**. Using that as a screen rectangle put the invisible overlay over the
bottom third of the editing area -- the owner saw "a super faint shaded
rectangle", with the pan cursor only inside it and a plain arrow everywhere
else.

The canvas was pinned independently by scrolling a known amount and diffing two
screenshots row by row: the rows that move run 200..1088 and the columns
4162..5612, so the canvas is 1450x888 at 4162,200 while `ScrollIntoView`
reckons 1467x879 at 4165,**794**. **Same size, different place.** Size is the
half that matters, and it is the half both agree on.

**AN AXIS THAT DOES NOT OVERFLOW CANNOT BE MEASURED THIS WAY**, and there the
slide's own on-screen span is exactly right for the arithmetic: the slide fits,
so its span is no bigger than the viewport, so the rectangle can never trip the
no-op below -- and that axis cannot scroll anyway. (That same span was once used
for the OVERLAY, where it was badly wrong, because it is derived from the scroll
position and therefore moves every time the view does.)

### `ScrollIntoView` MOVES ONLY WHEN WHAT IT IS HANDED IS NOT ALREADY FULLY VISIBLE

Everything about the pan follows from this one sentence.

- A rectangle **the size of the viewport**, asked for one pixel to the left,
  pokes out by one pixel and scrolls by exactly one pixel. That is the pan.
- A rectangle **smaller than the viewport by k** can be shifted by up to k and
  still sit entirely inside it, so nothing happens: **a dead zone k wide.**
- A rectangle **larger than the viewport** pokes out on both sides at once, and
  PowerPoint mostly answers by doing nothing at all. Measured: asks of +-12,
  +-60 and +-150 pixels with a rectangle 300 wider than the viewport moved the
  view **zero** pixels.

So the measured SIZE has to be right, and it must not be rounded down.

**Clamping it into the window is what broke panning.** The build that treated
the measurement as a screen rectangle clamped its negative insets to zero and
then intersected the result with the window, cutting 1450x877 down to
1450x**322**. A 566-pixel dead zone, all of it on one side: the owner reported
"I can only pan backwards; not back down". With the clamp removed, asks of 4 to
300 pixels in both directions on both axes move the view by the requested
amount **to within 2 pixels**.

### A POINT LANDS ON WHICHEVER EDGE IT ARRIVES OVER, SO THE CORNERS MUST BE APPROACHED FROM THE FAR SIDE

This is the part that took three attempts, and it is the heart of the
measurement.

`ScrollIntoView` brings a point in by the shortest route, so **a point below
the viewport is brought up to the BOTTOM edge and a point above it down to the
TOP edge.** The slide's origin therefore lands flush on the top-left only if
the view is below and right of it when you ask, and the far corner lands flush
on the bottom-right only if the view is above and left.

Ask from the wrong side -- or from a position where the corner is already
visible, so nothing moves at all -- and the reading is simply wherever the view
happened to be.

**Settling does not fix this**, and believing it did cost a round. Settling
repeats only while the view MOVES, and it cannot tell "already at the limit"
from "already visible, so nothing moved". Measured across the owner's seven
slides, the SAME slide gave heights of **879, 664, 539 and 425** depending only
on where the view was beforehand, and every shortfall is a dead zone.

So the walk is four phases, not two:

1. Drive to the **top-left extreme** with a point far outside the slide.
2. Ask for the **far corner**; it arrives from above-left and lands flush
   bottom-right.
3. Drive to the **bottom-right extreme**, again with a far-outside point.
4. Ask for the **origin**; it arrives from below-right and lands flush
   top-left.

A point far outside the slide is the forcing move -- it can never already be
visible, so it always drives the view as far as the scroll range allows.
Measured after: **1467x879 on all seven slides**, at two zooms, with asks of 8,
60 and 250 pixels landing exactly in both directions on both axes. (At a zoom
where the slide barely overflows, a 250-pixel ask is legitimately clipped to
the real travel.)

**Bound the result by the window size.** The viewport is part of the slide-area
window and cannot be bigger than it, and a rectangle bigger than the viewport
is the one failure that kills panning outright rather than merely narrowing it.
Measured it never fires -- 1467x879 against a 1776x968 window -- which is the
point of a bound as opposed to a correction.

### SCROLLING ANSWERS TO THE ACTIVE PANE, AND IT THROWS WHEN THAT IS THE WRONG ONE

The whole of Normal view is one window, but `DocumentWindow` scrolling is about
the **active pane**. Click a thumbnail to change slides and the thumbnail strip
becomes the active pane -- and then:

- `PointsToScreenPixelsX(0)` raises `COMException` **"Illegal value"**
- `PointsToScreenPixelsY(0)` the same
- `ScrollIntoView(...)` the same

Not a wrong answer: a hard failure. So after switching slides from the strip,
holding the spacebar did nothing at all until the owner clicked once on the
slide. He reported exactly that, and clicking is precisely what the fix does
for him: find the pane whose `ViewType` is `ppViewSlide` (1) and `Activate()`
it. Measured: the measurement then succeeds **with no delay at all** between
`Activate()` and the first `PointsToScreenPixels` -- which matters, because an
add-in cannot sleep on its UI thread waiting for a pane to settle.

`window.ActivePane.ViewType` is the cheap test for whether it is needed. In
Normal view the three panes report 11 (thumbnails), 1 (slide) and 3 (notes).

**ACTIVATING THE SLIDE PANE COLLAPSES A MULTI-SLIDE SELECTION.** Measured:
three slides picked out in the strip become one. So this is skipped when
`Selection.Type` is `ppSelectionSlides` and `Selection.SlideRange.Count > 1` --
somebody with a run of slides selected is doing slide work, not panning, and
the key goes back to them untouched.

### A FEATURE THAT CANNOT WORK MUST NOT ARM

When the canvas could not be measured the pan used to show its overlay anyway,
on the reasoning that the timer would measure a moment later. The timer no
longer does, so the overlay appeared, the cursor changed to the pan cursor, and
dragging did nothing whatever. **Promising a pan that cannot happen is worse
than not arming**, and the pan cursor is a promise.

The swallowed spacebar is NOT replayed in that case. Replaying it with a shape
selected is what types a space into the shape, which is the bug the whole class
exists to prevent. One lost space beats that every time.

### THE MEASUREMENT IS PER SLIDE, NOT PER SESSION

The position half of that rectangle comes off the scroll limits, so it changes
with the outermost content on the CURRENT slide. Measured: the same window at
the same zoom gave a top of **226** on slide 1 and **794** on slide 5.

It also has to be redone on a zoom change, and the first build could never do
either -- `Arm()` called the measurement only `if (!_measured)`, so the zoom and
slide checks inside it never ran after the first press of a session. **A guard
on the CALL defeated the guard inside the callee.** Let the callee decide; it
returns after four cheap reads when nothing has changed.

### THE SEEK LOOP MUST CORRECT ITS LAST ASK, NOT REBUILD ONE FROM THE RECTANGLE

Recomputing the ask from the rectangle every pass puts the SAME error back in
every time. If the rectangle's edge is off by e the view lands e short, the next
pass asks for e more from the same wrong edge, and lands e short again -- three
passes, no progress. The drag then ends a fixed distance from the pointer, which
is seen as **the slide jumping once when the drag starts and then tracking
perfectly**.

Shifting the PREVIOUS ask by what is still missing cancels e whatever it was,
because the ask and the landing move together. Measured with the position
deliberately wrong by (-120, -570) and by (+200, +400), size still right: every
case converged to **zero** error within three passes, and with a correct
position pass one is exact. The rectangle therefore only has to be the right
SIZE; its position is a first guess that pays for itself by making one pass
enough.

**A scroll that happened IS the test for whether that axis can pan at all.**
Where neither axis overflows the whole slide is on screen, `ScrollIntoView` has
nowhere to go, and the pan does not arm -- so the space stays a space. **This is
the ordinary case at the zoom a fresh session opens at**: measured here, zoom
110 gives a 979-point-wide viewport for a 960-point slide, so it fits, and
nothing can pan until the zoom goes up.

**THE PAN LOOP MUST NOT UPDATE THE RECTANGLE FROM WHAT IT ASKED FOR.** It used
to infer the edge as `landed + asked-for`, which holds only when the requested
rectangle arrives flush against the viewport edge. A scroll that CLAMPS at the
edge of the slide moves less than it was asked for, so the inference is wrong --
and it then overwrote a measurement that was exactly right, silently, with no
way to tell a drifting rectangle from a correct one. Observed drifting by 41,39
pixels in one session. Correcting the ASK is right; correcting the RECTANGLE is
not, and the two are easy to confuse.

**A probe driving PowerPoint from outside must set its own DPI awareness** or
its `GetWindowRect` is in a different coordinate space from PowerPoint's
`PointsToScreenPixels`, and every comparison between them is quietly wrong.
`SetProcessDpiAwarenessContext(-4)` as the first line. On this machine all three
monitors are 96 DPI so it changed nothing, but that was luck and it cost an hour
of suspecting it.

**`Start = msoTrue` does not do what it says.** It is documented to put the
rectangle at the top-left; after `ScrollIntoView(0, 0, 10, 10, msoTrue)` a
second call at `(400, 200)` moved nothing whatever, which is minimum-scroll
behavior. Nothing here relies on it.

**`PointsToScreenPixelsX/Y` make it a closed loop rather than a guess.**
`PointsToScreenPixelsX(0)` is the screen pixel of slide x = 0 and the
difference over 100 points is the scale, so the view transform can be read back
exactly after every write. The position is DERIVED from the measurement each
pass rather than accumulated: a running total marches off into the distance the
moment the view reaches the edge of the slide and stops answering. Verified:
dragging 900 x 600 pixels against the edge clamps, and doing it again changes
nothing.

**THE MOUSE IS STILL NOT HOOKED.** The drag is taken by a near-invisible
`WS_EX_NOACTIVATE` window over the canvas. A `WH_MOUSE_LL` hook swallows the
mouse across the whole desktop if it goes wrong, and it cannot even set the
cursor, because `SetCursor` affects only the calling thread and the hook runs in
ours rather than in PowerPoint's. A window on top has neither problem.
Verified: the shape under the pointer did not move and nothing was selected.

**`Control.FromHandle(focus) != null` WAS TOO BROAD A GUARD.** It was meant to
stop a space typed into the font size box from panning, but it refused to arm
whenever focus sat ANYWHERE in a pane -- a plain button included -- so using the
pane and then reaching for the spacebar found the pan dead. Every editable
control here is a real `TextBox`, which makes `is TextBoxBase` the exact test.
Note `GetFocus` is useless here: it answers for the CALLING thread, so the
focused window comes from `GetGUIThreadInfo(0, ...)`.

**A normal condition must not be logged as an error.** "There is no currently
active document window" is what `ActiveWindow` says when no presentation is
open, and logging it filled the log with a stack trace every time somebody
pressed a key at the start screen.

**The release is not throttled.** Each scroll repaints the slide, so steps
during a drag are capped at one every 25ms -- which means the last step before
the button comes up is whichever happened to fall inside the window, and the
view settled a few pixels from the pointer. The mouse-up carries its own final
position and pans once more without the throttle.
