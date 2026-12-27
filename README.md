<p align="center">
  <picture>
    <source media="(prefers-color-scheme: dark)" srcset="docs/brand/powerpanes-logo-for-dark.png">
    <img src="docs/brand/powerpanes-logo.png" alt="PowerPanes" width="480">
  </picture>
</p>

<p align="center"><b>A free PowerPoint add-in that does the fiddly jobs presenters repeat every day.</b><br>
Four docked panes, one ribbon tab, and nothing to configure.</p>

<p align="center">
  <a href="https://jordantadic.com/powerpanes/"><b>▶ See every feature in action</b></a>
</p>

---

PowerPanes adds four panes that dock beside your slide and follow whatever you select:
**PowerProperties** for size, position, fill, line, and text; **PowerLayers** for every object
on the slide; **PowerMove** for transitions, roadmaps, and video; and **PowerPlay** for
animations. Requires PowerPoint for Windows (desktop). Mac is not supported.

## What it does

### 🆕 New: PowerPoint has nothing like it

- **PowerPan**: Hold the space bar and drag to move around the slide.
- **Split at Bookmarks**: Turns one long video into one slide per chapter, cut at its
  bookmarks. Each slide plays its own piece, then stops, with its own poster frame.
- **Merge Videos/Slides**: Joins neighboring chapters back into one slide, speaker notes
  included.
- **Spotlight**: Darkens everything except the part of a paused video you want people to
  look at.
- **Build a roadmap**: Turns an outline into a Roadmap slide plus four slides per section,
  with real PowerPoint sections, blurred backdrops, and Fade transitions.
- **Arrange the tiles**: Sizes every Zoom tile to the shape of a slide and lays them out in a
  centered grid.
- **Auto-dim presented sections**: During a show, Roadmap tiles go dark once you've visited
  their section.
- **PowerGrid**: Arranges shapes in a grid with an exact gap, centered on the slide.
- **PowerSpace**: Sets an exact gap between shapes. Inside a container, the gaps and margins
  match.
- **PowerSwap**: Two shapes trade position and size.
- **PowerPaste**: Pastes exactly where the original was copied from.
- **Copy adjustments**: Gives shapes the same yellow-handle settings, such as one corner
  radius on every rounded rectangle.
- **PowerName**: Adds the `!!` prefix to selected names, so Morph can turn any object into any
  other.
- **PowerSelect**: Box-selects shapes even when a locked object is behind them.
- **Text margin symmetry locks**: Keeps text margins matched, two at a time or all four.
- **Add an animation below the picked row**: New animations go where you want them, not at
  the end.
- **Remove click-to-pause**: Removes the hidden pause that makes the first click on a
  full-slide video stop it.
- **Mute and autoplay new videos**: Every video you insert arrives muted and starts by itself.

### ⚡ Faster: PowerPoint needs many steps or a workaround

- **PowerPlay**: An animation list you edit in place: effect, direction, trigger, delay, and
  duration in every row.
- **PowerPick and PowerPaint**: Copies any mix of size, position, format, adjustments,
  animation, and name from one shape to others.
- **PowerTrace**: Turns text into an editable outline in one click.
- **Align to the first shape picked**: The first shape stays put and the rest line up with it.
- **Rotate each shape a quarter turn**: Turns every selected shape from its own angle.
- **Bulk hide and lock**: Hides or locks a whole selection at once.
- **Simple starting gradient**: A new gradient starts black to white with two stops.

### 🧹 Handier: PowerPoint does it, PowerPanes puts it closer

- **Fill, line, and text essentials**: The useful parts of Format Shape, in one pane.
- **Size and position diagram**: Each number sits on the edge it measures.
- **Layer list**: Every object, front to back, with an icon for each kind.
- **Shape drawing and merging**: Drawing tools, Edit Points, and the five merges in one row.
- **Transition shortlist**: Five transitions instead of 154.
- **Eyedropper**: Picks a color from anywhere on the screen.
- **Add and Remove Bookmark** and **Insert Zooms**: PowerPoint's own commands, right in the
  pane.
- **Button size** and **Choose which panes open at startup**: Set on the PowerPanes tab.

## Install

1. Download the installer from [jordantadic.com/powerpanes](https://jordantadic.com/powerpanes/),
   close PowerPoint, and open the installer.
2. Choose **Install**.
3. Open PowerPoint with a presentation, and the panes appear on the right. The logo at the
   left end of the PowerPanes tab shows which version you have.

It installs for your Windows account only and needs no administrator rights. Updating,
removing, and what to do if Windows warns you are in [Installing PowerPanes](docs/installing.md).

## Ideas and problems

[Suggest an enhancement or report a problem](https://github.com/jordantadic/PowerPanes/issues/new/choose).
You need a free GitHub account, and anything you write there is public.

## Building from source

Needs Windows, PowerPoint for the desktop, and the .NET SDK. With PowerPoint closed:

```powershell
powershell -ExecutionPolicy Bypass -File .\tools\install.ps1
```

What PowerPoint actually does, measured rather than assumed, is in
[`docs/powerpoint-findings.md`](docs/powerpoint-findings.md).

## License

[MIT](LICENSE). PowerPanes is not affiliated with Microsoft. PowerPoint is a Microsoft trademark.
