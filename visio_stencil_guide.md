# Building Visio Stencils (.vssx) Programmatically — Field Guide

This guide enables an AI assistant (or developer) to generate Microsoft Visio
stencil files that open cleanly and drag-drop correctly in Visio 2013/2016/2019/365,
without repeating an expensive debugging cycle. Every rule here was established
empirically: by diffing hand-built packages against files genuinely saved by
Visio, and by bisection testing in Visio Professional 2016. The companion
script `vssx_generator.py` implements all of it and embeds a package shell that
is byte-identical to a stencil verified working in Visio 2016 — prefer extending
that script over writing a package from scratch.

## 1. What a .vssx actually is

A `.vssx` is an OPC (Open Packaging Conventions) zip archive, the same container
format as `.docx`/`.xlsx`. The distinction between a Visio drawing (`.vsdx`),
stencil (`.vssx`) and template (`.vstx`) is carried **only** by the content type
of `/visio/document.xml`: `application/vnd.ms-visio.drawing.main+xml`,
`...stencil.main+xml`, or `...template.main+xml` respectively.

Visio's package reader is strict and its error messages are misleading. Use this
decode table — it maps each message to the real cause as established by testing:

| Visio says | It actually means |
|---|---|
| "Visio cannot open the file ... some parts are missing or invalid" | A required part, content-type override, or relationship is absent or malformed |
| "...unexpected end of the file" | A declared stream is missing — classically, `pages.xml` declares a `<Page>` with no `<Rel>`/`page1.xml` part behind it |
| "The master is empty. Nothing will be created." (when dragging) | The master part was found but the shape inside was rejected by the strict parser and silently discarded — #1 cause: shape ID below 5; #2: malformed section rows |
| Drags, but invisible or page-sized empty box | Shape parsed but cells/geometry were partially discarded |

## 2. Required package layout

Every one of these parts must exist, even in a stencil with no visible pages:

```
[Content_Types].xml
_rels/.rels
docProps/core.xml
docProps/app.xml
docProps/custom.xml              <- carries _VPID_ALTERNATENAMES, IsMetric, etc.
visio/document.xml               <- DocumentSettings + full StyleSheets
visio/_rels/document.xml.rels    <- rels to masters.xml, pages.xml, windows.xml
visio/windows.xml                <- safest content: an EMPTY <Windows .../> element
visio/pages/pages.xml            <- one <Page> with PageSheet AND <Rel r:id='rId1'/>
visio/pages/_rels/pages.xml.rels <- rId1 -> page1.xml
visio/pages/page1.xml            <- empty <PageContents/> is sufficient
visio/masters/masters.xml        <- one <Master> element per master
visio/masters/_rels/masters.xml.rels
visio/masters/master1.xml ...    <- one <MasterContents> part per master
```

The pages chain is the trap: stencils conceptually have no pages, but real Visio
always writes the full `pages.xml -> rels -> page1.xml` chain, and Visio 2016
fails with "unexpected end of file" without it. A second trap: `windows.xml`
containing a `<Window>` definition with wrong attributes also breaks opening —
an empty `<Windows ClientWidth='0' ClientHeight='0' .../>` is always accepted.

Content-type overrides (in addition to the `rels`/`xml` Defaults):
`/visio/document.xml -> application/vnd.ms-visio.stencil.main+xml`;
`masters.xml -> ...masters+xml`; each `masterN.xml -> ...master+xml`;
`pages.xml -> ...pages+xml`; each `pageN.xml -> ...page+xml`; plus the standard
core/app/custom property types. Every part must be covered; every override must
point at a part that exists.

Relationship types use the `http://schemas.microsoft.com/visio/2010/relationships/`
namespace: `document`, `masters`, `master`, `pages`, `page`, `windows`. Inside
`pages.xml` and `masters.xml`, each `<Page>`/`<Master>` element ends with
`<Rel r:id='rIdN'/>` that must resolve in that part's own `.rels` file.

XML parts written by Visio start with `<?xml version='1.0' encoding='utf-8' ?>`
followed by CRLF, and the root elements carry
`xmlns='http://schemas.microsoft.com/office/visio/2012/main'`,
`xmlns:r='http://schemas.openxmlformats.org/officeDocument/2006/relationships'`
and `xml:space='preserve'`.

## 3. The Master element

A working `<Master>` in `masters.xml` looks like this (attribute set matters):

```xml
<Master ID='2' NameU='My Shape' IsCustomNameU='1' Name='My Shape' IsCustomName='1'
        Prompt='Drag onto the page.' IconSize='1' AlignName='2' MatchByName='0'
        IconUpdate='1' UniqueID='{GUID-1}' BaseID='{GUID-2}'
        PatternFlags='0' Hidden='0' MasterType='2'>
  <PageSheet LineStyle='0' FillStyle='0' TextStyle='0'> ...page cells... </PageSheet>
  <Rel r:id='rId1'/>
</Master>
```

`MasterType='2'` is what real Visio writes for ordinary shape masters (the
built-in Dynamic Connector uses 541). `IconUpdate='1'` makes Visio regenerate
the palette icon from the shape, so no `<Icon>` bitmap needs to be embedded.
GUIDs can be freshly generated. The PageSheet should include PageWidth/PageHeight
(the master's editing-page size, typically the shape's size), PageScale and
DrawingScale (`0.03937007874015748` with `U='MM'` for a 1:1 metric master), and
the standard shadow/lock cells — copy them from the generator script.

## 4. The master shape — where everything went wrong, and why

The master part is `<MasterContents><Shapes><Shape ...>...</Shape></Shapes></MasterContents>`.
Three rules are critical:

**Shape IDs must be ≥ 5.** A master is internally a mini-document; the low sheet
IDs are reserved (page sheet, style sheets). A shape with `ID='1'` parses without
error but the master drags as *empty*. Every working master ever inspected —
Microsoft's own, and every functioning third-party stencil — numbers shapes from
5 upward (5, 6, 7... or 1001+). This single byte cost four debugging rounds.
Start at 5, always.

**Connection rows need their type attribute.** Connection points live in
`<Section N='Connection'>` and each row must be `<Row T='Connection' IX='0'>`
with cells X, Y (usually with `F='Width*…'`/`F='Height*…'` formulas), DirX, DirY,
Type, AutoGen, and `<Cell N='Prompt' V='' F='No Formula'/>`. Omitting
`T='Connection'` causes the strict parser to reject the entire shape.

**Units: V is always inches.** Visio stores every coordinate value in inches
internally. `U='MM'` on a cell is only a display-unit hint — never store a
millimetre number in V. 1 mm = 1/25.4 in. Formulas go in the `F` attribute;
write negative formulas with a leading minus (`F='-Height*0.073'`), the style
Visio itself writes.

A minimal reliable cell set for a 2-D shape: PinX, PinY, Width, Height, LocPinX,
LocPinY (the latter two usually with formulas like `Width*0.5`), Angle, FlipX,
FlipY, ResizeMode — then formatting cells as needed (LineWeight in inches, e.g.
2.25 pt = 0.03125; LineColor as `#rrggbb`; LinePattern 1; LineCap 0 = round;
FillPattern 0 for unfilled line art) and the QuickStyle*Matrix cells set to 1.
Reference stylesheets that exist in document.xml (`LineStyle='3' FillStyle='3'
TextStyle='3'` with the embedded shell).

## 5. Geometry

Rows live in `<Section N='Geometry' IX='0'>`, prefixed by the five flag cells
NoFill/NoLine/NoShow/NoSnap/NoQuickDrag. For open line-art, set NoFill 1 *and*
FillPattern 0 on the shape. Multiple subpaths in one section are fine — just
issue another MoveTo. Two row families, both verified working in Visio 2016:

**Relative rows** (`RelMoveTo`, `RelLineTo`, `RelCubBezTo`): coordinates are
fractions of Width/Height (0..1), so the geometry rescales natively with the
shape and needs no formulas. This is what modern Visio itself writes. Simplest
choice for static shapes. `RelCubBezTo` cells: X,Y = endpoint; A,B = first
control point; C,D = second. A quarter-circle as a Bézier uses handle length
k = 0.5522847498 × radius (deviation from a true circle < 0.03%).

**Absolute rows** (`MoveTo`, `LineTo`, `ArcTo`): coordinates in inches, and every
cell accepts an `F` formula — this is the route to *smart shapes* whose parts
respond differently to Width and Height. `ArcTo`'s `A` cell is the bow: the
distance from the chord midpoint to the arc midpoint. For a quarter circle of
radius r, |A| = r·(1−cos 45°) = 0.292893·r. Sign convention (confirmed in both
Visio and libvisio): **positive A bows to the right of the begin→end direction
of travel** in Visio's y-up coordinates; negative bows left. Getting this
backwards mirrors every curve.

A worked example of smart resize behavior — a stem that splits into a fork of
four equal-radius arcs, where dragging side handles stretches only the stem and
dragging top/bottom handles resizes only the fork: define radius = `Height*0.25`
and the junction at `Width-Height*0.5`, then express every geometry point as a
formula of Width/Height. Because the two axes are independent in the formulas,
corner resizing composes both automatically. Full implementation in
`customer_connector_shape()` in the generator.

## 6. Behavior cells and UI realities

`LockAspect` (cell, value 1) forces proportional resizing entirely. Without it,
side handles resize one axis — but **corner-handle drag is hardwired proportional
in Visio 2013+**; this is documented UI behavior and cannot be changed from the
ShapeSheet. To give users freeform two-axis resizing from a single handle, add a
control handle (yellow) whose X/Y formulas are `SETATREF(Width)` /
`SETATREF(Height)`: dragging it writes the pointer position straight into
Width/Height. Pin placement matters for how the shape grows — putting LocPin at
the stem's anchor end (e.g. `LocPinX F='Width*0'`, `LocPinY F='Height*0.5'`)
keeps that end planted while the shape grows away from it, and keeps growth
symmetric about the centerline.

## 7. 1D line shapes — "drag it like a line"

When the desired interaction is dragging endpoints (a connector, a constrained
line), build a **1D shape**, not a 2D shape with control handles emulating
endpoints — this lesson cost a full redesign. Adding BeginX/BeginY/EndX/EndY
cells to a shape makes it 1D: Visio gives it begin/end arrow handles, body
dragging, and native endpoint glue.

By default a 1D shape's local frame rotates to follow its endpoints. For
orthogonal shapes that must stay axis-aligned, use the **non-rotating 1D
pattern**: `PinX=GUARD(BeginX)`, `PinY=GUARD(BeginY)`, `Angle=GUARD(0)`,
`Width=GUARD(EndX-BeginX)`, `Height=GUARD(EndY-BeginY)`, `LocPin=GUARD(0)`.
Width and Height are then *signed* offsets — negative when the end point is
left of or below the begin point — and `SIGN()`/`ABS()` formulas let one
geometry serve all four quadrants. Constrain an axis completely by GUARDing an
endpoint cell: a horizontal-only line is simply `EndY=GUARD(BeginY)`.

Two refinements remove visual clutter. Geometry is allowed to draw **outside**
the Width×Height frame, so keeping `Height=GUARD(0)` and reading the vertical
offset from a user cell (`User.DY = EndY-BeginY`) collapses the selection box
onto the line itself — no rectangle hovering over the empty side of an
L-shaped route (stroke hit-testing still selects the shape). And
`NoAlignBox=1` — the cell Visio's own Dynamic Connector uses — suppresses the
gray feedback rectangle while dragging. Side effects to know: the Size &
Position window reports Height 0, and alignment tools treat the shape as its
flat baseline.

Avoid `ObjType=2` unless you *want* Visio's dynamic router to take over the
routing — for self-routed geometry it would fight your formulas.

## 8. Interactive behavior: controls, state, and safety

Control handles (yellow) are the customization surface, and they have sharp
edges. The cardinal rule, learned from a handle that produced a negative arc
radius and exploded the geometry: **clamp every SETATREF assignment**. The
two-argument form does it: `SETATREF(User.Radius, MAX(0, MIN(Width,
ABS(SETATREFEXPR(<default>)))))` — `SETATREFEXPR` captures the raw dragged
coordinate (reference it only once per formula); the surrounding expression
transforms and clamps it before it is written. Pin a control to one axis by
GUARDing the other cell (`X=GUARD(Width*1)` makes it slide vertically only).
Hide a control when it is meaningless via the XCon cell:
`IF(<condition>, 5, 0)` — value 5 hides the handle, the same trick Microsoft's
masters use. UX rule: never leave a handle floating where it can be mistaken
for an endpoint; users will drag it as one.

Shapes can hold **state**. The `EventXFMod` cell fires on every transform
change (including 1D endpoint moves) and can write other cells via chained
SETF: `SETF(GetRef(User.Flag), <expr>) + SETF(GetRef(User.LastBY), BeginY) +
...` — snapshot cells make it possible to detect *which* endpoint moved by
comparing the live value to the stored copy, enabling behavior like "the bend
forms at the end being dragged." Two cautions: comparison operators must be
XML-escaped in formulas (`&lt;`, `&gt;`, `&lt;&gt;`), and event timing cannot
be tested offline — **always pair event-driven behavior with a manual
fallback** in an Action section (a right-click menu entry whose Action cell
runs the same SETF), so a misfiring latch never strands the user.

For snap behavior, prefer **render-side dead zones** over fighting the
transform: `User.EffH = IF(ABS(<offset>) < threshold, 0, <offset>)` makes the
geometry collapse to the clean state near zero while the stored value remains
untouched — an assertive snap with no event machinery at all.

## 9. Validation and testing without Visio

Run the `validate()` suite in the generator after every build. It checks: zip
integrity; every part parses as XML; every content-type override points to an
existing part; every relationship target resolves; every `<Rel r:id>` used
inside a part resolves in that part's `.rels`; and every master shape ID is ≥ 5.
These checks catch every package-level failure encountered in practice.

What they cannot catch is Visio's strict shape parsing. Two techniques close
most of that gap. First, validate cell names and row formats against a corpus of
files genuinely saved by Visio — grep them for `N='CellName'` before using any
cell you haven't seen Visio write (the `vsdx` Python library's test files on
GitHub are real Visio-saved documents and make a good corpus; note that most
.vssx collections on GitHub are themselves script-generated and are *not*
trustworthy references). Second, LibreOffice's libvisio is a usable independent
renderer: it won't render stencil masters directly, but injecting the shape XML
into the page of a real .vsdx and converting headlessly
(`soffice --headless --convert-to svg`) renders the geometry, including ArcTo
bows with the same sign convention as Visio. Note libvisio renders stored V
values, not formulas — to test formula-driven behavior, evaluate the formulas
yourself at several Width/Height combinations and render each.

When a master must be debugged in Visio itself, spend user test cycles wisely:
put several variant masters in one stencil — a verbatim known-good master as a
control plus a ladder of versions stepping one difference at a time toward the
failing one. One drag-test of each pinpoints the culprit in a single round.

## 10. Checklist for a new shape

First decide the shape class: 2D (resize-handle interaction) or 1D (endpoint
interaction) — see section 7. Define the geometry in mm with the origin at
bottom-left; decide default Width and Height (and grid alignment of endpoints, if required). Choose relative rows
for static shapes or formula-driven absolute rows for smart resize behavior.
Build the shape with ID 5, set line formatting, add `T='Connection'` rows on the
glue points, and optional control handles. Generate the master element with
`IconUpdate='1'` and `MasterType='2'`, wire content types and relationships, and
write the package with `[Content_Types].xml` as the first zip entry. Validate,
render through the libvisio harness if available, then test in Visio: file
opens → master appears with an icon → drags onto the page → renders → resizes
and glues as intended.
