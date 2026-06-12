#!/usr/bin/env python3
"""
vssx_generator.py — Generate Microsoft Visio stencil files (.vssx) that open
and drag-drop correctly in Visio 2013/2016/2019/365.

This generator encodes hard-won, empirically verified rules. Every rule below
was discovered by diffing against files genuinely saved by Visio and by
bisection testing in Visio 2016. Violating them produces one of these errors:

  Visio error message                          -> Actual cause
  ------------------------------------------------------------------------------
  "parts are missing or invalid"               -> missing part, content-type
                                                  override, or relationship
  "unexpected end of the file"                 -> a declared Page has no
                                                  page1.xml part behind it
                                                  (or any referenced stream
                                                  is absent)
  "The master is empty. Nothing will be        -> shape XML rejected by strict
   created." (on drag)                            parser; #1 cause: Shape ID < 5
  Drops but invisible / wrong size             -> geometry rows or cells
                                                  silently discarded (bad row
                                                  type attr, bad section row
                                                  format)

THE NON-NEGOTIABLE RULES
========================
1.  PACKAGE: a .vssx is an OPC zip. Required parts (ALL of them):
      [Content_Types].xml, _rels/.rels,
      visio/document.xml (+ visio/_rels/document.xml.rels),
      visio/pages/pages.xml (+ _rels/pages.xml.rels + page1.xml)  <- yes, even
        stencils need a page part; the <Page> element must contain
        <Rel r:id='...'/> resolving to an actual (empty) PageContents part,
      visio/windows.xml (an EMPTY <Windows .../> element is safest),
      visio/masters/masters.xml (+ _rels + one masterN.xml per master),
      docProps/core.xml, app.xml, custom.xml (custom.xml carries Visio's
        _VPID_ALTERNATENAMES / IsMetric properties).
2.  CONTENT TYPES: document.xml -> application/vnd.ms-visio.stencil.main+xml,
    masters.xml -> ...masters+xml, masterN.xml -> ...master+xml,
    pages.xml -> ...pages+xml, pageN.xml -> ...page+xml. Every part listed.
3.  SHAPE IDs IN MASTERS MUST BE >= 5. A master is internally a mini-document;
    low sheet IDs are reserved. ID 1 parses but the master drags as EMPTY.
    Real Visio numbers master shapes from 5. Use 5, 6, 7...
4.  Connection point rows MUST be <Row T='Connection' IX='n'> — the T attr is
    required; without it the whole shape is discarded.
5.  All coordinate V values are stored in INCHES (internal unit), regardless
    of display unit. U='MM' is only a display hint. 1 mm = 1/25.4 in.
6.  Formulas: F attribute; write negatives with leading minus ('-Height*0.07',
    never 'Height*-0.07').
7.  Master element needs: NameU/Name (+IsCustomName[U]='1'), IconSize='1',
    AlignName='2', MatchByName='0', IconUpdate='1' (regenerates the palette
    icon so you don't have to embed one), UniqueID + BaseID (any GUIDs),
    PatternFlags='0', Hidden='0', MasterType='2' (ordinary master; the
    Dynamic Connector uses 541), a <PageSheet>, then <Rel r:id='...'/>.
8.  GEOMETRY ROW TYPES (all verified working in Visio 2016):
      MoveTo/LineTo/ArcTo        absolute coords; cells take F formulas ->
                                 use these for "smart" parametric shapes.
      RelMoveTo/RelLineTo/       coords as fractions of Width/Height; scale
      RelCubBezTo                natively; simplest for static shapes.
    ArcTo's A cell = bow (distance from chord midpoint to arc midpoint).
    Quarter circle of radius r: |A| = r*(1-cos45) = 0.292893*r.
    SIGN (empirical, Visio + libvisio agree): A > 0 bows to the RIGHT of the
    begin->end travel direction (in Visio's y-up coordinates); A < 0 left.
9.  Corner-handle drag is hardwired proportional in Visio 2013+ UI; you cannot
    change that from the ShapeSheet. For freeform 2-axis resize add a control
    handle whose X/Y formulas are SETATREF(Width)/SETATREF(Height).
10. Multiple subpaths in one Geometry section are fine (repeat MoveTo).
    Open paths: set NoFill=1 in the geometry section AND FillPattern=0.
11. 1D SHAPES ("drag it like a line"): adding BeginX/BeginY/EndX/EndY cells
    makes a shape 1D — endpoint arrows, body drag, glue, the native line UX.
    For AXIS-ALIGNED (non-rotating) 1D shapes, GUARD the transform:
      PinX=GUARD(BeginX)  PinY=GUARD(BeginY)  Angle=GUARD(0)
      Width=GUARD(EndX-BeginX)   <- SIGNED; goes negative when end is left
      Height=GUARD(EndY-BeginY)  or GUARD(0), see rule 12
      LocPinX=GUARD(0)  LocPinY=GUARD(0)
    Lock an axis entirely by GUARDing an endpoint cell, e.g. a horizontal-only
    line uses EndY=GUARD(BeginY).
12. FLAT FRAME: geometry may draw OUTSIDE the Width x Height frame. Keeping
    Height=GUARD(0) and carrying the vertical offset in a User cell
    (User.DY = EndY-BeginY) collapses the selection box onto the line itself —
    no bounding rectangle over the empty side of an L. Stroke hit-testing
    still selects the shape. Add NoAlignBox=1 (as Visio's Dynamic Connector
    does) to suppress the drag-feedback rectangle.
13. CONTROL HANDLE SAFETY: every SETATREF-driven control MUST clamp its
    assignment — an unclamped handle dragged past zero once produced a
    negative radius and exploded the geometry. Use the two-arg form:
      Y = SETATREF(User.Radius, MAX(0, MIN(Width, ABS(SETATREFEXPR(<default>)))))
    SETATREFEXPR captures the raw dragged coordinate (use it ONCE per formula);
    the surrounding expression transforms/clamps it before assignment. Pin a
    control to one axis with GUARD on the other cell. Hide a control
    conditionally with XCon formula: IF(<no-op condition>, 5, 0). Never leave
    a handle floating where it can be mistaken for an endpoint.
14. STATE & EVENTS: EventXFMod fires on any transform change (including 1D
    endpoint moves) and can latch state via chained SETF:
      SETF(GetRef(User.Flag), <expr>) + SETF(GetRef(User.Snapshot), BeginY) + ...
    Snapshot cells let you detect WHICH endpoint moved (compare BeginY to the
    stored copy). Always pair event-driven behavior with a manual fallback in
    an Action section (right-click menu) — events are untestable offline.
15. SIGNED GEOMETRY & SNAP: SIGN() and ABS() are native ShapeSheet functions;
    use them to make one geometry serve all four quadrants. Dead-zone snap:
    User.EffH = IF(ABS(<offset>) < threshold, 0, <offset>) renders flat near
    zero — an "assertive snap" without touching the stored value. Escape
    comparison operators in XML formulas: &lt; &gt; &lt;&gt;.
16. INTERACTION ARCHITECTURE: when handle behavior fights you, change the
    shape class, not the formulas. "Drag like a line" means a 1D shape with
    endpoints, not a 2D shape with SETATREF controls emulating endpoints.

The static shell embedded below (document.xml with full stylesheets, pages,
windows, docProps) is byte-identical to a package verified to open in
Visio 2016. Only the masters are generated.
"""

import base64, json, re, uuid, zipfile, zlib
import xml.dom.minidom as minidom
import posixpath

MM = 1 / 25.4  # mm -> inch

# ---------------------------------------------------------------------------
# Proven static shell (all parts except visio/masters/*), zlib+base64.
# Extracted from a stencil verified working in Visio Professional 2016.
SHELL_B64 = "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"

def _shell_parts():
    raw = json.loads(zlib.decompress(base64.b64decode(SHELL_B64)))
    return {k: base64.b64decode(v) for k, v in raw.items()}

# ---------------------------------------------------------------------------
# XML helpers
XD = "<?xml version='1.0' encoding='utf-8' ?>\r\n"
NS = ("xmlns='http://schemas.microsoft.com/office/visio/2012/main' "
      "xmlns:r='http://schemas.openxmlformats.org/officeDocument/2006/relationships' "
      "xml:space='preserve'")

def inches(mm): return repr(round(mm * MM, 12))

def cell(n, v, f=None, u=None):
    s = f"<Cell N='{n}' V='{v}'"
    if u: s += f" U='{u}'"
    if f: s += f" F='{f}'"
    return s + "/>"

# --- geometry row builders (absolute, formula-capable) ---------------------
def move_to(ix, x_mm, y_mm, fx=None, fy=None):
    return (f"<Row T='MoveTo' IX='{ix}'>"
            + cell('X', inches(x_mm), fx, 'MM') + cell('Y', inches(y_mm), fy, 'MM') + "</Row>")

def line_to(ix, x_mm, y_mm, fx=None, fy=None):
    return (f"<Row T='LineTo' IX='{ix}'>"
            + cell('X', inches(x_mm), fx, 'MM') + cell('Y', inches(y_mm), fy, 'MM') + "</Row>")

def arc_to(ix, x_mm, y_mm, bow_mm, fx=None, fy=None, fbow=None):
    """bow_mm: signed bow. >0 bows right of travel, <0 left (rule 8)."""
    return (f"<Row T='ArcTo' IX='{ix}'>"
            + cell('X', inches(x_mm), fx, 'MM') + cell('Y', inches(y_mm), fy, 'MM')
            + cell('A', inches(bow_mm), fbow, 'MM') + "</Row>")

# --- geometry row builders (relative; scale natively, no formulas needed) --
def rel_move_to(ix, fx, fy):  # fx, fy are fractions of Width/Height (0..1)
    return f"<Row T='RelMoveTo' IX='{ix}'><Cell N='X' V='{fx}'/><Cell N='Y' V='{fy}'/></Row>"

def rel_line_to(ix, fx, fy):
    return f"<Row T='RelLineTo' IX='{ix}'><Cell N='X' V='{fx}'/><Cell N='Y' V='{fy}'/></Row>"

def rel_cub_bez_to(ix, c1, c2, end):
    """c1, c2, end: (fx, fy) fraction tuples. Quarter-circle handle factor:
    k = 0.5522847498 * radius. Bezier quarter arc deviates <0.03% from circle."""
    return (f"<Row T='RelCubBezTo' IX='{ix}'>"
            f"<Cell N='X' V='{end[0]}'/><Cell N='Y' V='{end[1]}'/>"
            f"<Cell N='A' V='{c1[0]}'/><Cell N='B' V='{c1[1]}'/>"
            f"<Cell N='C' V='{c2[0]}'/><Cell N='D' V='{c2[1]}'/></Row>")

# --- sections ---------------------------------------------------------------
def geometry_section(rows_xml, no_fill=True, ix=0):
    return (f"<Section N='Geometry' IX='{ix}'>"
            + cell('NoFill', '1' if no_fill else '0') + cell('NoLine', '0')
            + cell('NoShow', '0') + cell('NoSnap', '0') + cell('NoQuickDrag', '0')
            + rows_xml + "</Section>")

def connection_row(ix, x_mm, y_mm, fx=None, fy=None):
    """RULE 4: T='Connection' is mandatory."""
    return (f"<Row T='Connection' IX='{ix}'>"
            + cell('X', inches(x_mm), fx, 'MM') + cell('Y', inches(y_mm), fy, 'MM')
            + cell('DirX', '0') + cell('DirY', '0') + cell('Type', '0')
            + cell('AutoGen', '0') + "<Cell N='Prompt' V='' F='No Formula'/></Row>")

def connection_section(rows_xml):
    return "<Section N='Connection'>" + rows_xml + "</Section>"

def freeform_resize_control(x_mm, y_mm, prompt="Drag to resize freely"):
    """RULE 9: yellow handle that sets Width/Height independently."""
    return ("<Section N='Control'><Row N='Resize'>"
            + cell('X', inches(x_mm), 'SETATREF(Width)', 'MM')
            + cell('Y', inches(y_mm), 'SETATREF(Height)', 'MM')
            + cell('XDyn', inches(x_mm), 'Controls.Resize', 'MM')
            + cell('YDyn', inches(y_mm), 'Controls.Resize.Y', 'MM')
            + cell('XCon', '0') + cell('YCon', '0') + cell('CanGlue', '0')
            + f"<Cell N='Prompt' V='{prompt}'/></Row></Section>")

# --- user cells, actions, generic controls, 1D transforms (rules 11-15) ----
def user_row(name, v, f=None, u=None):
    return f"<Row N='{name}'>" + cell('Value', v, f, u) + "<Cell N='Prompt' V=''/></Row>"

def user_section(rows_xml):
    return "<Section N='User'>" + rows_xml + "</Section>"

def action_row(name, menu, formula):
    """Right-click menu entry. formula example:
    SETF(GetRef(User.Flag),1-User.Flag)"""
    return (f"<Row N='{name}'><Cell N='Action' V='0' F='{formula}'/>"
            f"<Cell N='Menu' V='{menu}'/><Cell N='Checked' V='0'/>"
            f"<Cell N='Disabled' V='0'/></Row>")

def actions_section(rows_xml):
    return "<Section N='Action'>" + rows_xml + "</Section>"

def control_row(name, x_v_mm, y_v_mm, x_f, y_f, prompt, hide_f=None):
    """Generic yellow control handle. RULE 13: any SETATREF in x_f/y_f must
    clamp its SETATREFEXPR input; GUARD() the formula of an axis you want
    pinned; hide_f (optional) goes on XCon, e.g. IF(User.EffR<0.0001,5,0)."""
    return (f"<Row N='{name}'>"
            + cell('X', inches(x_v_mm), x_f, 'MM') + cell('Y', inches(y_v_mm), y_f, 'MM')
            + cell('XDyn', inches(x_v_mm), f'Controls.{name}', 'MM')
            + cell('YDyn', inches(y_v_mm), f'Controls.{name}.Y', 'MM')
            + (cell('XCon', '0', hide_f) if hide_f else cell('XCon', '0'))
            + cell('YCon', '0') + cell('CanGlue', '0')
            + f"<Cell N='Prompt' V='{prompt}'/></Row>")

def control_section(rows_xml):
    return "<Section N='Control'>" + rows_xml + "</Section>"

def oneD_transform(begin_mm, end_mm, flat_frame=True,
                   lock_horizontal=False, lock_vertical=False):
    """Non-rotating 1D transform block (rules 11-12). begin_mm/end_mm are
    (x, y) tuples for the master's default endpoint placement.
    flat_frame=True keeps Height=GUARD(0) — carry the vertical offset in a
    User cell (User.DY = EndY-BeginY) for geometry instead.
    lock_horizontal: EndY follows BeginY (line can never tilt).
    lock_vertical:   EndX follows BeginX."""
    (bx, by), (ex, ey) = begin_mm, end_mm
    h = (cell('Height', '0', 'GUARD(0)', 'MM') if flat_frame
         else cell('Height', inches(ey - by), 'GUARD(EndY-BeginY)', 'MM'))
    return (cell('PinX', inches(bx), 'GUARD(BeginX)', 'MM')
            + cell('PinY', inches(by), 'GUARD(BeginY)', 'MM')
            + cell('Width', inches(ex - bx), 'GUARD(EndX-BeginX)', 'MM') + h
            + cell('LocPinX', '0', 'GUARD(0)', 'MM') + cell('LocPinY', '0', 'GUARD(0)', 'MM')
            + cell('Angle', '0', 'GUARD(0)')
            + cell('FlipX', '0') + cell('FlipY', '0') + cell('ResizeMode', '0')
            + cell('BeginX', inches(bx), None, 'MM') + cell('BeginY', inches(by), None, 'MM')
            + cell('EndX', inches(ex), 'GUARD(BeginX)' if lock_vertical else None, 'MM')
            + cell('EndY', inches(ey), 'GUARD(BeginY)' if lock_horizontal else None, 'MM')
            + cell('NoAlignBox', '1'))

def line_style(weight_pt=2.25, color='#c00000'):
    """Shared stroke styling block for line-art shapes."""
    return (cell('LineWeight', repr(round(weight_pt / 72, 12))) + cell('LineColor', color)
            + cell('LinePattern', '1') + cell('LineCap', '0') + cell('FillPattern', '0')
            + cell('QuickStyleLineMatrix', '1') + cell('QuickStyleFillMatrix', '1')
            + cell('QuickStyleEffectsMatrix', '1') + cell('QuickStyleFontMatrix', '1'))

# ---------------------------------------------------------------------------
def build_shape(width_mm, height_mm, body_xml,
                line_weight_pt=1.0, line_color='#000000',
                lock_aspect=False, pin_at_left_center=False, shape_id=5):
    """One top-level master shape. RULE 3: shape_id must be >= 5."""
    assert shape_id >= 5, "Shape IDs below 5 make the master drag as EMPTY"
    W, H = width_mm, height_mm
    if pin_at_left_center:
        pin = cell('PinX', inches(0), None, 'MM') + cell('PinY', inches(H/2), None, 'MM')
        loc = (cell('LocPinX', inches(0), 'Width*0', 'MM')
               + cell('LocPinY', inches(H/2), 'Height*0.5', 'MM'))
    else:
        pin = cell('PinX', inches(W/2), None, 'MM') + cell('PinY', inches(H/2), None, 'MM')
        loc = (cell('LocPinX', inches(W/2), 'Width*0.5', 'MM')
               + cell('LocPinY', inches(H/2), 'Height*0.5', 'MM'))
    return ("<Shape ID='%d' Type='Shape' LineStyle='3' FillStyle='3' TextStyle='3'>" % shape_id
            + pin
            + cell('Width', inches(W), None, 'MM') + cell('Height', inches(H), None, 'MM')
            + loc
            + cell('Angle', '0') + cell('FlipX', '0') + cell('FlipY', '0')
            + cell('ResizeMode', '0')
            + (cell('LockAspect', '1') if lock_aspect else '')
            + cell('LineWeight', repr(round(line_weight_pt / 72, 12)))
            + cell('LineColor', line_color)
            + cell('LinePattern', '1') + cell('LineCap', '0') + cell('FillPattern', '0')
            + cell('QuickStyleLineMatrix', '1') + cell('QuickStyleFillMatrix', '1')
            + cell('QuickStyleEffectsMatrix', '1') + cell('QuickStyleFontMatrix', '1')
            + body_xml + "</Shape>")

def _master_element(master_id, name, rel_id, width_mm, height_mm, prompt='', keywords=''):
    g1 = '{' + str(uuid.uuid4()).upper() + '}'
    g2 = '{' + str(uuid.uuid4()).upper() + '}'
    ps = ("<PageSheet LineStyle='0' FillStyle='0' TextStyle='0'>"
          + cell('PageWidth', inches(width_mm), None, 'MM')
          + cell('PageHeight', inches(height_mm), None, 'MM')
          + "<Cell N='ShdwOffsetX' V='0.1181102362204724'/>"
          "<Cell N='ShdwOffsetY' V='-0.1181102362204724'/>"
          "<Cell N='PageScale' V='0.03937007874015748' U='MM'/>"
          "<Cell N='DrawingScale' V='0.03937007874015748' U='MM'/>"
          "<Cell N='DrawingSizeType' V='0'/><Cell N='DrawingScaleType' V='0'/>"
          "<Cell N='InhibitSnap' V='0'/>"
          "<Cell N='PageLockReplace' V='0' U='BOOL'/><Cell N='PageLockDuplicate' V='0' U='BOOL'/>"
          "<Cell N='UIVisibility' V='0'/><Cell N='ShdwType' V='0'/>"
          "<Cell N='ShdwObliqueAngle' V='0'/><Cell N='ShdwScaleFactor' V='1'/>"
          "<Cell N='DrawingResizeType' V='1'/>"
          + (f"<Cell N='ShapeKeywords' V='{keywords}'/>" if keywords else '')
          + "<Cell N='LangID' V='en-US' F='Inh'/></PageSheet>")
    return (f"<Master ID='{master_id}' NameU='{name}' IsCustomNameU='1' Name='{name}' "
            f"IsCustomName='1' Prompt='{prompt}' IconSize='1' AlignName='2' MatchByName='0' "
            f"IconUpdate='1' UniqueID='{g1}' BaseID='{g2}' PatternFlags='0' Hidden='0' "
            f"MasterType='2'>{ps}<Rel r:id='{rel_id}'/></Master>")

def build_stencil(out_path, masters):
    """masters: list of dicts with keys
       name, width_mm, height_mm, shape_xml, prompt(optional), keywords(optional)"""
    parts = _shell_parts()
    els, rels = [], []
    for i, m in enumerate(masters, start=1):
        parts[f'visio/masters/master{i}.xml'] = (
            f"{XD}<MasterContents {NS}><Shapes>{m['shape_xml']}</Shapes></MasterContents>"
        ).encode()
        els.append(_master_element(i + 1, m['name'], f'rId{i}',
                                   m['width_mm'], m['height_mm'],
                                   m.get('prompt', ''), m.get('keywords', '')))
        rels.append(f'<Relationship Id="rId{i}" '
                    f'Type="http://schemas.microsoft.com/visio/2010/relationships/master" '
                    f'Target="master{i}.xml"/>')
    parts['visio/masters/masters.xml'] = (f"{XD}<Masters {NS}>" + ''.join(els) + "</Masters>").encode()
    parts['visio/masters/_rels/masters.xml.rels'] = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        + ''.join(rels) + '</Relationships>').encode()
    ct = parts['[Content_Types].xml'].decode()
    ov = ''.join(f'<Override PartName="/visio/masters/master{i}.xml" '
                 f'ContentType="application/vnd.ms-visio.master+xml"/>'
                 for i in range(1, len(masters) + 1))
    parts['[Content_Types].xml'] = ct.replace('</Types>', ov + '</Types>').encode()

    order = ['[Content_Types].xml'] + [n for n in parts if n != '[Content_Types].xml']
    with zipfile.ZipFile(out_path, 'w', zipfile.ZIP_DEFLATED) as zo:
        for n in order:
            zo.writestr(n, parts[n])
    validate(out_path)
    return out_path

def validate(path):
    """Package consistency suite. Run after EVERY build."""
    with zipfile.ZipFile(path) as z:
        assert z.testzip() is None, "zip corrupt"
        names = set(z.namelist())
        for n in names:
            minidom.parseString(z.read(n))                       # well-formed XML
        ct = z.read('[Content_Types].xml').decode()
        for pn in re.findall(r'PartName="(/[^"]+)"', ct):        # overrides -> parts
            assert pn.lstrip('/') in names, f"override target missing: {pn}"
        for rl in [n for n in names if n.endswith('.rels')]:     # rel targets -> parts
            base = posixpath.dirname(posixpath.dirname(rl))
            for t in re.findall(r'Target="([^"]+)"', z.read(rl).decode()):
                assert posixpath.normpath(posixpath.join(base, t)) in names, f"{rl} -> {t}"
        for part in [n for n in names if n.endswith('.xml') and not n.endswith('.rels')]:
            s = z.read(part).decode('utf-8', 'ignore')
            ids = re.findall(r"<Rel r:id='(rId\d+)'/>", s)       # r:id -> rels entry
            if ids:
                rp = posixpath.join(posixpath.dirname(part), '_rels',
                                    posixpath.basename(part) + '.rels')
                have = set(re.findall(r'Id="(rId\d+)"', z.read(rp).decode()))
                for i in ids:
                    assert i in have, f"{part}: {i} unresolved"
        for part in [n for n in names if re.match(r'visio/masters/master\d+\.xml$', n)]:
            for sid in re.findall(r"<Shape ID='(\d+)'", z.read(part).decode()):
                assert int(sid) >= 5, f"{part}: Shape ID {sid} < 5 -> empty master"
    print(f"validate: OK ({path})")

# ---------------------------------------------------------------------------
# EXAMPLE / SELF-TEST: the "Customer Connector" smart shape.
# Stem + fork of four equal-radius quarter arcs. Width resizes the stem only,
# height resizes the fork only (R = Height/4, junction = Width - Height/2);
# a control handle provides freeform two-axis resize.
def customer_connector_shape():
    W, H = 17.5, 10.0
    BOWF = 0.07322330470            # bow = Height * (1-cos45)/4
    bow = H * BOWF
    geom = (
        move_to(1, 0, H/2, 'Width*0', 'Height*0.5')
        + line_to(2, W - H/2, H/2, 'Width-Height*0.5', 'Height*0.5')
        + arc_to(3, W - H/4, H*0.75, +bow, 'Width-Height*0.25', 'Height*0.75', f'Height*{BOWF}')
        + arc_to(4, W, H, -bow, 'Width*1', 'Height*1', f'-Height*{BOWF}')
        + move_to(5, W - H/2, H/2, 'Width-Height*0.5', 'Height*0.5')
        + arc_to(6, W - H/4, H*0.25, -bow, 'Width-Height*0.25', 'Height*0.25', f'-Height*{BOWF}')
        + arc_to(7, W, 0, +bow, 'Width*1', 'Height*0', f'Height*{BOWF}')
    )
    body = (freeform_resize_control(W, H,
                'Drag freely: horizontal sets stem length, vertical sets split size')
            + geometry_section(geom, no_fill=True)
            + connection_section(
                connection_row(0, 0, H/2, 'Width*0', 'Height*0.5')
                + connection_row(1, W, H, 'Width*1', 'Height*1')
                + connection_row(2, W, 0, 'Width*1', 'Height*0')))
    return build_shape(W, H, body, line_weight_pt=2.25, line_color='#c00000',
                       pin_at_left_center=True, shape_id=5)

def horizontal_line_shape():
    """Minimal 1D example (rules 11-12): a horizontal-only draggable line.
    EndY is GUARDed to BeginY, so end-drags can never tilt it."""
    L = 20.0
    geom = ("<Row T='MoveTo' IX='1'>" + cell('X', '0', 'Width*0') + cell('Y', '0', 'Height*0') + "</Row>"
            "<Row T='LineTo' IX='2'>" + cell('X', inches(L), 'Width*1') + cell('Y', '0', 'Height*0') + "</Row>")
    return ("<Shape ID='5' Type='Shape' LineStyle='3' FillStyle='3' TextStyle='3'>"
            + oneD_transform((0, 1.25), (L, 1.25), flat_frame=True, lock_horizontal=True)
            + line_style()
            + geometry_section(geom, no_fill=True) + "</Shape>")

if __name__ == '__main__':
    build_stencil('customer_connector_generated.vssx', [{
        'name': 'Customer Connector',
        'width_mm': 17.5, 'height_mm': 10.0,
        'shape_xml': customer_connector_shape(),
        'prompt': 'Stem splits into two equal-radius arcs. Width resizes the stem; height resizes the fork.',
        'keywords': 'customer,connector,splitter,drop',
    }, {
        'name': 'Horizontal Line',
        'width_mm': 20.0, 'height_mm': 2.5,
        'shape_xml': horizontal_line_shape(),
        'prompt': 'Horizontal-only line: drag the endpoints; it always stays level.',
        'keywords': 'line,horizontal',
    }])
