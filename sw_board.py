"""Adaptive presentation of already measured views. No CAD calls or dimension inference."""
import math
import re
from functools import lru_cache
from itertools import product

from PIL import Image, ImageDraw


PAIRS = (("Front", "Back"), ("Top", "Bottom"), ("Left", "Right"))
INK, MUTED, RULE = "#152f43", "#546b7c", "#c9d5de"
AXIS = {"X": "#cb3936", "Y": "#14834e", "Z": "#2261c6"}

def arrange(dims, bounds):
    """Return rectangles in a 2048-unit coordinate space, with opposite views paired."""
    x, y, z = dims
    sizes = {}
    for pair, fallback in zip(PAIRS, ((x, y), (x, z), (z, y))):
        b = bounds.get(pair[0])
        w, h = (b[2]-b[0], b[3]-b[1]) if b else fallback
        sizes[pair] = (max(w, 1e-8), max(h, 1e-8))
    def ratio(pair):
        w, h = sizes[pair]
        return w / h

    # Largest projected plane first. Group landscape profiles vertically,
    # keep the thinnest portrait pair alongside the envelope.
    main = max(PAIRS, key=lambda pair: math.prod(sizes[pair]))
    profiles, sides = sorted((p for p in PAIRS if p != main), key=ratio, reverse=True)
    stack_main = ratio(main) >= 1.65
    stack_profiles = ratio(profiles) >= 1.25
    weight_main = ratio(main) * (.5 if stack_main else 2)
    weight_profiles = ratio(profiles) * (.5 if stack_profiles else 2)
    share = .55 * weight_main / (weight_main + weight_profiles) + .45 * .62
    split = round(2048 * min(.76, max(.52, share)))
    top = 158
    mid = top + (584 if stack_main else 672)
    end = mid + 480
    rects = {}
    for pair, start, stop, stack in ((main, 0, split, stack_main),
                                     (profiles, split, 2048, stack_profiles)):
        if stack:
            rects[pair[0]] = (start, top, stop, (top+mid)//2)
            rects[pair[1]] = (start, (top+mid)//2, stop, mid)
        else:
            rects[pair[0]] = (start, top, (start+stop)//2, mid)
            rects[pair[1]] = ((start+stop)//2, top, stop, mid)

    side_width = round(min(388, max(200, 400 * ratio(sides) + 48)))
    iso_width = 736 - side_width
    for key, left, right in (
        ("ISO", 0, iso_width), (sides[0], iso_width, 736),
        ("schematic", 736, 1312), (sides[1], 1312, 2048-iso_width),
        ("BackISO", 2048-iso_width, 2048)
    ):
        rects[key] = (left, mid, right, end)
    return rects


def content_box(image):
    # Include the drawn envelope and disconnected components, even if a
    # component lies outside the pixel bounds used for registration.
    bbox = image.convert("L").point([255]*249 + [0]*7).getbbox()
    if not bbox:
        return (0, 0, *image.size)
    l, t, r, b = bbox
    return max(0, l-3), max(0, t-3), min(image.width, r+3), min(image.height, b+3)


def axis_projections(matrix):
    """Projected positive CAD axes in screen coordinates. Pillow's Y increases downward.

    SolidWorks stores the view rotation as rows. The first two components are
    the screen projection; their magnitude is the axis foreshortening shown
    by the native viewport triad, so it must not be normalized away here.
    """
    if not matrix or len(matrix) < 9:
        return {}
    out = {}
    for name, i in zip("XYZ", (0, 3, 6)):
        dx, dy = matrix[i], -matrix[i+1]
        length = math.hypot(dx, dy)
        if length > 1e-8:
            out[name] = (dx, dy, length)
    return out


def axis_vectors(matrix):
    """Unit screen directions of the projected positive CAD axes."""
    return {name: (dx/length, dy/length)
            for name, (dx, dy, length) in axis_projections(matrix).items()}


def transform_axis_projections(transform):
    """World X/Y/Z screen vectors from IModelView.Transform.ArrayData.

    The first 3x3 block maps model axes into view space. Its columns are the
    projected global axes; Transform already supplies screen Y downward.
    """
    if not transform or len(transform) < 9:
        return {}
    out = {}
    for column, name in enumerate("XYZ"):
        dx, dy = float(transform[column]), float(transform[3 + column])
        length = math.hypot(dx, dy)
        # Near-zero projected length means the axis points into the screen;
        # drawing a tiny arrow/label there would overlap the origin dot.
        if length >= .02:
            out[name] = (dx, dy, length)
    return out


def _tinted(color, strength):
    """Blend an axis colour toward white for a subdued auxiliary line."""
    rgb = tuple(int(color[i:i+2], 16) for i in (1, 3, 5))
    return tuple(round(channel * strength + 255 * (1 - strength)) for channel in rgb)


def draw_dashed_ray(draw, origin, direction, length, dash, gap, fill, width=1):
    """Draw equal dashes from an origin along a unit screen direction."""
    ox, oy = origin
    ux, uy = direction
    start = 0.0
    while start < length - 1e-9:
        stop = min(length, start + dash)
        draw.line([(ox + ux*start, oy + uy*start),
                   (ox + ux*stop, oy + uy*stop)], fill=fill, width=width)
        start += dash + gap


def _rotated_xy_vectors(transform):
    projected = transform_axis_projections(transform)
    if set(projected) != {"X", "Y"}:
        return None
    ux, uy, lx = projected["X"]
    vx, vy, ly = projected["Y"]
    ux, uy, vx, vy = ux/lx, uy/lx, vx/ly, vy/ly
    if abs(ux*vx + uy*vy) > 1e-4:
        return None
    # Cardinal axes are already handled by the normal horizontal/vertical
    # dimension frame. Only native views rolled by the user need rotation.
    if abs(ux) < .15 or abs(uy) < .15 or abs(vx) < .15 or abs(vy) < .15:
        return None
    return (ux, uy), (vx, vy)


def rotated_xy_applicable(transform):
    return _rotated_xy_vectors(transform) is not None


def draw_rotated_xy_dimensions(image, transform, length_x, length_y, font_loader):
    """Wrap a native XY end-face image in a rotated X/Y dimension frame.

    The screenshot is never rotated. Only colored dimension/extension lines,
    arrows and labels are added along the projected global axes.
    """
    vectors = _rotated_xy_vectors(transform)
    if vectors is None:
        return None
    u, v = vectors
    rgb = image.convert("RGB")
    width, height = rgb.size
    scan = rgb.convert("L").point([255]*249 + [0]*7)
    data = list(scan.getdata())
    rows = []
    for y in range(height):
        row = data[y*width:(y+1)*width]
        if any(row):
            rows.extend((x, y) for x, value in enumerate(row) if value)
    if not rows:
        return None
    projected = [(x*u[0]+y*u[1], x*v[0]+y*v[1], x, y) for x, y in rows]
    amin, amax = min(p[0] for p in projected), max(p[0] for p in projected)
    bmin, bmax = min(p[1] for p in projected), max(p[1] for p in projected)
    if amax-amin < 30 or bmax-bmin < 30:
        return None

    def support(index, low):
        target = min(p[index] for p in projected) if low else max(p[index] for p in projected)
        near = [p for p in projected if abs(p[index]-target) < 1.1]
        p = near[len(near)//2]
        return p[2], p[3]

    def point(a, b):
        return a*u[0]+b*v[0], a*u[1]+b*v[1]

    canvas = rgb.copy()
    draw = ImageDraw.Draw(canvas)
    unit = width / 960.0
    line_w = max(2, round(2.2*unit))
    ext_w = max(1, round(1.4*unit))
    font_size = max(24, round(32*unit))
    font = font_loader(font_size, True)
    gap = font_size * .95
    overshoot = font_size * .22
    arrow = max(8.0, font_size * .30)
    head_half = max(3.5, font_size * .12)
    def arrow_head(tip, direction, color):
        inward = (direction[0]*arrow, direction[1]*arrow)
        perp = (-direction[1]*head_half, direction[0]*head_half)
        base = (tip[0]+inward[0], tip[1]+inward[1])
        draw.polygon([tip, (base[0]+perp[0], base[1]+perp[1]),
                      (base[0]-perp[0], base[1]-perp[1])], fill=color)

    def rotated_text(center, text, angle, color):
        bounds = draw.textbbox((0, 0), text, font=font)
        tw, th = bounds[2]-bounds[0]+8, bounds[3]-bounds[1]+8
        tile = Image.new("RGBA", (tw, th), (255, 255, 255, 0))
        ImageDraw.Draw(tile).text((tw/2, th/2), text, font=font, fill=color, anchor="mm")
        tile = tile.rotate(angle, resample=Image.Resampling.BICUBIC, expand=True)
        canvas.paste(tile, (round(center[0]-tile.width/2), round(center[1]-tile.height/2)), tile)

    # X runs along u; its dimension line sits outside the +v side.
    b_line = bmax + gap
    color_x = AXIS["X"]
    for low in (True, False):
        sx, sy = support(0, low)
        a = amin if low else amax
        draw.line([(sx, sy), point(a, b_line+overshoot)], fill=color_x, width=ext_w)
    x0, x1 = point(amin, b_line), point(amax, b_line)
    draw.line([x0, x1], fill=color_x, width=line_w)
    arrow_head(x0, u, color_x)
    arrow_head(x1, (-u[0], -u[1]), color_x)
    angle_x = math.degrees(math.atan2(-u[1], u[0]))
    tx, ty = point((amin+amax)/2, b_line + font_size*.65)
    rotated_text((tx, ty), f"X  {length_x:.2f}", angle_x, color_x)

    # Y runs along v; its dimension line sits outside the -u side.
    a_line = amin - gap
    color_y = AXIS["Y"]
    for low in (True, False):
        sx, sy = support(1, low)
        b = bmin if low else bmax
        draw.line([(sx, sy), point(a_line-overshoot, b)], fill=color_y, width=ext_w)
    y0, y1 = point(a_line, bmin), point(a_line, bmax)
    draw.line([y0, y1], fill=color_y, width=line_w)
    arrow_head(y0, v, color_y)
    arrow_head(y1, (-v[0], -v[1]), color_y)
    angle_y = math.degrees(math.atan2(-v[1], v[0]))
    tx, ty = point(a_line - font_size*.65, (bmin+bmax)/2)
    rotated_text((tx, ty), f"Y  {length_y:.2f}", angle_y, color_y)
    return canvas


def triad(canvas, matrix, cx, cy, scale, font, from_transform=False):
    axes = transform_axis_projections(matrix) if from_transform else axis_projections(matrix)
    if not axes or (not from_transform and len(axes) != 3):
        return
    longest = max(length for _, _, length in axes.values())
    draw = ImageDraw.Draw(canvas)
    labels = []
    for name, (dx, dy, length) in axes.items():
        color = AXIS[name]
        # SolidWorks shortens a foreshortened axis. Preserve that cue instead
        # of drawing X, Y and Z with identical lengths in every orientation.
        ratio = length / longest
        ux, uy = dx / length, dy / length
        # Negative axes stay behind the origin in the same projection. Lighter
        # dashes add depth without competing with the positive arrowheads.
        draw_dashed_ray(draw, (cx, cy), (-ux, -uy), scale*48*ratio,
                        dash=scale*5, gap=scale*3.5,
                        fill=_tinted(color, .56), width=max(1, round(2*scale)))
        def point(length, offset=0):
            length *= ratio
            return (cx + scale*(length*ux-offset*uy), cy + scale*(length*uy+offset*ux))
        draw.line([(cx, cy), point(43)], color, max(2, round(3*scale)))
        draw.polygon([point(51), point(38, 5), point(38, -5)], fill=color)
        labels.append((name, color, ratio, ux, uy))
    # Tilted projections can bring two letters together (for example X and Z
    # on the left). Keep the shortest total displacement that separates all
    # label boxes; arrows themselves never move.
    def label_at(item, distance):
        name, color, ratio, ux, uy = item
        center = (cx + scale*(distance*ratio*ux), cy + scale*(distance*ratio*uy))
        return center, draw.textbbox(center, name, font=font, anchor="mm")

    def overlaps(a, b):
        return not (a[2] < b[0] or b[2] < a[0] or a[3] < b[1] or b[3] < a[1])

    candidates = (66, 78, 90, 102)
    best = None
    for distances in product(candidates, repeat=len(labels)):
        boxes = [label_at(item, distance)[1] for item, distance in zip(labels, distances)]
        if any(overlaps(boxes[i], boxes[j]) for i in range(len(boxes)) for j in range(i + 1, len(boxes))):
            continue
        score = (sum(distance - candidates[0] for distance in distances), distances)
        if best is None or score < best[0]:
            best = score, distances
    distances = best[1] if best else (candidates[0],) * len(labels)
    for item, distance in zip(labels, distances):
        center, _ = label_at(item, distance)
        draw.text(center, item[0], anchor="mm", font=font, fill=item[1])
    draw.ellipse((cx-4*scale, cy-4*scale, cx+4*scale, cy+4*scale), fill=INK)


def fit_image(board, img, box, registration=None):
    l, t, r, b = box
    region = content_box(img)
    w, h = region[2]-region[0], region[3]-region[1]
    factor = min((r-l)/w, (b-t)/h)
    size = max(1, round(w*factor)), max(1, round(h*factor))
    scaled = img.resize(size, Image.Resampling.BICUBIC, box=region)
    x, y = (l+r-size[0])//2, (t+b-size[1])//2
    board.paste(scaled, (x, y))
    # Map the measured projection through the crop and resize.
    # Only the positions of extension lines are pixel based.
    target = (registration or {}).get("model_pixel_bbox")
    bounds = (registration or {}).get("projection_bounds_mm")
    if not target or not bounds:
        return None
    x0,y0,x1,y1 = target
    dx,dy = bounds[2]-bounds[0], bounds[3]-bounds[1]
    factor = min((x1-x0)/max(dx,1e-9), (y1-y0)/max(dy,1e-9))
    cx,cy = (x0+x1)/2-region[0], (y0+y1)/2-region[1]
    return (x+(cx-dx*factor/2)*size[0]/w, y+(cy-dy*factor/2)*size[1]/h,
            x+(cx+dx*factor/2)*size[0]/w, y+(cy+dy*factor/2)*size[1]/h)


def dimension_views(matrices, available):
    """Prefer the front and right views. Never label a foreshortened axis."""
    marks = {}
    used = set()
    for key in ("Front", "Right", "Left", "Back", "Top", "Bottom"):
        matrix = matrices.get(key)
        if key not in available or not matrix or len(matrix) < 9:
            continue
        for column, direction in enumerate(("horizontal", "vertical")):
            vector = matrix[column:9:3]
            k = max(range(3), key=lambda i: abs(vector[i]))
            axis = "XYZ"[k]
            # Native SolidWorks matrices carry tiny float residue in otherwise
            # exact orthogonal views.
            if (axis not in used and abs(abs(vector[k])-1) < 1e-5
                    and all(abs(vector[i]) < 1e-5 for i in range(3) if i != k)):
                marks.setdefault(key, {})[direction] = axis
                used.add(axis)
    return marks


def dimension_strip(board, frame, extent, vertical, axis, value, scale, font):
    """Draft in a separate white margin. Rotate the complete Y dimension as one."""
    def px(n):
        return round(n*scale)
    l,t,r,b = frame
    width = b-t if vertical else r-l
    margin = px(58)
    strip = Image.new("RGB", (width, margin), "white")
    pen = ImageDraw.Draw(strip)
    start, stop = ((b-extent[3], b-extent[1]) if vertical else (extent[0]-l,extent[2]-l))
    start, stop = max(0,round(start)), min(width-1,round(stop))
    if stop <= start:
        return
    color = AXIS[axis]
    width_px = max(1, px(2))
    rail = px(38)
    text = f"{axis}  {value:.2f}"
    size = 26
    while size > 12 and font(size,True).getlength(text) > width-px(6):
        size -= 1
    half = font(size,True).getlength(text)/2+px(2)
    center = min(width-half, max(half, (start+stop)/2))
    pen.text((center, px(15)), text, font=font(size,True), anchor="mm", fill=color)
    outer = stop-start < px(48)
    pen.line((start, rail, stop, rail), color, width_px)
    for x, sign in ((start,1), (stop,-1)):
        pen.line((x,rail-px(7),x,margin-1), color, width_px)
        # Continue through blank pixels only. Stop slightly before the first
        # visible feature, which can be far from the rail on a stepped profile.
        station = b-1-x if vertical else l+x
        pad = px(5)
        band = ((l,station-pad,r,station+pad+1) if vertical else
                (station-pad,t,station+pad+1,b))
        ink = board.crop(band).convert("L").point([255]*249+[0]*7).getbbox()
        if ink:
            run = ink[0 if vertical else 1]-px(6)
            if run > 0:
                line = ((l,station,l+run,station) if vertical else
                        (station,t,station,t+run))
                ImageDraw.Draw(board).line(line, color, width_px)
        if outer:
            sign *= -1
            pen.line((x,rail,x+sign*px(24),rail), color, width_px)
        base = x+sign*px(14)
        pen.polygon([(x,rail),(base,rail-px(4)),(base,rail+px(4))],color)
    if vertical:
        board.paste(strip.transpose(Image.Transpose.ROTATE_90), (l-margin,t))
    else:
        board.paste(strip, (l,t-margin))


def chain_view(axis, segments, matrices, eligible, marks, bounds, rects):
    if axis not in AXIS or not 2 <= len(segments) <= 6:
        return None
    k = "XYZ".index(axis)
    for key in ("Left", "Back", "Top", "Bottom", "Right", "Front"):
        if key not in eligible or not matrices.get(key):
            continue
        for col, direction in enumerate(("horizontal", "vertical")):
            sign = matrices[key][3*k+col]
            if abs(abs(sign)-1) > 1e-9 or direction in marks.get(key, {}):
                continue
            l,t,r,b = rects[key]
            span = (b-t-92 if col else r-l-32)
            if span < 94*len(segments):
                continue
            low, high = bounds[key][col], bounds[key][col+2]
            if high <= low:
                continue
            values = sorted((sign*s["start"],sign*s["end"]) if sign>0 else
                            (sign*s["end"],sign*s["start"]) for s in segments)
            if (abs(values[0][0]-low)>1e-5 or abs(values[-1][1]-high)>1e-5
                    or any(abs(a[1]-b[0])>1e-5 for a,b in zip(values,values[1:]))):
                continue
            # Screen Y increases downward.
            if col:
                values = [(-b,-a) for a,b in reversed(values)]
                low,high = -high,-low
            return key, direction, [((a-low)/(high-low), (b-low)/(high-low), b-a)
                                    for a,b in values]
    return None


def _chain_segments(anchor, target, lane, rail, attach):
    """Axis-aligned pieces of one leader in (station, height) coordinates."""
    segments = []
    if lane > rail + 1e-9:
        segments.append(("v", anchor, rail, lane))
    lo, hi = sorted((anchor, target))
    if hi > lo + 1e-9:
        segments.append(("h", lane, lo, hi))
    if attach > lane + 1e-9:
        segments.append(("v", target, lane, attach))
    return segments


def _segments_intersect(a, b, tolerance=1e-7):
    """Whether two orthogonal leader pieces touch, cross or overlap."""
    if a[0] == b[0]:
        if abs(a[1] - b[1]) > tolerance:
            return False
        # Touching ends also make two leaders read as one joined line.
        return min(a[3], b[3]) >= max(a[2], b[2]) - tolerance
    # v is (x, height_start, height_end); h is (height, station_start, station_end).
    vertical, horizontal = (a, b) if a[0] == "v" else (b, a)
    x, v0, v1 = vertical[1:]
    y, h0, h1 = horizontal[1:]
    return (h0 - tolerance <= x <= h1 + tolerance and
            v0 - tolerance <= y <= v1 + tolerance)


def route_chain(anchors, targets, rail=17.0, attach=36.0,
                lanes=(27.0, 29.0, 31.0, 33.0, 35.0)):
    """Route ordered chain leaders through clear, collision-free elbow lanes.

    Coordinates are (distance along the rail, distance toward the numbers).
    Each leader leaves its measured midpoint perpendicular to the rail, turns
    into a lane above the station ticks, then turns into the bottom of its
    number. Candidate lanes are searched for the fewest crossings; ties prefer
    shared lanes, separated lines and a centred elbow.
    """
    anchors, targets = list(anchors), list(targets)
    if len(anchors) != len(targets):
        raise ValueError("每个分段中点必须对应一个数字位置")
    lanes = sorted({float(lane) for lane in lanes if rail < lane < attach - 1e-9})
    if anchors and not lanes:
        raise ValueError("折线层高必须位于尺寸线与数字之间")
    if not anchors:
        return []

    count = len(anchors)
    options = [[_chain_segments(anchors[i], targets[i], lane, rail, attach) for lane in lanes]
               for i in range(count)]
    pair_cost = {}
    for i in range(count):
        for j in range(i + 1, count):
            pair_cost[i, j] = [[sum(_segments_intersect(a, b)
                                    for a in options[i][li] for b in options[j][lj])
                                for lj in range(len(lanes))] for li in range(len(lanes))]

    preferred = (rail + attach) / 2
    best = None
    for choice in product(range(len(lanes)), repeat=count):
        crossed = 0
        for i in range(count):
            for j in range(i):
                crossed += pair_cost[j, i][choice[j]][choice[i]]
            if best is not None and crossed > best[0][0]:
                break
        assignment = tuple(lanes[index] for index in choice)
        used = sorted({assignment[index] for index in range(count)})
        close = sum(b - a < 2.5 for a, b in zip(used, used[1:]))
        score = (crossed, len(used), close,
                 sum(abs(lane - preferred) for lane in assignment), assignment)
        if best is None or score < best[0]:
            best = score, assignment
    routes = []
    for anchor, target, lane in zip(anchors, targets, best[1]):
        route = []
        for point in ((anchor, rail), (anchor, lane), (target, lane), (target, attach)):
            if not route or point != route[-1]:
                route.append(point)
        routes.append(route)
    return routes


def chain_strip(board, frame, extent, axis, direction, values, scale, font):
    vertical = direction == "vertical"
    l,t,r,b = frame
    start,stop = (extent[1],extent[3]) if vertical else (extent[0],extent[2])
    col = AXIS[axis]
    pen = ImageDraw.Draw(board)
    def p(n):
        return round(n*scale)
    def point(x, offset):
        return (l-p(offset),round(x)) if vertical else (round(x),t-p(offset))
    stations = [start+(stop-start)*a for a,_,_ in values]+[stop]
    pen.line([point(start,17),point(stop,17)],col,p(2))
    for x in stations:
        ix = round(x)
        pad = p(4)
        band = (l,ix-pad,r,ix+pad+1) if vertical else (ix-pad,t,ix+pad+1,b)
        ink = board.crop(band).convert("L").point([255]*249+[0]*7).getbbox()
        reach = (ink[0 if vertical else 1]-p(6)) if ink else 0
        pen.line([point(x,24),point(x,0)],col,p(2))
        if reach>0:
            pen.line([point(x,0),(l+reach,ix) if vertical else (ix,t+reach)],col,p(2))
        pen.line([point(x-p(4),13),point(x+p(4),21)],col,p(3))
    width = b-t if vertical else r-l
    step = min(width/len(values),p(116))
    center = max((t if vertical else l)+step*len(values)/2,
                 min((b if vertical else r)-step*len(values)/2,(start+stop)/2))
    anchors = [(stations[i]+stations[i+1])/2 for i in range(len(values))]
    targets = [center+(i-(len(values)-1)/2)*step for i in range(len(values))]
    routes = route_chain(anchors, targets)
    for anchor, target, route, (_,_,length) in zip(anchors, targets, routes, values):
        pen.line([point(x, offset) for x, offset in route], col, p(2))
        text = f"{length:.3f}"
        size = 25
        while font(size,True).getlength(text)>step-p(6) and size>10:
            size -= 1
        if vertical:
            tile = Image.new("RGB",(round(step),p(32)),"white")
            ImageDraw.Draw(tile).text((tile.width/2,tile.height/2),text,font=font(size,True),fill=col,anchor="mm")
            board.paste(tile.transpose(Image.Transpose.ROTATE_90),(l-p(70),round(target-step/2)))
        else:
            pen.text(point(target,54),text,font=font(size,True),fill=col,anchor="mm")
    # Draw the midpoint markers last so each leader visibly belongs to its dot.
    for anchor in anchors:
        cx,cy = point(anchor,17)
        pen.ellipse((cx-p(3),cy-p(3),cx+p(3),cy+p(3)),col)


def segment_edges(axis, segments, edges, project, center):
    """Match measured intervals to actual outline edges, including subdivided edges."""
    k = "XYZ".index(axis)
    lines = {}
    for a, b in edges:
        if a[k] == b[k]:
            continue
        origin = list(a)
        origin[k] = 0
        lines.setdefault(tuple(origin), []).append(sorted((a[k], b[k])))
    for origin, intervals in lines.items():
        merged = []
        for lo, hi in sorted(intervals):
            if merged and lo <= merged[-1][1] + 1e-6:
                merged[-1][1] = max(merged[-1][1], hi)
            else:
                merged.append([lo, hi])
        lines[origin] = merged

    matches = []
    for segment in segments:
        start, end = sorted((segment["start"], segment["end"]))
        length = end - start
        if length <= 0:
            return []
        candidates = []
        for origin, spans in lines.items():
            # The simplified grid can snap a face slightly away from a measured
            # boundary. Use the measured stations for both ticks and text.
            tolerance = min(.03, length * .02)
            if not any(abs(lo-start) <= tolerance and abs(hi-end) <= tolerance
                       for lo, hi in spans):
                continue
            p = list(origin)
            p[k] = start
            a = project(*p)
            p[k] = end
            b = project(*p)
            mid = ((a[0]+b[0])/2, (a[1]+b[1])/2)
            score = abs(mid[0]-center[0]) + .25*abs(mid[1]-center[1])
            candidates.append((score, mid, a, b))
        if not candidates:
            return []
        _, mid, a, b = max(candidates)
        matches.append((mid, a, b, length))
    return matches


def annotate_segments(img, matches, scale, font):
    """Route ordered leaders into two clear margins, with ticks on the model."""
    draw = ImageDraw.Draw(img)
    w, h = img.size
    def px(n):
        return round(n*scale)
    for side in (-1, 1):
        items = sorted((m for m in matches if (m[0][0] < w/2) == (side < 0)),
                       key=lambda m: m[0][1])
        last = 0
        for i, (mid, a, b, length) in enumerate(items):
            y = mid[1] + (mid[1]-h/2)*.38
            y = min(h-px(26+50*(len(items)-i-1)), max(y, last+px(50) if i else px(26)))
            last = y
            x = px(111) if side < 0 else w-px(111)
            leader = [mid, (x-side*px(18), y), (x, y)]
            dx, dy = b[0]-a[0], b[1]-a[1]
            norm = max(math.hypot(dx, dy), .001)
            nx, ny = -dy/norm*px(7), dx/norm*px(7)
            for color, extra in (("white", 3), ("#ad450b", 0)):
                draw.line(leader, color, px(2+extra))
                draw.line([a,b], color, px(5+extra))
                for u,v in (a,b):
                    draw.line([(u-nx,v-ny),(u+nx,v+ny)], color, px(3+extra))
            draw.text((x+side*px(7), y), f"{length:.3f}", font=font, fill="#993c08",
                      anchor="rm" if side < 0 else "lm")


def compose(images, labels, matrices, dims, bounds, feature, state, title, note,
            caption_parts, missing, fast, load_font, schematic, view_transforms=None):
    rects = arrange(dims, bounds)
    axis_matrices = view_transforms or matrices
    rotated_xy_view = next((name for name in
                            ("Top", "Bottom", "Front", "Back", "Left", "Right")
                            if view_transforms and rotated_xy_applicable(view_transforms.get(name))), None)
    end = rects["schematic"][3]
    scale = 1 if fast else max(1, max((im.width for im in images.values()), default=960)/960)
    def px(n):
        return round(n*scale)
    def pt(*coords):
        return tuple(map(px, coords))
    @lru_cache(None)
    def font(size, bold=False):
        return load_font(px(size), bold)
    board = Image.new("RGB", pt(2048, end+82), "white")
    draw = ImageDraw.Draw(board)

    def label(x, y, text, size, color=INK, bold=False, anchor="lm", limit=None):
        text = " ".join(str(text).split())
        if limit and draw.textlength(text, font(size,bold)) > px(limit):
            lo, hi = 0, len(text)
            while lo < hi:
                n = (lo+hi+1)//2
                if draw.textlength(text[:n]+"…", font(size,bold)) <= px(limit):
                    lo = n
                else:
                    hi = n-1
            text = text[:lo]+"…"
        draw.text(pt(x, y), text, font=font(size, bold), fill=color, anchor=anchor)

    clean = re.sub(r"(?i)(?:\.(?:sldprt|sldasm|step|stp))+$", "", title)
    parts = re.split(r"_(?=\d{3,}(?:-|_|$))", clean)
    heading = parts[0].replace("_", " ")
    # Keep the original filename in JSON. Separate descriptive suffixes on the board.
    match = re.fullmatch(r"([A-Za-z][A-Za-z0-9 .-]{4,})([\u4e00-\u9fff].*)", heading)
    if match:
        heading = match[1].strip()
        parts.insert(1, match[2])
    sub = "   ·   ".join(filter(None, [*parts[1:], note]))
    label(40, 54 if sub else 75, heading, 40, bold=True, limit=1000)
    if sub:
        label(42, 112, sub, 26, MUTED, limit=1000)
    for i, (a, length) in enumerate(zip("XYZ", dims)):
        x = 1080 + i*288
        label(x, 81, a, 34, AXIS[a], True)
        value = f"{length:.2f}"
        size = 63
        while draw.textlength(value, font(size, True)) > px(224) and size > 14:
            size -= 2
        label(x+42, 75, value, size, bold=True)
    label(2005, 84, "mm", 32, MUTED, anchor="rm")

    warnings = []
    if missing:
        warnings.append("缺少视图")
    if state["geometry_source"] == "document_approximate_box":
        warnings.append("文档近似尺寸")
    if state["read_errors"] or state["geometry_errors"] or state["invalid_boxes"]:
        warnings.append("读取异常")
    if warnings:
        label(1080, 132, "  ·  ".join(warnings), 24, "#ae371a", True)

    registration = feature.get("overlay_diagnostics", {})
    eligible = {k for k in images if registration.get(k, {}).get("model_pixel_bbox")
                and registration[k].get("projection_bounds_mm")}
    measured = (state["geometry_source"] == "visible_body_extreme_points" and
                not (state["read_errors"] or state["geometry_errors"] or state["invalid_boxes"]))
    annotations = dimension_views(matrices, eligible) if measured else {}
    axis = feature.get("primary_display_axis") or feature.get("feature_axis")
    segments = feature.get("axis_analysis", {}).get(axis, {}).get("segments", [])
    _, row, _, bottom = rects["schematic"]
    lower = sorted((k for k in rects if rects[k][1]==row and k!="schematic"),
                   key=lambda k:rects[k][0])
    eight = dict(rects)
    del eight["schematic"]
    for i,k in enumerate(lower):
        eight[k] = (512*i,row,512*(i+1),bottom)
    chain = chain_view(axis,segments,matrices,eligible,annotations,bounds,eight) if measured else None
    if chain or (len(segments)<2 and feature.get("envelope_mode")!="overall_fallback"):
        rects = eight
    if chain:
        annotations.setdefault(chain[0],{})[chain[1]] = axis
    # Match the available space in each pair, even on the unlabelled view.
    margins = {}
    for a, b in PAIRS:
        needed = set(annotations.get(a, {})) | set(annotations.get(b, {}))
        margins[a] = margins[b] = needed
    for key, (l, t, r, b) in rects.items():
        mid = (l+r)/2
        if key == "schematic":
            axis = feature.get("primary_display_axis") or feature.get("feature_axis")
            segments = feature.get("axis_analysis", {}).get(axis, {}).get("segments", [])
            fallback = feature.get("envelope_mode") == "overall_fallback"
            split = 1 < len(segments) <= 6 and not fallback
            w = 350 if split else 490
            sketch, project, edges = schematic(px(w), px(398))
            matches = segment_edges(axis, segments, edges, project,
                                    (sketch.width/2, sketch.height/2)) if split else []
            if matches and all(font(28, True).getlength(f"{m[3]:.3f}") < px(99) for m in matches):
                inset = Image.new("RGB", pt(560,398), "white")
                offset = (inset.width-sketch.width)//2
                inset.paste(sketch, (offset,0))
                shifted = [((m[0]+offset,m[1]), (a[0]+offset,a[1]), (b[0]+offset,b[1]), length)
                           for m,a,b,length in matches]
                annotate_segments(inset, shifted, scale, font(28, True))
                board.paste(inset, pt(l+8,t+13))
                text = f"简化包络 · {axis} 分段约值 (mm)"
            elif split:
                # Never attach a leader to an unrelated feature.
                sketch, _, _ = schematic(px(287), px(384))
                board.paste(sketch, pt(l+24, t+22))
                values = [abs(s["end"]-s["start"]) for s in segments]
                step = min(66, 300/len(values))
                y = t+202-len(values)*step/2
                label(l+326, y, f"{axis} 分段约值", 26, MUTED)
                for value in values:
                    y += step
                    width = 88*value/max(max(values), 1e-9)
                    draw.rectangle(pt(l+326, y-6, l+326+width, y+6), AXIS[axis])
                    label(r-29, y-2, f"{value:.3f}", 29, bold=True, anchor="rm", limit=124)
                text = "简化包络 · mm"
            else:
                board.paste(sketch, pt(l+43, t+13))
                text = "整体包络（特征回退）" if fallback else "简化包络"
        else:
            text = labels[key]
            img = images.get(key)
            if img is None:
                label(mid, (t+b)/2, "未取得视图", 24, "#ae371a", anchor="mm")
            else:
                iso = key in ("ISO", "BackISO")
                gutter = 136 if iso else 0
                marks = annotations.get(key, {})
                reserve = margins.get(key, ())
                align = 37 if "vertical" in reserve and "vertical" not in marks else 0
                left = l+16+gutter+align+(74 if "vertical" in marks else 0)
                top = t+(76 if "horizontal" in reserve else 22)
                frame = pt(left, top, r-16-align, b-66)
                if key == rotated_xy_view:
                    annotated = draw_rotated_xy_dimensions(
                        img, view_transforms[key], dims[0], dims[1], load_font)
                    if annotated is not None:
                        img = annotated
                extent = fit_image(board, img, frame,
                                   registration.get(key) if marks and img is images.get(key) else None)
                for direction, axis in marks.items():
                    if chain and (key,direction) == chain[:2]:
                        chain_strip(board,frame,extent,axis,direction,chain[2],scale,font)
                        text += f" · {axis} 分段约值 (mm)"
                        continue
                    dimension_strip(board, frame, extent, direction == "vertical", axis,
                                    dims["XYZ".index(axis)], scale, font)
                if iso:
                    triad(board, axis_matrices.get(key), px(l+78), px(b-132), scale, font(24, True),
                          from_transform=bool(view_transforms))
        label(mid, b-35, text, 27, bold=True, anchor="mm", limit=r-l-16)
        if l:
            draw.line(pt(l,t,l,b), RULE, px(2))
        draw.line(pt(l,t,r,t), RULE, px(2))

    draw.rectangle(pt(0,end,2048,end+82), "#f2f6f9")
    draw.line(pt(0,end,2048,end), RULE, px(2))
    visibility, status, stamp, _ = caption_parts
    label(36, end+39, visibility, 25, limit=504)
    label(561, end+39, status, 25, MUTED if state["document_status"]=="saved" else "#a6430b")
    mode = "快速预览" if fast else "标准导出"
    label(2010, end+39, f"{mode}   ·   {stamp}", 23, MUTED, anchor="rm")
    return board, {k:pt(*box) for k,box in rects.items()}
