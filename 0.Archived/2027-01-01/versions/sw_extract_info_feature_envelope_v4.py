import sys
import os
import json
import time
import math
import traceback

import win32com.client
import pythoncom
from win32com.client import VARIANT

try:
    from PIL import Image, ImageDraw, ImageFont
except ImportError:
    print(json.dumps({"status": "error", "msg": "未安装 Pillow，请执行 pip install Pillow"}, ensure_ascii=False))
    sys.exit(1)

if getattr(sys.stdout, "encoding", None) and sys.stdout.encoding.lower() != "utf-8":
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass


# ============================================================
# 可调参数
# ============================================================
# 说明：SolidWorks 的 GetPartBox / GetBox / Face.GetBox 都是近似包围盒，
# 这里的目标是“工程展示 / 自动概略尺寸”，不是替代检验级尺寸测量。

CONFIG = {
    # 自动选择特征分段轴；也可以强制改成 "X" / "Y" / "Z"
    "FEATURE_AXIS": "AUTO",

    # 平面法向与 X/Y/Z 轴的夹角允许范围。
    # 0.985 ~= 10° 内视为轴向平面。
    "AXIS_ALIGN_COS": 0.985,

    # 共面合并容差 / mm
    "MERGE_PLANE_TOL_MM": 0.25,

    # 最小台阶距离：max(绝对值, 轴总长 * 比例)
    "MIN_STEP_MM": 1.00,
    "MIN_STEP_RATIO": 0.025,

    # 主平面最小面积比例（相对于对应轴的全局最大截面积）
    "MIN_PLANE_AREA_RATIO": 0.035,

    # 构建截面包络时，忽略过小面的面积比例
    "SECTION_FACE_MIN_AREA_RATIO": 0.008,

    # 最多显示多少个特征分段，避免标注过密
    "MAX_FEATURE_SEGMENTS": 6,

    # 圆柱识别：半径至少占另外两轴最小总尺寸的比例
    "MIN_CYL_RADIUS_RATIO": 0.10,

    # 圆柱直径与当前简化截面宽高的允许相对误差
    "CYL_SECTION_MATCH_TOL": 0.38,

    # 相邻简化段如果截面变化很小则自动合并
    "MERGE_SECTION_REL_TOL": 0.07,
    "MERGE_SECTION_CENTER_TOL_RATIO": 0.035,

    # COM 兼容模式：首次运行时为 SolidWorks 类型库生成 pywin32 强类型缓存。
    # 这可以避免 GetBodies2 / GetFaces 返回 COM 对象数组时，pywin32 卡在 GetTypeAttr。
    "PREPARE_COM_TYPELIB": True,

    # 当前这类 STEP 导入相机模型通常是单实体 Part。优先使用单实体 API，
    # 只有检测不到单实体时才调用 GetBodies2（用于多实体零件）。
    "PREFER_SINGLE_BODY_API": True,
    "ALLOW_GETBODIES2_FALLBACK": True,

    # --------------------------------------------------------
    # V4 主算法：Body Bounding Box -> 轮廓贡献度 -> 轴向截面扫描 -> 简化特征包络
    # --------------------------------------------------------
    # 单个 Body 的 bbox 体积至少达到整体 bbox 的这个比例，优先参与包络分析。
    # 同时还有“两个方向足够大”的补充条件，因此不是单纯按体积一刀切。
    "BODY_MIN_BBOX_VOLUME_RATIO": 0.0008,

    # 若一个 Body 在三个方向中的第二大归一化尺寸超过该值，并且第三方向也
    # 有一定厚度，即使体积略小也保留。用于保留镜头法兰、后凸台等扁/短结构。
    "BODY_MIN_SECOND_DIM_RATIO": 0.12,
    "BODY_MIN_THIRD_DIM_RATIO": 0.025,

    # 最多参与轮廓扫描的 Body 数量。过多通常是电阻/螺钉等小零件。
    "BODY_MAX_SIGNIFICANT_COUNT": 120,

    # 在某个轴向切片中，仅保留横截面积达到“当前最大 Body 横截面积”
    # 一定比例的 Body，用来抑制螺钉/电阻把包络外扩。
    "SLICE_MIN_CROSS_AREA_REL": 0.055,

    # 同时要求切片候选 Body 的横截面积至少达到“整体最大横截面积”的一定比例。
    # 这样可过滤孤立螺钉/小电阻，但能保留镜筒、法兰、后连接柱。
    "SLICE_MIN_OVERALL_CROSS_AREA_RATIO": 0.025,

    # 只有横截面足够大的 Body，其起止位置才作为“候选台阶边界”。
    # 这可避免 277 个 Body 产生数百个无意义的小边界。
    "BOUNDARY_BODY_CROSS_AREA_RATIO": 0.020,

    # 轮廓贡献度筛选：仅用于轴评分和调试，不再作为截面扫描的硬过滤。
    "BODY_IMPORTANCE_KEEP_THRESHOLD": 0.115,
    "BODY_IMPORTANCE_TOP_COUNT": 120,
    "BODY_IMPORTANCE_VOLUME_WEIGHT": 0.18,
    "BODY_IMPORTANCE_AREA_WEIGHT": 0.38,
    "BODY_IMPORTANCE_SPAN_WEIGHT": 0.18,
    "BODY_IMPORTANCE_EXTREMA_WEIGHT": 0.26,

    # 很短的段只有在和邻段轮廓也很相似时才合并；
    # 若截面变化很大，即使只有 0.5~1 mm 也作为真实法兰/台阶保留。
    "SHORT_SEGMENT_MERGE_DIFF_MAX": 0.16,

    # 轴评分中“主要 Body 沿轴分散”的权重。V4 以截面轮廓为主，
    # 因此这里只做轻量辅助，避免误伤同轴镜筒结构。
    "AXIS_DISTRIBUTION_SCORE_WEIGHT": 0.55,

    # Body 起止位置聚类容差。相差很小的端面视为同一个台阶位置。
    "BODY_BOUNDARY_MERGE_TOL_MM": 0.30,
    "BODY_BOUNDARY_MERGE_TOL_RATIO": 0.007,

    # 相邻切片在宽/高变化小于该阈值时合并。
    "BODY_PROFILE_CHANGE_REL": 0.070,
    "BODY_PROFILE_CENTER_TOL_RATIO": 0.035,

    # 小于该长度的孤立特征段会优先并入相邻段，避免输出大量碎片尺寸。
    "BODY_MIN_SEGMENT_MM": 0.55,
    "BODY_MIN_SEGMENT_RATIO": 0.012,

    # 用 bbox 截面推断“圆柱状段”。仅用于示意图，不宣称真实 BREP 类型。
    "INFER_CYLINDER_ASPECT_TOL": 0.16,
    "INFER_CYLINDER_MAX_AREA_RATIO": 0.78,

    # V3 默认不依赖 Face；Face API 可继续保留在文件中作为以后增强项。
    "FEATURE_EXTRACTION_MODE": "BODY_PROFILE_V4",

    # 将进度信息输出到 stderr，不影响 stdout 最后一行 JSON。
    "VERBOSE_STDERR": True,

    # 输出调试 JSON（便于调阈值）
    "SAVE_DEBUG_JSON": True,
}

AXES = ("X", "Y", "Z")
AXIS_INDEX = {"X": 0, "Y": 1, "Z": 2}


# ============================================================
# 通用辅助函数
# ============================================================

def clamp(v, lo, hi):
    return max(lo, min(hi, v))


def safe_float(v, default=0.0):
    try:
        return float(v)
    except Exception:
        return default


def com_get(obj, name, default=None):
    """兼容 pywin32 中“属性/无参方法”两种暴露方式。"""
    try:
        value = getattr(obj, name)
        if callable(value):
            return value()
        return value
    except Exception:
        return default


def com_call(obj, name, *args, default=None):
    try:
        fn = getattr(obj, name)
        return fn(*args)
    except Exception:
        return default


def log_progress(message):
    """进度写到 stderr，避免破坏 stdout 的 JSON 接口。"""
    if CONFIG.get("VERBOSE_STDERR", False):
        try:
            print(f"[SolidWorks] {message}", file=sys.stderr, flush=True)
        except Exception:
            pass


def connect_solidworks():
    """
    连接当前 SolidWorks，并尽量为 pywin32 建立强类型包装。

    背景：late-bound Dispatch 在处理 GetBodies2/GetFaces 这类返回
    SAFEARRAY(IDispatch) 的接口时，某些 SolidWorks/Python 组合会在
    pywin32 的 GetTypeAttr 阶段非常慢甚至看起来“卡死”。

    这里从已经成功连接的 SolidWorks 对象读取其实际 TypeLib，
    让 pywin32 按当前安装版本生成缓存，然后重新包装同一个 COM 实例。
    不需要用户手工知道 SolidWorks 的版本号。
    """
    pythoncom.CoInitialize()
    log_progress("正在连接 SolidWorks...")

    raw_app = win32com.client.Dispatch("SldWorks.Application")

    if not CONFIG.get("PREPARE_COM_TYPELIB", True):
        return raw_app

    try:
        module_name = type(raw_app).__module__
        if module_name.startswith("win32com.gen_py"):
            log_progress("已检测到 SolidWorks COM 强类型缓存。")
            return raw_app
    except Exception:
        pass

    try:
        log_progress("首次准备 SolidWorks COM 类型缓存；第一次可能需要几秒到几十秒...")
        type_info = raw_app._oleobj_.GetTypeInfo()
        type_lib, _ = type_info.GetContainingTypeLib()

        # 直接从正在运行实例的 TypeLib 生成，避免硬编码版本号。
        win32com.client.gencache.EnsureModuleForTypelibInterface(
            type_lib,
            bForDemand=False,
        )

        # 缓存生成后重新包装同一 COM 对象。
        typed_app = win32com.client.Dispatch(raw_app._oleobj_)
        log_progress("SolidWorks COM 类型缓存准备完成。")
        return typed_app
    except Exception as e:
        # 类型缓存失败不应让原有截图/总包络功能失效。
        log_progress(f"COM 类型缓存未能生成，将使用兼容模式继续：{e}")
        return raw_app


def normalize_box6(box):
    """把 [x1,y1,z1,x2,y2,z2] 规范成 min/max，单位保持不变。"""
    if not box or len(box) < 6:
        return None
    vals = [safe_float(box[i]) for i in range(6)]
    return [
        min(vals[0], vals[3]),
        min(vals[1], vals[4]),
        min(vals[2], vals[5]),
        max(vals[0], vals[3]),
        max(vals[1], vals[4]),
        max(vals[2], vals[5]),
    ]


def m_box_to_mm(box):
    b = normalize_box6(box)
    if not b:
        return None
    return [v * 1000.0 for v in b]


def box_min(box_mm, axis):
    return box_mm[AXIS_INDEX[axis]]


def box_max(box_mm, axis):
    return box_mm[AXIS_INDEX[axis] + 3]


def box_len(box_mm, axis):
    return max(0.0, box_max(box_mm, axis) - box_min(box_mm, axis))


def other_axes(axis):
    return [a for a in AXES if a != axis]


def vec_axis_name(vx, vy, vz, align_cos=None):
    """向量最接近哪个坐标轴；不够轴向则返回 None。"""
    align_cos = CONFIG["AXIS_ALIGN_COS"] if align_cos is None else align_cos
    vals = [abs(vx), abs(vy), abs(vz)]
    i = max(range(3), key=lambda k: vals[k])
    if vals[i] < align_cos:
        return None
    return AXES[i]


def load_font(size, bold=False):
    size = max(10, int(size))
    candidates = []
    if os.name == "nt":
        win_fonts = os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts")
        if bold:
            candidates += [
                os.path.join(win_fonts, "msyhbd.ttc"),
                os.path.join(win_fonts, "simhei.ttf"),
                os.path.join(win_fonts, "arialbd.ttf"),
                os.path.join(win_fonts, "seguisb.ttf"),
            ]
        candidates += [
            os.path.join(win_fonts, "msyh.ttc"),
            os.path.join(win_fonts, "msyhbd.ttc"),
            os.path.join(win_fonts, "simhei.ttf"),
            os.path.join(win_fonts, "segoeui.ttf"),
            os.path.join(win_fonts, "arial.ttf"),
        ]
    candidates += ["msyh.ttc", "simhei.ttf", "arialbd.ttf" if bold else "arial.ttf", "segoeui.ttf"]

    for fn in candidates:
        try:
            return ImageFont.truetype(fn, size)
        except Exception:
            continue
    return ImageFont.load_default()


def text_size(draw, text, font):
    try:
        b = draw.textbbox((0, 0), text, font=font)
        return b[2] - b[0], b[3] - b[1]
    except Exception:
        try:
            return font.getlength(text), getattr(font, "size", 16)
        except Exception:
            return len(text) * 10, 18


def draw_dashed_line(draw, p1, p2, fill, width=2, dash=10, gap=7):
    x1, y1 = p1
    x2, y2 = p2
    dx, dy = x2 - x1, y2 - y1
    length = math.hypot(dx, dy)
    if length < 1e-6:
        return
    ux, uy = dx / length, dy / length
    d = 0.0
    while d < length:
        e = min(length, d + dash)
        draw.line([(x1 + ux * d, y1 + uy * d), (x1 + ux * e, y1 + uy * e)], fill=fill, width=width)
        d += dash + gap


def draw_arrow_head(draw, tip, direction, fill, size=12, width=2):
    """direction 是箭头从 tip 指向“箭身”的方向。"""
    dx, dy = direction
    l = math.hypot(dx, dy)
    if l < 1e-6:
        return
    dx, dy = dx / l, dy / l
    px, py = -dy, dx
    p1 = (tip[0] + dx * size + px * size * 0.45, tip[1] + dy * size + py * size * 0.45)
    p2 = (tip[0] + dx * size - px * size * 0.45, tip[1] + dy * size - py * size * 0.45)
    draw.line([tip, p1], fill=fill, width=width)
    draw.line([tip, p2], fill=fill, width=width)


# ============================================================
# SolidWorks 几何提取
# ============================================================

def get_part_bodies(swModel):
    """
    获取 Part 的实体。

    优先走单实体 IBodyObject2 / Body，避免一上来就让 pywin32
    展开 GetBodies2 返回的 COM 对象数组。对于导入 STEP 后形成的
    单实体 SLDPRT，这条路径通常最稳定。

    多实体零件才回退到 GetBodies2。若 COM 层仍不兼容，则返回空列表，
    后续会自动退化为普通总包络，而不是让整个脚本失败。
    """
    log_progress("正在读取零件实体...")

    if CONFIG.get("PREFER_SINGLE_BODY_API", True):
        for api_name in ("IBodyObject2", "Body"):
            try:
                fn = getattr(swModel, api_name)
                body = fn() if callable(fn) else fn
                if body is not None:
                    log_progress(f"已通过 {api_name} 获取单实体。")
                    return [body]
            except Exception:
                pass

    if not CONFIG.get("ALLOW_GETBODIES2_FALLBACK", True):
        log_progress("未取得单实体；已禁用 GetBodies2 回退，将使用普通包络。")
        return []

    # swSolidBody = 0
    for visible_only in (True, False):
        try:
            log_progress(f"尝试 GetBodies2(0, {visible_only})...")
            bodies = swModel.GetBodies2(0, visible_only)
            if bodies is None:
                continue
            try:
                result = list(bodies)
            except TypeError:
                result = [bodies]
            if result:
                log_progress(f"GetBodies2 成功，取得 {len(result)} 个实体。")
                return result
        except Exception as e:
            log_progress(f"GetBodies2(0, {visible_only}) 失败：{e}")

    log_progress("未能读取实体，特征包络将退化为总包络。")
    return []


def extract_face_records(swModel, overall_box_mm):
    """
    提取：
      1) 所有可用 face 的近似包围盒与面积
      2) 与 XYZ 近似平行的 planar face
      3) 与 XYZ 近似同轴的 cylinder face

    返回 face_records, planar_candidates, cylinders
    """
    face_records = []
    planar_candidates = {a: [] for a in AXES}
    cylinders = {a: [] for a in AXES}

    global_cross_area = {
        "X": max(box_len(overall_box_mm, "Y") * box_len(overall_box_mm, "Z"), 1e-9),
        "Y": max(box_len(overall_box_mm, "X") * box_len(overall_box_mm, "Z"), 1e-9),
        "Z": max(box_len(overall_box_mm, "X") * box_len(overall_box_mm, "Y"), 1e-9),
    }

    bodies = get_part_bodies(swModel)

    for body_index, body in enumerate(bodies):
        # 优先用链式拓扑遍历，避免 GetFaces 一次返回大量 COM 对象数组。
        faces = []
        try:
            face = body.GetFirstFace()
        except Exception:
            face = com_call(body, "GetFirstFace", default=None)

        guard = 0
        while face is not None and guard < 100000:
            faces.append(face)
            try:
                face = face.GetNextFace()
            except Exception:
                face = com_call(face, "GetNextFace", default=None)
            guard += 1

        # 个别版本/对象如果链式接口不可用，再尝试 GetFaces。
        if not faces:
            try:
                raw_faces = body.GetFaces()
                if raw_faces:
                    faces = list(raw_faces)
            except Exception as e:
                log_progress(f"Body {body_index}: 无法读取 Face：{e}")
                continue

        log_progress(f"Body {body_index}: 读取到 {len(faces)} 个 Face。")

        for face_index, face in enumerate(faces):
            raw_box = com_call(face, "GetBox", default=None)
            fb = m_box_to_mm(raw_box)
            if not fb:
                continue

            area_m2 = com_get(face, "GetArea", 0.0)
            area_mm2 = max(0.0, safe_float(area_m2) * 1e6)

            record = {
                "body_index": body_index,
                "face_index": face_index,
                "box": fb,
                "area": area_mm2,
                "surface_type": "other",
            }

            surf = com_call(face, "GetSurface", default=None)
            if surf is None:
                surf = com_get(face, "GetSurface", None)

            plane_added = False
            if surf is not None:
                is_plane = bool(com_call(surf, "IsPlane", default=False))
                if is_plane:
                    record["surface_type"] = "plane"
                    pp = com_get(surf, "PlaneParams", None)
                    if pp and len(pp) >= 6:
                        nx, ny, nz = safe_float(pp[0]), safe_float(pp[1]), safe_float(pp[2])
                        axis = vec_axis_name(nx, ny, nz)
                        if axis:
                            ai = AXIS_INDEX[axis]
                            pos = safe_float(pp[3 + ai]) * 1000.0
                            u_axis, v_axis = other_axes(axis)
                            ui, vi = AXIS_INDEX[u_axis], AXIS_INDEX[v_axis]
                            planar_candidates[axis].append({
                                "pos": pos,
                                "area": area_mm2,
                                "box": fb,
                                "u_min": fb[ui],
                                "u_max": fb[ui + 3],
                                "v_min": fb[vi],
                                "v_max": fb[vi + 3],
                                "source": "plane_params",
                            })
                            plane_added = True

                is_cylinder = bool(com_call(surf, "IsCylinder", default=False))
                if is_cylinder:
                    record["surface_type"] = "cylinder"
                    cp = com_get(surf, "CylinderParams", None)
                    if cp and len(cp) >= 7:
                        ox, oy, oz = [safe_float(cp[i]) * 1000.0 for i in range(3)]
                        axv = [safe_float(cp[i]) for i in range(3, 6)]
                        radius = abs(safe_float(cp[6]) * 1000.0)
                        axis = vec_axis_name(axv[0], axv[1], axv[2])
                        if axis and radius > 0:
                            ai = AXIS_INDEX[axis]
                            u_axis, v_axis = other_axes(axis)
                            ui, vi = AXIS_INDEX[u_axis], AXIS_INDEX[v_axis]
                            origin = [ox, oy, oz]
                            cylinders[axis].append({
                                "axis": axis,
                                "axis_min": fb[ai],
                                "axis_max": fb[ai + 3],
                                "center_u": origin[ui],
                                "center_v": origin[vi],
                                "radius": radius,
                                "area": area_mm2,
                                "box": fb,
                            })

            # Surface 接口失败时，以 face bbox 极薄作为 planar fallback。
            if not plane_added:
                lengths = [fb[i + 3] - fb[i] for i in range(3)]
                ai = min(range(3), key=lambda i: lengths[i])
                axis = AXES[ai]
                # 容差不使用过小绝对值，因为 GetBox 本身是 approximate。
                thin_tol = max(0.12, box_len(overall_box_mm, axis) * 0.002)
                if lengths[ai] <= thin_tol:
                    u_axis, v_axis = other_axes(axis)
                    ui, vi = AXIS_INDEX[u_axis], AXIS_INDEX[v_axis]
                    planar_candidates[axis].append({
                        "pos": 0.5 * (fb[ai] + fb[ai + 3]),
                        "area": area_mm2,
                        "box": fb,
                        "u_min": fb[ui],
                        "u_max": fb[ui + 3],
                        "v_min": fb[vi],
                        "v_max": fb[vi + 3],
                        "source": "bbox_fallback",
                    })

            # 预计算三个方向的面积占比，便于后面做稳健过滤
            record["area_ratio_x"] = area_mm2 / global_cross_area["X"]
            record["area_ratio_y"] = area_mm2 / global_cross_area["Y"]
            record["area_ratio_z"] = area_mm2 / global_cross_area["Z"]
            face_records.append(record)

    return face_records, planar_candidates, cylinders


def merge_planar_candidates(planar_candidates, overall_box_mm):
    """把多个共面/近共面的 face 合并为一个“主要平面候选”。"""
    merged = {a: [] for a in AXES}
    tol = CONFIG["MERGE_PLANE_TOL_MM"]

    cross_area = {
        "X": max(box_len(overall_box_mm, "Y") * box_len(overall_box_mm, "Z"), 1e-9),
        "Y": max(box_len(overall_box_mm, "X") * box_len(overall_box_mm, "Z"), 1e-9),
        "Z": max(box_len(overall_box_mm, "X") * box_len(overall_box_mm, "Y"), 1e-9),
    }

    for axis in AXES:
        axis_min_v = box_min(overall_box_mm, axis)
        axis_max_v = box_max(overall_box_mm, axis)
        items = [x for x in planar_candidates[axis] if axis_min_v - 1.0 <= x["pos"] <= axis_max_v + 1.0]
        items.sort(key=lambda x: x["pos"])

        groups = []
        for item in items:
            if not groups:
                groups.append([item])
                continue
            g = groups[-1]
            wsum = sum(max(1e-6, p["area"]) for p in g)
            gpos = sum(p["pos"] * max(1e-6, p["area"]) for p in g) / wsum
            if abs(item["pos"] - gpos) <= tol:
                g.append(item)
            else:
                groups.append([item])

        out = []
        for g in groups:
            area = sum(max(0.0, p["area"]) for p in g)
            weights = [max(1e-6, p["area"]) for p in g]
            wsum = sum(weights)
            pos = sum(p["pos"] * w for p, w in zip(g, weights)) / wsum
            area_ratio = area / cross_area[axis]
            out.append({
                "pos": pos,
                "area": area,
                "area_ratio": area_ratio,
                "u_min": min(p["u_min"] for p in g),
                "u_max": max(p["u_max"] for p in g),
                "v_min": min(p["v_min"] for p in g),
                "v_max": max(p["v_max"] for p in g),
                "count": len(g),
                "source": "merged",
            })
        merged[axis] = out

    return merged


def score_feature_axis(merged_planes, cylinders, overall_box_mm):
    forced = str(CONFIG.get("FEATURE_AXIS", "AUTO")).upper()
    if forced in AXES:
        return forced, {a: 0.0 for a in AXES}

    scores = {}
    for axis in AXES:
        total_len = max(box_len(overall_box_mm, axis), 1e-9)
        min_step = max(CONFIG["MIN_STEP_MM"], total_len * CONFIG["MIN_STEP_RATIO"])
        lo, hi = box_min(overall_box_mm, axis), box_max(overall_box_mm, axis)

        sig = [
            p for p in merged_planes[axis]
            if p["area_ratio"] >= CONFIG["MIN_PLANE_AREA_RATIO"]
            and lo + min_step * 0.6 < p["pos"] < hi - min_step * 0.6
        ]

        # 去掉彼此非常近的候选，仅用于评分
        compact = []
        for p in sorted(sig, key=lambda x: x["pos"]):
            if not compact or p["pos"] - compact[-1]["pos"] >= min_step:
                compact.append(p)
            elif p["area_ratio"] > compact[-1]["area_ratio"]:
                compact[-1] = p

        min_other = min(box_len(overall_box_mm, a) for a in other_axes(axis))
        big_cyls = [
            c for c in cylinders[axis]
            if c["radius"] >= max(0.5, min_other * CONFIG["MIN_CYL_RADIUS_RATIO"])
        ]

        # “有多个大平面 + 有轴向大圆柱 + 轴向有足够跨度” 更可能是层级/落差方向。
        plane_score = sum(min(1.5, p["area_ratio"] * 2.0) for p in compact)
        cyl_score = min(2.0, len(big_cyls) * 0.55)
        count_score = len(compact) * 1.35
        span_score = min(1.0, total_len / max(box_len(overall_box_mm, a) for a in AXES)) * 0.35
        scores[axis] = count_score + plane_score + cyl_score + span_score

    best = max(AXES, key=lambda a: scores[a])
    return best, scores


def plane_boundary_candidates(axis, merged_planes, cylinders, overall_box_mm):
    """生成主要分段边界；含外包络边界、主要平面和大圆柱端点。"""
    lo, hi = box_min(overall_box_mm, axis), box_max(overall_box_mm, axis)
    total_len = max(hi - lo, 1e-9)
    min_step = max(CONFIG["MIN_STEP_MM"], total_len * CONFIG["MIN_STEP_RATIO"])

    candidates = [
        {"pos": lo, "score": 999.0, "kind": "outer"},
        {"pos": hi, "score": 999.0, "kind": "outer"},
    ]

    for p in merged_planes[axis]:
        if p["area_ratio"] < CONFIG["MIN_PLANE_AREA_RATIO"]:
            continue
        if lo + min_step * 0.45 < p["pos"] < hi - min_step * 0.45:
            candidates.append({
                "pos": p["pos"],
                "score": 1.5 + min(4.0, p["area_ratio"] * 5.0),
                "kind": "plane",
                "plane": p,
            })

    min_other = min(box_len(overall_box_mm, a) for a in other_axes(axis))
    for c in cylinders[axis]:
        if c["radius"] < max(0.5, min_other * CONFIG["MIN_CYL_RADIUS_RATIO"]):
            continue
        for pos in (c["axis_min"], c["axis_max"]):
            if lo + min_step * 0.45 < pos < hi - min_step * 0.45:
                candidates.append({
                    "pos": pos,
                    "score": 1.1 + min(2.5, c["radius"] / max(min_other, 1e-9) * 3.0),
                    "kind": "cylinder_end",
                    "cylinder": c,
                })

    candidates.sort(key=lambda x: x["pos"])

    # 近距离边界合并：保留分数高的。
    compact = []
    for c in candidates:
        if not compact:
            compact.append(c)
            continue
        if c["pos"] - compact[-1]["pos"] < min_step:
            prev = compact[-1]
            if prev["kind"] == "outer":
                continue
            if c["kind"] == "outer" or c["score"] > prev["score"]:
                compact[-1] = c
        else:
            compact.append(c)

    # 确保外边界没有因合并逻辑丢掉
    if abs(compact[0]["pos"] - lo) > 1e-6:
        compact.insert(0, {"pos": lo, "score": 999.0, "kind": "outer"})
    if abs(compact[-1]["pos"] - hi) > 1e-6:
        compact.append({"pos": hi, "score": 999.0, "kind": "outer"})

    # 限制最多分段数：删掉内部“最不重要”的边界。
    max_boundaries = max(2, int(CONFIG["MAX_FEATURE_SEGMENTS"]) + 1)
    while len(compact) > max_boundaries:
        removable = []
        for i in range(1, len(compact) - 1):
            left = compact[i]["pos"] - compact[i - 1]["pos"]
            right = compact[i + 1]["pos"] - compact[i]["pos"]
            spacing_bonus = min(left, right) / total_len
            importance = compact[i]["score"] + spacing_bonus * 0.8
            removable.append((importance, i))
        _, idx = min(removable, key=lambda x: x[0])
        compact.pop(idx)

    return compact


def section_extent_at(axis, mid_pos, face_records, overall_box_mm):
    """在某轴向位置，根据跨过该位置的较大 face bbox 估算简化截面包络。"""
    ai = AXIS_INDEX[axis]
    u_axis, v_axis = other_axes(axis)
    ui, vi = AXIS_INDEX[u_axis], AXIS_INDEX[v_axis]
    global_cross = max(box_len(overall_box_mm, u_axis) * box_len(overall_box_mm, v_axis), 1e-9)
    min_area = global_cross * CONFIG["SECTION_FACE_MIN_AREA_RATIO"]

    selected = []
    pad = max(0.15, box_len(overall_box_mm, axis) * 0.002)
    for fr in face_records:
        b = fr["box"]
        if b[ai] - pad <= mid_pos <= b[ai + 3] + pad and fr["area"] >= min_area:
            selected.append(fr)

    if not selected:
        # 放宽过滤再试一次
        for fr in face_records:
            b = fr["box"]
            if b[ai] - pad <= mid_pos <= b[ai + 3] + pad:
                selected.append(fr)

    if not selected:
        return {
            "u_min": overall_box_mm[ui],
            "u_max": overall_box_mm[ui + 3],
            "v_min": overall_box_mm[vi],
            "v_max": overall_box_mm[vi + 3],
        }

    return {
        "u_min": min(fr["box"][ui] for fr in selected),
        "u_max": max(fr["box"][ui + 3] for fr in selected),
        "v_min": min(fr["box"][vi] for fr in selected),
        "v_max": max(fr["box"][vi + 3] for fr in selected),
    }


def classify_segment_shape(axis, seg, cylinders, overall_box_mm):
    u_axis, v_axis = other_axes(axis)
    sec_u = max(1e-9, seg["u_max"] - seg["u_min"])
    sec_v = max(1e-9, seg["v_max"] - seg["v_min"])
    min_other = min(box_len(overall_box_mm, u_axis), box_len(overall_box_mm, v_axis))
    seg_len = max(1e-9, seg["end"] - seg["start"])

    best = None
    best_score = -1.0
    for c in cylinders[axis]:
        overlap = max(0.0, min(seg["end"], c["axis_max"]) - max(seg["start"], c["axis_min"]))
        overlap_ratio = overlap / seg_len
        if overlap_ratio < 0.52:
            continue
        if c["radius"] < max(0.5, min_other * CONFIG["MIN_CYL_RADIUS_RATIO"]):
            continue

        dia = 2.0 * c["radius"]
        err_u = abs(dia - sec_u) / max(sec_u, dia, 1e-9)
        err_v = abs(dia - sec_v) / max(sec_v, dia, 1e-9)
        match_err = 0.5 * (err_u + err_v)
        if match_err > CONFIG["CYL_SECTION_MATCH_TOL"]:
            continue

        score = overlap_ratio * 2.0 + c["radius"] / max(min_other, 1e-9) - match_err
        if score > best_score:
            best_score = score
            best = c

    if best:
        return {
            "shape": "cylinder",
            "radius": best["radius"],
            "center_u": best["center_u"],
            "center_v": best["center_v"],
        }
    return {"shape": "box"}


def build_feature_segments(axis, boundaries, face_records, cylinders, overall_box_mm):
    segs = []
    for i in range(len(boundaries) - 1):
        start = boundaries[i]["pos"]
        end = boundaries[i + 1]["pos"]
        if end <= start:
            continue
        mid = 0.5 * (start + end)
        ext = section_extent_at(axis, mid, face_records, overall_box_mm)
        seg = {
            "start": start,
            "end": end,
            "length": end - start,
            **ext,
        }
        seg.update(classify_segment_shape(axis, seg, cylinders, overall_box_mm))
        segs.append(seg)

    # 合并几何几乎一样的相邻段，减少“伪台阶”。
    if not segs:
        return []

    merged = [segs[0]]
    u_axis, v_axis = other_axes(axis)
    center_tol = min(box_len(overall_box_mm, u_axis), box_len(overall_box_mm, v_axis)) * CONFIG["MERGE_SECTION_CENTER_TOL_RATIO"]

    def similar(a, b):
        if a["shape"] != b["shape"]:
            return False
        if a["shape"] == "cylinder":
            rr = abs(a["radius"] - b["radius"]) / max(a["radius"], b["radius"], 1e-9)
            cu = abs(a["center_u"] - b["center_u"])
            cv = abs(a["center_v"] - b["center_v"])
            return rr <= CONFIG["MERGE_SECTION_REL_TOL"] and cu <= center_tol and cv <= center_tol
        aw, ah = a["u_max"] - a["u_min"], a["v_max"] - a["v_min"]
        bw, bh = b["u_max"] - b["u_min"], b["v_max"] - b["v_min"]
        rw = abs(aw - bw) / max(aw, bw, 1e-9)
        rh = abs(ah - bh) / max(ah, bh, 1e-9)
        acu, acv = 0.5 * (a["u_min"] + a["u_max"]), 0.5 * (a["v_min"] + a["v_max"])
        bcu, bcv = 0.5 * (b["u_min"] + b["u_max"]), 0.5 * (b["v_min"] + b["v_max"])
        return rw <= CONFIG["MERGE_SECTION_REL_TOL"] and rh <= CONFIG["MERGE_SECTION_REL_TOL"] and abs(acu - bcu) <= center_tol and abs(acv - bcv) <= center_tol

    for seg in segs[1:]:
        prev = merged[-1]
        if similar(prev, seg):
            prev["end"] = seg["end"]
            prev["length"] = prev["end"] - prev["start"]
            # 稍微扩大，保证合并后包络不漏
            prev["u_min"] = min(prev["u_min"], seg["u_min"])
            prev["u_max"] = max(prev["u_max"], seg["u_max"])
            prev["v_min"] = min(prev["v_min"], seg["v_min"])
            prev["v_max"] = max(prev["v_max"], seg["v_max"])
        else:
            merged.append(seg)

    # 赋予工程展示名称
    if merged:
        cross_areas = [(s["u_max"] - s["u_min"]) * (s["v_max"] - s["v_min"]) for s in merged]
        body_idx = max(range(len(merged)), key=lambda i: cross_areas[i])
        cyl_no = 0
        step_no = 0
        for i, s in enumerate(merged):
            if i == body_idx and s["shape"] == "box":
                s["name"] = "主体段"
            elif s["shape"] == "cylinder":
                cyl_no += 1
                s["name"] = f"圆柱段{cyl_no}"
            else:
                step_no += 1
                s["name"] = "法兰/台阶段" if step_no == 1 else f"台阶段{step_no}"

    return merged



# ============================================================
# V3：Body Bounding Box 特征包络
# ============================================================

def bbox_volume_mm3(box_mm):
    if not box_mm:
        return 0.0
    return max(0.0, box_len(box_mm, "X") * box_len(box_mm, "Y") * box_len(box_mm, "Z"))


def extract_body_records(swModel, overall_box_mm):
    """
    V4：读取每一个 Solid Body 的 Bounding Box，并提前计算“外形贡献度”。

    重要变化：不再把 bbox 体积作为唯一重要性依据。薄壁镜筒虽然实体体积小，
    但投影截面积大、轴向凸出明显，因此仍应保留为外形特征。
    """
    bodies = get_part_bodies(swModel)
    records = []
    overall_vol = max(bbox_volume_mm3(overall_box_mm), 1e-9)
    overall_dims = {a: max(box_len(overall_box_mm, a), 1e-9) for a in AXES}

    log_progress(f"V4 Body-Profile：准备读取 {len(bodies)} 个 Solid Body 的包围盒...")

    extrema_tol = max(0.20, max(overall_dims.values()) * 0.006)

    for i, body in enumerate(bodies):
        raw = None
        try:
            raw = body.GetBodyBox()
        except Exception:
            raw = com_get(body, "GetBodyBox", None)
        if not raw:
            try:
                raw = body.GetBox()
            except Exception:
                raw = com_get(body, "GetBox", None)

        bb = m_box_to_mm(raw)
        if not bb:
            continue

        lengths = {a: max(0.0, box_len(bb, a)) for a in AXES}
        if max(lengths.values()) <= 1e-6:
            continue

        vol = lengths["X"] * lengths["Y"] * lengths["Z"]
        norm = {a: lengths[a] / overall_dims[a] for a in AXES}
        sorted_norm = sorted(norm.values(), reverse=True)

        projected_area_ratio = {}
        for axis in AXES:
            u_axis, v_axis = other_axes(axis)
            body_cross = lengths[u_axis] * lengths[v_axis]
            full_cross = overall_dims[u_axis] * overall_dims[v_axis]
            projected_area_ratio[axis] = body_cross / max(full_cross, 1e-9)

        max_projected_area_ratio = max(projected_area_ratio.values())
        max_span_ratio = max(norm.values())

        # 是否明显参与整体最外轮廓。端部镜筒/后凸台通常会命中该条件。
        touches = 0
        for axis in AXES:
            if abs(box_min(bb, axis) - box_min(overall_box_mm, axis)) <= extrema_tol:
                touches += 1
            if abs(box_max(bb, axis) - box_max(overall_box_mm, axis)) <= extrema_tol:
                touches += 1
        extrema_score = min(1.0, touches / 2.0)

        # 各分量做温和归一化，不让“薄壁体积小”直接失去资格。
        volume_score = min(1.0, (vol / overall_vol) / 0.08)
        area_score = min(1.0, max_projected_area_ratio / 0.65)
        span_score = min(1.0, max_span_ratio / 0.85)
        importance = (
            CONFIG["BODY_IMPORTANCE_VOLUME_WEIGHT"] * volume_score
            + CONFIG["BODY_IMPORTANCE_AREA_WEIGHT"] * area_score
            + CONFIG["BODY_IMPORTANCE_SPAN_WEIGHT"] * span_score
            + CONFIG["BODY_IMPORTANCE_EXTREMA_WEIGHT"] * extrema_score
        )

        records.append({
            "body_index": i,
            "box": bb,
            "lengths": lengths,
            "bbox_volume": vol,
            "bbox_volume_ratio": vol / overall_vol,
            "norm_dims": norm,
            "second_dim_ratio": sorted_norm[1],
            "third_dim_ratio": sorted_norm[2],
            "center": {
                a: 0.5 * (box_min(bb, a) + box_max(bb, a))
                for a in AXES
            },
            "projected_area_ratio": projected_area_ratio,
            "max_projected_area_ratio": max_projected_area_ratio,
            "max_span_ratio": max_span_ratio,
            "touches_outer_faces": touches,
            "extrema_score": extrema_score,
            "importance": importance,
        })

    log_progress(f"V4 Body-Profile：有效 Body Box {len(records)} 个。")
    return records


def select_significant_bodies(body_records, overall_box_mm):
    """
    V4：这里只挑出“高贡献 Body”用于轴向分布评分和 debug。

    真正截面扫描使用全部 Body，再在每个切片内按横截面积过滤；因此镜筒不会因为
    bbox 体积较小而提前被永久剔除。
    """
    if not body_records:
        return []

    threshold = CONFIG["BODY_IMPORTANCE_KEEP_THRESHOLD"]
    kept = [r for r in body_records if r.get("importance", 0.0) >= threshold]

    # 兼容旧的尺寸规则，确保大而扁的法兰/镜头座不会漏掉。
    for r in body_records:
        by_volume = r["bbox_volume_ratio"] >= CONFIG["BODY_MIN_BBOX_VOLUME_RATIO"]
        by_shape = (
            r["second_dim_ratio"] >= CONFIG["BODY_MIN_SECOND_DIM_RATIO"]
            and r["third_dim_ratio"] >= CONFIG["BODY_MIN_THIRD_DIM_RATIO"]
        )
        by_area = r.get("max_projected_area_ratio", 0.0) >= 0.08
        by_extrema = r.get("extrema_score", 0.0) > 0 and r.get("max_projected_area_ratio", 0.0) >= 0.035
        if by_volume or by_shape or by_area or by_extrema:
            kept.append(r)

    # 去重并按贡献度优先。
    uniq = {r["body_index"]: r for r in kept}
    kept = list(uniq.values())
    if len(kept) < min(6, len(body_records)):
        kept = sorted(body_records, key=lambda r: r.get("importance", 0.0), reverse=True)[:min(16, len(body_records))]

    max_count = int(CONFIG.get("BODY_IMPORTANCE_TOP_COUNT", CONFIG["BODY_MAX_SIGNIFICANT_COUNT"]))
    kept = sorted(
        kept,
        key=lambda r: (r.get("importance", 0.0), r.get("max_projected_area_ratio", 0.0), r["bbox_volume"]),
        reverse=True,
    )[:max_count]
    kept.sort(key=lambda r: r["body_index"])

    log_progress(f"V4 高贡献 Body：{len(body_records)} -> {len(kept)} 个（仅用于评分/debug；截面扫描仍使用全部 Body）。")
    return kept


def cluster_axis_positions(positions, total_len):
    if not positions:
        return []
    tol = max(
        CONFIG["BODY_BOUNDARY_MERGE_TOL_MM"],
        total_len * CONFIG["BODY_BOUNDARY_MERGE_TOL_RATIO"],
    )
    vals = sorted(float(v) for v in positions)
    groups = [[vals[0]]]
    for v in vals[1:]:
        if v - sum(groups[-1]) / len(groups[-1]) <= tol:
            groups[-1].append(v)
        else:
            groups.append([v])
    return [sum(g) / len(g) for g in groups]


def body_cross_area_ratio_for_axis(record, axis, overall_box_mm):
    u_axis, v_axis = other_axes(axis)
    area = record["lengths"][u_axis] * record["lengths"][v_axis]
    full = max(box_len(overall_box_mm, u_axis) * box_len(overall_box_mm, v_axis), 1e-9)
    return area / full


def slice_extent_from_bodies(axis, mid_pos, scan_bodies, overall_box_mm):
    """
    V4 鲁棒切片包络。

    1) 使用全部 Body，避免薄壁镜筒在全局预筛选阶段被误删；
    2) 在当前切片内按“相对最大横截面积 + 相对整体横截面积”双阈值过滤；
    3) 因此孤立螺钉即使位于模型最外端，也不会形成一个假的特征段。
    """
    ai = AXIS_INDEX[axis]
    u_axis, v_axis = other_axes(axis)
    ui, vi = AXIS_INDEX[u_axis], AXIS_INDEX[v_axis]
    pad = max(0.06, box_len(overall_box_mm, axis) * 0.0012)

    full_cross = max(box_len(overall_box_mm, u_axis) * box_len(overall_box_mm, v_axis), 1e-9)
    abs_cross_threshold = full_cross * CONFIG["SLICE_MIN_OVERALL_CROSS_AREA_RATIO"]

    active = []
    for r in scan_bodies:
        b = r["box"]
        if b[ai] - pad <= mid_pos <= b[ai + 3] + pad:
            cross = max(0.0, (b[ui + 3] - b[ui]) * (b[vi + 3] - b[vi]))
            if cross > 1e-8:
                active.append((r, cross))

    if not active:
        return None

    max_cross = max(c for _, c in active)
    # 如果这一切片最大的 Body 本身都太小，则把它当作螺钉/小电子件噪声。
    if max_cross < abs_cross_threshold:
        return None

    rel_threshold = max_cross * CONFIG["SLICE_MIN_CROSS_AREA_REL"]
    threshold = max(rel_threshold, abs_cross_threshold)
    selected = [(r, c) for r, c in active if c >= threshold]
    if not selected:
        r, c = max(active, key=lambda x: x[1])
        if c < abs_cross_threshold:
            return None
        selected = [(r, c)]

    u_min = min(r["box"][ui] for r, _ in selected)
    u_max = max(r["box"][ui + 3] for r, _ in selected)
    v_min = min(r["box"][vi] for r, _ in selected)
    v_max = max(r["box"][vi + 3] for r, _ in selected)

    return {
        "u_min": u_min,
        "u_max": u_max,
        "v_min": v_min,
        "v_max": v_max,
        "width": max(0.0, u_max - u_min),
        "height": max(0.0, v_max - v_min),
        "center_u": 0.5 * (u_min + u_max),
        "center_v": 0.5 * (v_min + v_max),
        "active_body_count": len(active),
        "selected_body_count": len(selected),
        "max_cross_area": max_cross,
        "selected_body_indices": [r["body_index"] for r, _ in selected],
    }


def body_profile_for_axis(axis, scan_bodies, overall_box_mm):
    """根据 Body 边界建立轴向截面轮廓；Body 只是原始数据，最终特征由轮廓突变决定。"""
    lo, hi = box_min(overall_box_mm, axis), box_max(overall_box_mm, axis)
    total_len = max(hi - lo, 1e-9)

    positions = [lo, hi]
    boundary_area_ratio = CONFIG["BOUNDARY_BODY_CROSS_AREA_RATIO"]
    boundary_body_count = 0
    for r in scan_bodies:
        if body_cross_area_ratio_for_axis(r, axis, overall_box_mm) >= boundary_area_ratio:
            positions += [box_min(r["box"], axis), box_max(r["box"], axis)]
            boundary_body_count += 1

    positions = cluster_axis_positions(positions, total_len)
    positions = [p for p in positions if lo - 1e-6 <= p <= hi + 1e-6]
    if not positions or abs(positions[0] - lo) > 1e-6:
        positions.insert(0, lo)
    else:
        positions[0] = lo
    if abs(positions[-1] - hi) > 1e-6:
        positions.append(hi)
    else:
        positions[-1] = hi

    raw = []
    min_interval = max(0.025, total_len * 0.0008)
    for a, b in zip(positions[:-1], positions[1:]):
        if b - a <= min_interval:
            continue
        mid = 0.5 * (a + b)
        ext = slice_extent_from_bodies(axis, mid, scan_bodies, overall_box_mm)
        if ext is None:
            continue
        raw.append({
            "start": a,
            "end": b,
            "length": b - a,
            **ext,
        })

    log_progress(f"{axis} 轴候选边界来自 {boundary_body_count} 个具外形贡献的 Body。")
    return raw


def profile_segment_difference(a, b, overall_box_mm, axis):
    u_axis, v_axis = other_axes(axis)
    u_full = max(box_len(overall_box_mm, u_axis), 1e-9)
    v_full = max(box_len(overall_box_mm, v_axis), 1e-9)

    rw = abs(a["width"] - b["width"]) / max(a["width"], b["width"], 1e-9)
    rh = abs(a["height"] - b["height"]) / max(a["height"], b["height"], 1e-9)
    cu = abs(a["center_u"] - b["center_u"]) / u_full
    cv = abs(a["center_v"] - b["center_v"]) / v_full
    aa = a["width"] * a["height"]
    ab = b["width"] * b["height"]
    ra = abs(aa - ab) / max(aa, ab, 1e-9)
    return max(rw, rh, ra, cu * 1.4, cv * 1.4)


def merge_two_profile_segments(a, b):
    # 相邻段合并时，使用两段截面的并集，保证示意包络不漏几何。
    out = dict(a)
    out["end"] = b["end"]
    out["length"] = out["end"] - out["start"]
    out["u_min"] = min(a["u_min"], b["u_min"])
    out["u_max"] = max(a["u_max"], b["u_max"])
    out["v_min"] = min(a["v_min"], b["v_min"])
    out["v_max"] = max(a["v_max"], b["v_max"])
    out["width"] = out["u_max"] - out["u_min"]
    out["height"] = out["v_max"] - out["v_min"]
    out["center_u"] = 0.5 * (out["u_min"] + out["u_max"])
    out["center_v"] = 0.5 * (out["v_min"] + out["v_max"])
    out["active_body_count"] = max(a.get("active_body_count", 0), b.get("active_body_count", 0))
    out["selected_body_count"] = max(a.get("selected_body_count", 0), b.get("selected_body_count", 0))
    out["max_cross_area"] = max(a.get("max_cross_area", 0.0), b.get("max_cross_area", 0.0))
    out["selected_body_indices"] = sorted(set(a.get("selected_body_indices", []) + b.get("selected_body_indices", [])))
    return out


def simplify_body_profile(axis, raw_segments, overall_box_mm):
    if not raw_segments:
        return []

    change_tol = CONFIG["BODY_PROFILE_CHANGE_REL"]
    u_axis, v_axis = other_axes(axis)
    center_tol = CONFIG["BODY_PROFILE_CENTER_TOL_RATIO"]
    u_full = max(box_len(overall_box_mm, u_axis), 1e-9)
    v_full = max(box_len(overall_box_mm, v_axis), 1e-9)

    def similar(a, b):
        diff = profile_segment_difference(a, b, overall_box_mm, axis)
        cu = abs(a["center_u"] - b["center_u"]) / u_full
        cv = abs(a["center_v"] - b["center_v"]) / v_full
        return diff <= change_tol and cu <= center_tol and cv <= center_tol

    merged = [dict(raw_segments[0])]
    for seg in raw_segments[1:]:
        if similar(merged[-1], seg):
            merged[-1] = merge_two_profile_segments(merged[-1], seg)
        else:
            merged.append(dict(seg))

    # V4：短段不是自动删除。只有它与相邻轮廓也足够相似时才合并。
    total_len = max(box_len(overall_box_mm, axis), 1e-9)
    min_len = max(CONFIG["BODY_MIN_SEGMENT_MM"], total_len * CONFIG["BODY_MIN_SEGMENT_RATIO"])
    merge_diff_max = CONFIG["SHORT_SEGMENT_MERGE_DIFF_MAX"]
    changed = True
    guard = 0
    while changed and len(merged) > 1 and guard < 80:
        changed = False
        guard += 1
        for i, seg in enumerate(list(merged)):
            if seg["length"] >= min_len:
                continue

            options = []
            if i > 0:
                options.append((profile_segment_difference(merged[i - 1], seg, overall_box_mm, axis), "L"))
            if i < len(merged) - 1:
                options.append((profile_segment_difference(seg, merged[i + 1], overall_box_mm, axis), "R"))
            if not options:
                continue
            best_diff, side = min(options, key=lambda x: x[0])

            # 截面突变大：保留真实薄法兰/台阶。
            if best_diff > merge_diff_max:
                continue

            if side == "L":
                merged[i - 1] = merge_two_profile_segments(merged[i - 1], seg)
                merged.pop(i)
            else:
                merged[i + 1] = merge_two_profile_segments(seg, merged[i + 1])
                merged.pop(i)
            changed = True
            break

    # 若段数仍过多，优先消除“最不明显”的边界；大截面跳变会自然保留。
    max_segments = max(1, int(CONFIG["MAX_FEATURE_SEGMENTS"]))
    while len(merged) > max_segments:
        candidates = []
        for i in range(len(merged) - 1):
            d = profile_segment_difference(merged[i], merged[i + 1], overall_box_mm, axis)
            length_bonus = min(merged[i]["length"], merged[i + 1]["length"]) / total_len
            candidates.append((d + length_bonus * 0.10, i))
        _, i = min(candidates, key=lambda x: x[0])
        merged[i] = merge_two_profile_segments(merged[i], merged[i + 1])
        merged.pop(i + 1)

    return merged


def score_body_profile_axis(axis, segments, overall_box_mm):
    if not segments:
        return -999.0
    if len(segments) == 1:
        return 0.05

    diffs = [
        profile_segment_difference(segments[i], segments[i + 1], overall_box_mm, axis)
        for i in range(len(segments) - 1)
    ]
    sig = [d for d in diffs if d >= CONFIG["BODY_PROFILE_CHANGE_REL"] * 0.95]
    areas = [max(1e-9, s["width"] * s["height"]) for s in segments]
    area_span = (max(areas) - min(areas)) / max(areas)

    # 偏好 3~6 个清晰层级，而不是只有 1 个整体盒体或大量碎片。
    seg_count = len(segments)
    layer_score = min(5, len(sig)) * 1.55
    change_score = sum(min(1.4, d) for d in sig)
    area_score = area_span * 2.6
    useful_count_bonus = 1.2 if 3 <= seg_count <= 6 else (0.5 if seg_count == 2 else 0.0)
    fragmentation_penalty = max(0, seg_count - 6) * 0.45

    # 若两端都比最大主体截面明显更小，通常很像“凸台-主体-镜头”的轴向结构。
    max_area = max(areas)
    end_contrast = 0.0
    if len(areas) >= 3:
        end_contrast = ((1.0 - min(1.0, areas[0] / max_area)) + (1.0 - min(1.0, areas[-1] / max_area))) * 0.55

    return layer_score + change_score + area_score + useful_count_bonus + end_contrast - fragmentation_penalty


def score_body_axis_distribution(axis, significant_bodies, overall_box_mm):
    if len(significant_bodies) < 2:
        return 0.0
    total = max(box_len(overall_box_mm, axis), 1e-9)
    centers = [r["center"][axis] for r in significant_bodies]
    spread = (max(centers) - min(centers)) / total

    weights = [max(r.get("max_projected_area_ratio", 0.0), 0.01) for r in significant_bodies]
    wsum = sum(weights)
    mean = sum(c * w for c, w in zip(centers, weights)) / wsum
    var = sum(w * (c - mean) ** 2 for c, w in zip(centers, weights)) / wsum
    std_norm = math.sqrt(max(0.0, var)) / total

    span_ratios = [r["lengths"][axis] / total for r in significant_bodies]
    avg_span = sum(sr * w for sr, w in zip(span_ratios, weights)) / wsum
    locality = max(0.0, 1.0 - avg_span)

    raw = spread * 3.2 + std_norm * 3.0 + locality * 0.55
    return raw * CONFIG["AXIS_DISTRIBUTION_SCORE_WEIGHT"]


def infer_body_segment_shapes_and_names(axis, segments, overall_box_mm):
    if not segments:
        return segments

    u_axis, v_axis = other_axes(axis)
    overall_cu = 0.5 * (box_min(overall_box_mm, u_axis) + box_max(overall_box_mm, u_axis))
    overall_cv = 0.5 * (box_min(overall_box_mm, v_axis) + box_max(overall_box_mm, v_axis))
    u_full = max(box_len(overall_box_mm, u_axis), 1e-9)
    v_full = max(box_len(overall_box_mm, v_axis), 1e-9)

    areas = [max(1e-9, s["width"] * s["height"]) for s in segments]
    max_area = max(areas)
    body_idx = max(range(len(segments)), key=lambda i: areas[i])

    for i, s in enumerate(segments):
        w, h = max(s["width"], 1e-9), max(s["height"], 1e-9)
        aspect_err = abs(w - h) / max(w, h)
        area_ratio = (w * h) / max_area
        center_err = math.hypot(
            (s["center_u"] - overall_cu) / u_full,
            (s["center_v"] - overall_cv) / v_full,
        )
        centered = center_err <= 0.08
        cylinder_like = (
            i != body_idx
            and aspect_err <= CONFIG["INFER_CYLINDER_ASPECT_TOL"]
            and area_ratio <= CONFIG["INFER_CYLINDER_MAX_AREA_RATIO"]
            and area_ratio >= 0.035
            and centered
        )
        if cylinder_like:
            s["shape"] = "cylinder"
            s["radius"] = 0.5 * min(w, h)
        else:
            s["shape"] = "box"
        s["area_ratio_to_main"] = area_ratio
        s["center_error"] = center_err

    # 判断主体哪一侧更像镜头侧：层级更多、截面更大、轴向长度更长的一侧优先。
    def side_score(indices):
        if not indices:
            return -1.0
        total_len = sum(segments[i]["length"] for i in indices)
        max_ar = max(areas[i] / max_area for i in indices)
        cyl_count = sum(1 for i in indices if segments[i].get("shape") == "cylinder")
        return len(indices) * 0.35 + max_ar * 1.1 + cyl_count * 0.40 + total_len / max(box_len(overall_box_mm, axis), 1e-9) * 0.8

    left = list(range(0, body_idx))
    right = list(range(body_idx + 1, len(segments)))
    lens_side = "L" if side_score(left) >= side_score(right) else "R"

    for i, s in enumerate(segments):
        if i == body_idx:
            s["name"] = "主体段"
            continue

        on_lens_side = (lens_side == "L" and i < body_idx) or (lens_side == "R" and i > body_idx)
        distance_from_body = abs(i - body_idx)

        if on_lens_side:
            # 靠近主体的中等截面通常是镜头座/法兰；更外侧圆柱为镜筒。
            if distance_from_body == 1 and s.get("area_ratio_to_main", 0.0) >= 0.42:
                s["name"] = "镜头座/法兰段"
            elif s.get("shape") == "cylinder":
                s["name"] = "镜头筒段" if distance_from_body >= 2 else "镜头/圆柱段"
            else:
                s["name"] = "镜头台阶段" if distance_from_body >= 2 else "镜头座/法兰段"
        else:
            if s.get("shape") == "cylinder":
                s["name"] = "后凸台段"
            else:
                s["name"] = "后端台阶段"

    return segments


def extract_body_bbox_feature_envelope(swModel, overall_box_mm):
    body_records = extract_body_records(swModel, overall_box_mm)
    significant = select_significant_bodies(body_records, overall_box_mm)

    forced = str(CONFIG.get("FEATURE_AXIS", "AUTO")).upper()
    profiles = {}
    simplified = {}
    axis_scores = {}

    for axis in AXES:
        # V4 的关键：截面扫描使用全部 Body，不再被全局体积筛选绑架。
        raw = body_profile_for_axis(axis, body_records, overall_box_mm)
        simp = simplify_body_profile(axis, raw, overall_box_mm)
        profiles[axis] = raw
        simplified[axis] = simp
        profile_score = score_body_profile_axis(axis, simp, overall_box_mm)
        distribution_score = score_body_axis_distribution(axis, significant, overall_box_mm)
        axis_scores[axis] = profile_score + distribution_score
        log_progress(
            f"{axis} 轴轮廓：原始切片 {len(raw)}，简化段 {len(simp)}，"
            f"轮廓评分 {profile_score:.3f}，辅助堆叠评分 {distribution_score:.3f}，总评分 {axis_scores[axis]:.3f}。"
        )

    if forced in AXES:
        feature_axis = forced
    else:
        feature_axis = max(AXES, key=lambda a: axis_scores[a])

    segments = simplified.get(feature_axis, [])
    segments = infer_body_segment_shapes_and_names(feature_axis, segments, overall_box_mm)

    if not segments:
        u_axis, v_axis = other_axes(feature_axis)
        ui, vi = AXIS_INDEX[u_axis], AXIS_INDEX[v_axis]
        segments = [{
            "start": box_min(overall_box_mm, feature_axis),
            "end": box_max(overall_box_mm, feature_axis),
            "length": box_len(overall_box_mm, feature_axis),
            "u_min": overall_box_mm[ui],
            "u_max": overall_box_mm[ui + 3],
            "v_min": overall_box_mm[vi],
            "v_max": overall_box_mm[vi + 3],
            "width": box_len(overall_box_mm, u_axis),
            "height": box_len(overall_box_mm, v_axis),
            "center_u": 0.5 * (overall_box_mm[ui] + overall_box_mm[ui + 3]),
            "center_v": 0.5 * (overall_box_mm[vi] + overall_box_mm[vi + 3]),
            "shape": "box",
            "name": "主体段",
        }]

    return {
        "extraction_mode": "BODY_PROFILE_V4",
        "feature_axis": feature_axis,
        "axis_scores": axis_scores,
        "segments": segments,
        "body_count": len(body_records),
        "significant_body_count": len(significant),
        "body_records": body_records,
        "significant_body_indices": [r["body_index"] for r in significant],
        "body_profiles_raw": profiles,
        "body_profiles_simplified": simplified,
        "merged_planes": {a: [] for a in AXES},
        "cylinders": {a: [] for a in AXES},
        "face_count": 0,
    }


def extract_feature_envelope(swModel, overall_box_mm):
    """
    V4 默认使用 Body Bounding Box + 轴向截面轮廓作为主算法。

    Body 只提供几何范围；真正的“镜筒 / 法兰 / 主体 / 后凸台”由截面突变决定。
    Face/Surface 路线仍保留为兼容模式。
    """
    mode = str(CONFIG.get("FEATURE_EXTRACTION_MODE", "BODY_PROFILE_V4")).upper()
    if mode in ("BODY_PROFILE_V4", "BODY_BBOX"):
        log_progress("开始 Body Profile 特征包络分析（V4：轮廓贡献度 + 截面扫描）...")
        data = extract_body_bbox_feature_envelope(swModel, overall_box_mm)
        log_progress(
            f"V4 Body-Profile 分析完成：Body {data.get('body_count', 0)}，"
            f"主要 Body {data.get('significant_body_count', 0)}，"
            f"特征轴 {data.get('feature_axis')}，分段 {len(data.get('segments', []))}。"
        )
        return data

    # 可选旧模式，主要用于后续调试。
    log_progress("开始 Face/Surface 特征包络分析（兼容模式）...")
    face_records, planar_candidates, cylinders = extract_face_records(swModel, overall_box_mm)
    log_progress(f"几何读取完成：有效 Face {len(face_records)} 个。")
    merged_planes = merge_planar_candidates(planar_candidates, overall_box_mm)
    feature_axis, axis_scores = score_feature_axis(merged_planes, cylinders, overall_box_mm)
    boundaries = plane_boundary_candidates(feature_axis, merged_planes, cylinders, overall_box_mm)
    segments = build_feature_segments(feature_axis, boundaries, face_records, cylinders, overall_box_mm)

    if not segments:
        u_axis, v_axis = other_axes(feature_axis)
        ui, vi = AXIS_INDEX[u_axis], AXIS_INDEX[v_axis]
        segments = [{
            "start": box_min(overall_box_mm, feature_axis),
            "end": box_max(overall_box_mm, feature_axis),
            "length": box_len(overall_box_mm, feature_axis),
            "u_min": overall_box_mm[ui],
            "u_max": overall_box_mm[ui + 3],
            "v_min": overall_box_mm[vi],
            "v_max": overall_box_mm[vi + 3],
            "shape": "box",
            "name": "主体段",
        }]

    return {
        "extraction_mode": "FACE_SURFACE",
        "feature_axis": feature_axis,
        "axis_scores": axis_scores,
        "segments": segments,
        "merged_planes": merged_planes,
        "cylinders": cylinders,
        "face_count": len(face_records),
        "body_count": 0,
        "significant_body_count": 0,
    }


# ============================================================
# 特征包络绘制
# ============================================================

def make_projector(overall_box_mm, img_w, img_h, view_matrix=None):
    if view_matrix and len(view_matrix) >= 9:
        ax_x, ay_x = view_matrix[0], view_matrix[1]
        ax_y, ay_y = view_matrix[3], view_matrix[4]
        ax_z, ay_z = view_matrix[6], view_matrix[7]
        dz_x, dz_y, dz_z = view_matrix[2], view_matrix[5], view_matrix[8]
    else:
        cos30 = math.cos(math.radians(30))
        sin30 = math.sin(math.radians(30))
        ax_x, ay_x = -cos30, -sin30
        ax_y, ay_y = 0.0, 1.0
        ax_z, ay_z = cos30, -sin30
        dz_x, dz_y, dz_z = 0.577, 0.577, 0.577

    xmin, ymin, zmin, xmax, ymax, zmax = overall_box_mm
    corners = [
        (xmin, ymin, zmin), (xmax, ymin, zmin), (xmax, ymin, zmax), (xmin, ymin, zmax),
        (xmin, ymax, zmin), (xmax, ymax, zmin), (xmax, ymax, zmax), (xmin, ymax, zmax),
    ]

    raw = []
    for x, y, z in corners:
        px = x * ax_x + y * ax_y + z * ax_z
        py = x * ay_x + y * ay_y + z * ay_z
        raw.append((px, py))
    min_px, max_px = min(p[0] for p in raw), max(p[0] for p in raw)
    min_py, max_py = min(p[1] for p in raw), max(p[1] for p in raw)

    proj_w = max(max_px - min_px, 1e-6)
    proj_h = max(max_py - min_py, 1e-6)

    # 给顶部链式尺寸、右上角 legend 和底部总尺寸留足空间
    safe_w = img_w * 0.55
    safe_h = img_h * 0.48
    scale = min(safe_w / proj_w, safe_h / proj_h)

    cx_raw, cy_raw = 0.5 * (min_px + max_px), 0.5 * (min_py + max_py)
    ox, oy = img_w * 0.50, img_h * 0.54

    def project(x, y, z):
        px = x * ax_x + y * ax_y + z * ax_z
        py = x * ay_x + y * ay_y + z * ay_z
        return (ox + (px - cx_raw) * scale, oy - (py - cy_raw) * scale)

    def depth(x, y, z):
        return x * dz_x + y * dz_y + z * dz_z

    return project, depth, (dz_x, dz_y, dz_z), (ox, oy), scale


def point_from_axis_uv(axis, a, u, v):
    u_axis, v_axis = other_axes(axis)
    coords = {axis: a, u_axis: u, v_axis: v}
    return (coords["X"], coords["Y"], coords["Z"])


def draw_box_segment(draw, overlay, project, depth_func, axis, seg, line_w):
    a0, a1 = seg["start"], seg["end"]
    u0, u1, v0, v1 = seg["u_min"], seg["u_max"], seg["v_min"], seg["v_max"]
    corners3 = [
        point_from_axis_uv(axis, a0, u0, v0),
        point_from_axis_uv(axis, a1, u0, v0),
        point_from_axis_uv(axis, a1, u0, v1),
        point_from_axis_uv(axis, a0, u0, v1),
        point_from_axis_uv(axis, a0, u1, v0),
        point_from_axis_uv(axis, a1, u1, v0),
        point_from_axis_uv(axis, a1, u1, v1),
        point_from_axis_uv(axis, a0, u1, v1),
    ]
    pts = [project(*p) for p in corners3]

    # 3 个主要面做淡蓝透明填充；边线最后统一描绘。
    faces = [
        (0, 1, 2, 3),
        (4, 5, 6, 7),
        (0, 1, 5, 4),
        (3, 2, 6, 7),
        (1, 2, 6, 5),
        (0, 3, 7, 4),
    ]
    # 深度排序，让较远面先画
    face_depths = []
    for face in faces:
        d = sum(depth_func(*corners3[i]) for i in face) / 4.0
        face_depths.append((d, face))
    face_depths.sort(key=lambda x: x[0])
    fills = [(170, 220, 255, 42), (120, 195, 250, 38), (205, 235, 255, 34)]
    for j, (_, face) in enumerate(face_depths):
        poly = [pts[i] for i in face]
        overlay.polygon(poly, fill=fills[j % len(fills)])

    edges = [
        (0, 1), (1, 2), (2, 3), (3, 0),
        (4, 5), (5, 6), (6, 7), (7, 4),
        (0, 4), (1, 5), (2, 6), (3, 7),
    ]
    for i, j in edges:
        draw.line([pts[i], pts[j]], fill=(22, 116, 230), width=line_w)


def circle_points_3d(axis, a, cu, cv, radius, n=48):
    pts = []
    for i in range(n):
        t = 2.0 * math.pi * i / n
        u = cu + radius * math.cos(t)
        v = cv + radius * math.sin(t)
        pts.append(point_from_axis_uv(axis, a, u, v))
    return pts


def draw_cylinder_segment(draw, overlay, project, axis, seg, line_w):
    a0, a1 = seg["start"], seg["end"]
    cu, cv, r = seg["center_u"], seg["center_v"], seg["radius"]
    c0_3 = circle_points_3d(axis, a0, cu, cv, r)
    c1_3 = circle_points_3d(axis, a1, cu, cv, r)
    c0 = [project(*p) for p in c0_3]
    c1 = [project(*p) for p in c1_3]

    # 轻微透明侧面：用圆周分片连接两个端面
    n = len(c0)
    for i in range(n):
        j = (i + 1) % n
        overlay.polygon([c0[i], c0[j], c1[j], c1[i]], fill=(130, 205, 255, 26))
    overlay.polygon(c0, fill=(200, 235, 255, 55))
    overlay.polygon(c1, fill=(180, 225, 255, 45))

    draw.line(c0 + [c0[0]], fill=(18, 116, 235), width=line_w)
    draw.line(c1 + [c1[0]], fill=(18, 116, 235), width=line_w)
    # 只连四条母线，保持“简化”而非完整 CAD 网格
    for frac in (0.0, 0.25, 0.5, 0.75):
        i = int(frac * n) % n
        draw.line([c0[i], c1[i]], fill=(18, 116, 235), width=max(1, line_w - 1))


def get_box_edges_for_axis(overall_box_mm, axis):
    lo, hi = box_min(overall_box_mm, axis), box_max(overall_box_mm, axis)
    u_axis, v_axis = other_axes(axis)
    ui, vi = AXIS_INDEX[u_axis], AXIS_INDEX[v_axis]
    uvals = [overall_box_mm[ui], overall_box_mm[ui + 3]]
    vvals = [overall_box_mm[vi], overall_box_mm[vi + 3]]
    out = []
    for u in uvals:
        for v in vvals:
            out.append((point_from_axis_uv(axis, lo, u, v), point_from_axis_uv(axis, hi, u, v)))
    return out


def get_best_edge_for_axis(project, overall_box_mm, axis, screen_center):
    best = None
    best_dist = -1.0
    for e in get_box_edges_for_axis(overall_box_mm, axis):
        p0, p1 = project(*e[0]), project(*e[1])
        mx, my = 0.5 * (p0[0] + p1[0]), 0.5 * (p0[1] + p1[1])
        d = math.hypot(mx - screen_center[0], my - screen_center[1])
        if d > best_dist:
            best_dist = d
            best = e
    return best


def draw_dynamic_dimension(draw, project, screen_center, pA3, pB3, label, color, font, line_w, offset_px):
    pA, pB = project(*pA3), project(*pB3)
    dx, dy = pB[0] - pA[0], pB[1] - pA[1]
    length = math.hypot(dx, dy)
    if length < 1e-6:
        return
    nx, ny = -dy / length, dx / length
    mx, my = 0.5 * (pA[0] + pB[0]), 0.5 * (pA[1] + pB[1])
    vx, vy = mx - screen_center[0], my - screen_center[1]
    if nx * vx + ny * vy < 0:
        nx, ny = -nx, -ny

    a = (pA[0] + nx * offset_px, pA[1] + ny * offset_px)
    b = (pB[0] + nx * offset_px, pB[1] + ny * offset_px)
    guide = (155, 165, 175)
    draw.line([pA, a], fill=guide, width=max(1, line_w - 1))
    draw.line([pB, b], fill=guide, width=max(1, line_w - 1))
    draw.line([a, b], fill=color, width=line_w)
    draw_arrow_head(draw, a, (b[0] - a[0], b[1] - a[1]), color, size=max(8, line_w * 4), width=line_w)
    draw_arrow_head(draw, b, (a[0] - b[0], a[1] - b[1]), color, size=max(8, line_w * 4), width=line_w)

    tw, th = text_size(draw, label, font)
    tx = 0.5 * (a[0] + b[0]) + nx * (th * 0.9) - tw / 2
    ty = 0.5 * (a[1] + b[1]) + ny * (th * 0.9) - th / 2
    draw.rectangle([tx - 5, ty - 3, tx + tw + 5, ty + th + 3], fill=(255, 255, 255))
    draw.text((tx, ty), label, fill=color, font=font)


def draw_feature_chain_dimensions(draw, project, screen_center, overall_box_mm, axis, segments, font, line_w, img_w, img_h):
    """
    V4 固定布局的特征链式尺寸。

    不再把链式尺寸贴在 3D 模型某条投影边上，从而避免与 Y/Z 总尺寸互相压字。
    这里使用顶部独立“工程尺寸带”，各段宽度按真实轴向长度比例显示。
    """
    if not segments:
        return

    color = (20, 105, 220)
    guide = (145, 180, 225)
    title_font = load_font(max(18, getattr(font, "size", 20)), bold=True)

    x0 = img_w * 0.22
    x1 = img_w * 0.72
    y = img_h * 0.205
    total = max(sum(max(0.0, s.get("length", 0.0)) for s in segments), 1e-9)

    title = f"特征台阶尺寸（{axis} 轴）"
    tw, th = text_size(draw, title, title_font)
    draw.text(((x0 + x1 - tw) / 2, y - th * 2.15), title, fill=(35, 88, 170), font=title_font)

    # 全局基准线
    draw.line([(x0, y), (x1, y)], fill=guide, width=max(1, line_w - 1))

    cur = x0
    for i, seg in enumerate(segments):
        frac = max(0.0, seg.get("length", 0.0)) / total
        nx = x1 if i == len(segments) - 1 else cur + (x1 - x0) * frac

        # 边界刻线
        draw.line([(cur, y - 10), (cur, y + 12)], fill=guide, width=max(1, line_w - 1))
        if i == len(segments) - 1:
            draw.line([(nx, y - 10), (nx, y + 12)], fill=guide, width=max(1, line_w - 1))

        # 分段尺寸线与双箭头
        draw.line([(cur, y), (nx, y)], fill=color, width=line_w)
        draw_arrow_head(draw, (cur, y), (nx - cur, 0), color, size=max(7, line_w * 3.3), width=line_w)
        draw_arrow_head(draw, (nx, y), (cur - nx, 0), color, size=max(7, line_w * 3.3), width=line_w)

        name = seg.get("name", f"段{i+1}")
        value = f"{seg.get('length', 0.0):.2f}"
        label = f"{name}\n{value}"
        # Pillow multiline_textbbox 在部分旧版本兼容性一般，这里分两行手动画。
        name_w, name_h = text_size(draw, name, font)
        val_w, val_h = text_size(draw, value, font)
        cx = 0.5 * (cur + nx)
        ty = y + 15
        # 白底让窄段标签仍尽量清楚；特别窄时交替上下排。
        if (nx - cur) < max(name_w, val_w) + 12 and i % 2 == 1:
            ty = y - name_h - val_h - 26
        bx0 = cx - max(name_w, val_w) / 2 - 4
        by0 = ty - 2
        bx1 = cx + max(name_w, val_w) / 2 + 4
        by1 = ty + name_h + val_h + 4
        draw.rectangle([bx0, by0, bx1, by1], fill=(255, 255, 255))
        draw.text((cx - name_w / 2, ty), name, fill=color, font=font)
        draw.text((cx - val_w / 2, ty + name_h + 1), value, fill=color, font=font)

        cur = nx


def draw_axis_triad(draw, project, overall_box_mm, img_w, img_h, font, line_w):
    cx, cy, cz = [0.5 * (overall_box_mm[i] + overall_box_mm[i + 3]) for i in range(3)]
    base = project(cx, cy, cz)
    # 只使用方向，不使用真实长度；画到左下角
    unit = max(max(box_len(overall_box_mm, a) for a in AXES) * 0.06, 1.0)
    px = project(cx + unit, cy, cz)
    py = project(cx, cy + unit, cz)
    pz = project(cx, cy, cz + unit)

    def norm_dir(p):
        dx, dy = p[0] - base[0], p[1] - base[1]
        l = math.hypot(dx, dy)
        if l < 1e-9:
            return 0, 0
        return dx / l, dy / l

    dirs = {"X": norm_dir(px), "Y": norm_dir(py), "Z": norm_dir(pz)}
    colors = {"X": (220, 45, 45), "Y": (45, 165, 65), "Z": (45, 95, 220)}
    origin = (img_w * 0.12, img_h * 0.84)
    length = img_h * 0.065
    for a in AXES:
        dx, dy = dirs[a]
        end = (origin[0] + dx * length, origin[1] + dy * length)
        draw.line([origin, end], fill=colors[a], width=max(2, line_w))
        draw_arrow_head(draw, end, (-dx, -dy), colors[a], size=max(7, line_w * 3), width=max(2, line_w))
        draw.text((end[0] + dx * 8 - 5, end[1] + dy * 8 - 8), a, fill=colors[a], font=font)


def draw_feature_envelope_schematic(overall_box_mm, feature_data, output_path, img_w, img_h, view_matrix=None):
    base_img = Image.new("RGB", (img_w, img_h), (255, 255, 255))
    draw = ImageDraw.Draw(base_img)
    overlay_img = Image.new("RGBA", (img_w, img_h), (0, 0, 0, 0))
    overlay = ImageDraw.Draw(overlay_img)

    project, depth_func, view_depth, screen_center, scale = make_projector(overall_box_mm, img_w, img_h, view_matrix)

    line_w = max(2, int(img_h * 0.0030))
    font_size = max(22, int(img_h * 0.030))
    small_size = max(18, int(img_h * 0.025))
    font = load_font(font_size)
    font_small = load_font(small_size)
    font_title = load_font(max(24, int(img_h * 0.034)), bold=True)

    # 标题盒
    title1 = "Simplified Feature Envelope"
    title2 = "简化特征包络"
    x0, y0 = int(img_w * 0.045), int(img_h * 0.045)
    tw1, th1 = text_size(draw, title1, font_title)
    tw2, th2 = text_size(draw, title2, font_small)
    pad = 12
    box_w = max(tw1, tw2) + pad * 2
    box_h = th1 + th2 + pad * 2 + 4
    draw.rounded_rectangle([x0, y0, x0 + box_w, y0 + box_h], radius=8, fill=(250, 252, 255), outline=(195, 210, 230), width=2)
    draw.text((x0 + pad, y0 + 7), title1, fill=(35, 85, 145), font=font_title)
    draw.text((x0 + pad, y0 + 10 + th1), title2, fill=(80, 105, 135), font=font_small)

    feature_axis = feature_data["feature_axis"]
    segments = feature_data["segments"]

    # 先画几何体。按段中心的 view-depth 排序，远处先画。
    sorted_segments = sorted(
        segments,
        key=lambda s: 0.5 * (s["start"] + s["end"]),
    )
    # 轴向方向可能与 view depth 正/负相关；排序本身只影响透明叠加，不影响边线。
    for seg in sorted_segments:
        if seg.get("shape") == "cylinder":
            draw_cylinder_segment(draw, overlay, project, feature_axis, seg, line_w)
        else:
            draw_box_segment(draw, overlay, project, depth_func, feature_axis, seg, line_w)

    base_img = Image.alpha_composite(base_img.convert("RGBA"), overlay_img).convert("RGB")
    draw = ImageDraw.Draw(base_img)

    # 再次描边，避免透明合成把线弱化
    for seg in sorted_segments:
        dummy_overlay = ImageDraw.Draw(Image.new("RGBA", (1, 1), (0, 0, 0, 0)))
        if seg.get("shape") == "cylinder":
            # 仅重画端面和四条母线
            a0, a1 = seg["start"], seg["end"]
            c0 = [project(*p) for p in circle_points_3d(feature_axis, a0, seg["center_u"], seg["center_v"], seg["radius"])]
            c1 = [project(*p) for p in circle_points_3d(feature_axis, a1, seg["center_u"], seg["center_v"], seg["radius"])]
            draw.line(c0 + [c0[0]], fill=(18, 116, 235), width=line_w)
            draw.line(c1 + [c1[0]], fill=(18, 116, 235), width=line_w)
            for frac in (0.0, 0.25, 0.5, 0.75):
                i = int(frac * len(c0)) % len(c0)
                draw.line([c0[i], c1[i]], fill=(18, 116, 235), width=max(1, line_w - 1))
        else:
            a0, a1 = seg["start"], seg["end"]
            u0, u1, v0, v1 = seg["u_min"], seg["u_max"], seg["v_min"], seg["v_max"]
            c3 = [
                point_from_axis_uv(feature_axis, a0, u0, v0), point_from_axis_uv(feature_axis, a1, u0, v0),
                point_from_axis_uv(feature_axis, a1, u0, v1), point_from_axis_uv(feature_axis, a0, u0, v1),
                point_from_axis_uv(feature_axis, a0, u1, v0), point_from_axis_uv(feature_axis, a1, u1, v0),
                point_from_axis_uv(feature_axis, a1, u1, v1), point_from_axis_uv(feature_axis, a0, u1, v1),
            ]
            p = [project(*q) for q in c3]
            for i, j in [(0,1),(1,2),(2,3),(3,0),(4,5),(5,6),(6,7),(7,4),(0,4),(1,5),(2,6),(3,7)]:
                draw.line([p[i], p[j]], fill=(22,116,230), width=line_w)

    # 总尺寸 X/Y/Z
    colors = {"X": (220, 45, 45), "Y": (45, 165, 65), "Z": (45, 95, 220)}
    for idx, axis in enumerate(AXES):
        edge = get_best_edge_for_axis(project, overall_box_mm, axis, screen_center)
        if edge:
            draw_dynamic_dimension(
                draw, project, screen_center,
                edge[0], edge[1],
                f"{axis}: {box_len(overall_box_mm, axis):.2f} mm",
                colors[axis], font_small, max(2, line_w),
                offset_px=min(img_w, img_h) * ({"X": 0.095, "Y": 0.145, "Z": 0.185}[axis]),
            )

    # 特征段链式尺寸
    draw_feature_chain_dimensions(
        draw, project, screen_center, overall_box_mm, feature_axis, segments,
        font_small, line_w, img_w, img_h
    )

    # 右上角尺寸总览
    legend_x = int(img_w * 0.76)
    legend_y = int(img_h * 0.055)
    legend_lines = [
        ("总尺寸（包络最大尺寸）", (45, 45, 45)),
        (f"X: {box_len(overall_box_mm, 'X'):.2f} mm", colors["X"]),
        (f"Y: {box_len(overall_box_mm, 'Y'):.2f} mm", colors["Y"]),
        (f"Z: {box_len(overall_box_mm, 'Z'):.2f} mm", colors["Z"]),
        (f"特征分段轴: {feature_axis}", (35, 85, 145)),
        (f"识别特征段: {len(segments)}", (35, 85, 145)),
        (f"Body: {feature_data.get('body_count', 0)} / 高贡献 {feature_data.get('significant_body_count', 0)}", (80, 90, 105)),
    ]
    lh = max(22, int(small_size * 1.25))
    maxw = max(text_size(draw, t, font_small)[0] for t, _ in legend_lines)
    legend_w = maxw + 28
    legend_h = lh * len(legend_lines) + 20
    draw.rounded_rectangle(
        [legend_x, legend_y, min(img_w - 15, legend_x + legend_w), legend_y + legend_h],
        radius=8, fill=(253, 253, 253), outline=(205, 210, 218), width=2
    )
    yy = legend_y + 10
    for i, (t, col) in enumerate(legend_lines):
        f = font_small if i else load_font(small_size, bold=True)
        draw.text((legend_x + 14, yy), t, fill=col, font=f)
        yy += lh

    draw_axis_triad(draw, project, overall_box_mm, img_w, img_h, font_small, line_w)

    # 底部说明
    note = "V4：按轴向截面突变生成包络；优先保留镜筒 / 法兰 / 主体 / 后凸台，小螺钉与电子件默认忽略"
    nw, nh = text_size(draw, note, font_small)
    draw.text(((img_w - nw) / 2, img_h - nh - 20), note, fill=(105, 110, 120), font=font_small)

    base_img.save(output_path)
    return output_path


# ============================================================
# 视图截图与展板
# ============================================================

def save_current_view_png(swModel, output_path):
    null_obj = VARIANT(pythoncom.VT_DISPATCH, None)
    errs = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
    warns = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
    try:
        ok = swModel.Extension.SaveAs(output_path, 0, 1, null_obj, errs, warns)
        return bool(ok)
    except Exception:
        return False


def add_panel_label(img, label):
    img = img.copy().convert("RGB")
    draw = ImageDraw.Draw(img)
    font = load_font(max(20, int(img.height * 0.032)), bold=True)
    tw, th = text_size(draw, label, font)
    pad_x, pad_y = 16, 8
    x = (img.width - tw) / 2
    y = img.height - th - int(img.height * 0.035)
    draw.rounded_rectangle(
        [x - pad_x, y - pad_y, x + tw + pad_x, y + th + pad_y],
        radius=5, fill=(255, 255, 255), outline=(205, 205, 205), width=2
    )
    draw.text((x, y), label, fill=(40, 45, 50), font=font)
    return img


def get_overall_box_mm(swModel, doc_type):
    raw = None
    if doc_type == 1:  # swDocPART
        try:
            raw = swModel.GetPartBox(True)
        except Exception:
            raw = com_get(swModel, "GetPartBox", None)
    elif doc_type == 2:  # swDocASSEMBLY
        try:
            raw = swModel.GetBox(0)
        except Exception:
            raw = com_get(swModel, "GetBox", None)
    return m_box_to_mm(raw)


def create_debug_json(path, title, overall_box_mm, feature_data):
    def clean_value(v):
        if isinstance(v, float):
            return round(v, 5)
        if isinstance(v, dict):
            return {k: clean_value(x) for k, x in v.items()}
        if isinstance(v, (list, tuple)):
            return [clean_value(x) for x in v]
        return v

    # Body 记录很多；只保存对调参最有价值的字段，避免 debug 文件过大。
    body_summary = []
    for r in feature_data.get("body_records", []):
        body_summary.append({
            "body_index": r.get("body_index"),
            "box": clean_value(r.get("box")),
            "lengths": clean_value(r.get("lengths")),
            "bbox_volume": clean_value(r.get("bbox_volume", 0.0)),
            "bbox_volume_ratio": clean_value(r.get("bbox_volume_ratio", 0.0)),
            "norm_dims": clean_value(r.get("norm_dims", {})),
            "projected_area_ratio": clean_value(r.get("projected_area_ratio", {})),
            "max_projected_area_ratio": clean_value(r.get("max_projected_area_ratio", 0.0)),
            "touches_outer_faces": r.get("touches_outer_faces", 0),
            "importance": clean_value(r.get("importance", 0.0)),
        })

    raw_profiles = {}
    for axis, segs in feature_data.get("body_profiles_raw", {}).items():
        raw_profiles[axis] = [clean_value(s) for s in segs]

    simplified_profiles = {}
    for axis, segs in feature_data.get("body_profiles_simplified", {}).items():
        simplified_profiles[axis] = [clean_value(s) for s in segs]

    obj = {
        "title": title,
        "extraction_mode": feature_data.get("extraction_mode", "UNKNOWN"),
        "overall_box_mm": [round(v, 5) for v in overall_box_mm],
        "dimensions_mm": {a: round(box_len(overall_box_mm, a), 5) for a in AXES},
        "feature_axis": feature_data["feature_axis"],
        "axis_scores": {k: round(v, 5) for k, v in feature_data["axis_scores"].items()},
        "face_count": feature_data.get("face_count", 0),
        "body_count": feature_data.get("body_count", 0),
        "significant_body_count": feature_data.get("significant_body_count", 0),
        "significant_body_indices": feature_data.get("significant_body_indices", []),
        "segments": [clean_value(s) for s in feature_data["segments"]],
        "body_records": body_summary,
        "body_profiles_raw": raw_profiles,
        "body_profiles_simplified": simplified_profiles,
        "merged_planes": clean_value(feature_data.get("merged_planes", {a: [] for a in AXES})),
        "cylinders": clean_value(feature_data.get("cylinders", {a: [] for a in AXES})),
        "config": CONFIG,
    }
    with open(path, "w", encoding="utf-8") as f:
        json.dump(obj, f, ensure_ascii=False, indent=2)


def extract_model_data():
    try:
        swApp = connect_solidworks()
        swModel = swApp.ActiveDoc

        if swModel is None:
            print(json.dumps({"status": "error", "msg": "没有打开的模型。"}, ensure_ascii=False))
            return

        # 尽量统一白色背景等显示设置；失败不影响主流程。
        try:
            swApp.SetUserPreferenceIntegerValue(89, 2)
            swApp.SetUserPreferenceIntegerValue(3, 16777215)
        except Exception:
            pass

        title = com_get(swModel, "GetTitle", "Untitled") or "Untitled"
        clean_title = str(title).split(".")[0]
        doc_type = int(com_get(swModel, "GetType", 0) or 0)

        # 若是装配体且存在爆炸视图，沿用原脚本逻辑。
        if doc_type == 2:
            try:
                explode_names = swModel.GetExplodedViewNames2()
                if explode_names and len(explode_names) > 0:
                    swModel.ShowExploded2(True, explode_names[0])
            except Exception:
                pass

        # 质量 / 体积
        mass_g, volume_mm3 = 0.0, 0.0
        try:
            massProp = swModel.Extension.CreateMassProperty()
            mass_g = round(safe_float(com_get(massProp, "Mass", 0.0)) * 1000.0, 2)
            volume_mm3 = round(safe_float(com_get(massProp, "Volume", 0.0)) * 1e9, 2)
        except Exception:
            pass

        overall_box_mm = get_overall_box_mm(swModel, doc_type)
        if not overall_box_mm:
            print(json.dumps({"status": "error", "msg": "无法取得模型包络尺寸。"}, ensure_ascii=False))
            return

        dim_X = round(box_len(overall_box_mm, "X"), 2)
        dim_Y = round(box_len(overall_box_mm, "Y"), 2)
        dim_Z = round(box_len(overall_box_mm, "Z"), 2)

        script_dir = os.path.dirname(os.path.abspath(__file__))
        output_dir = os.path.join(script_dir, "output_images")
        os.makedirs(output_dir, exist_ok=True)

        # --------------------------------------------------------
        # 1) 特征包络提取
        # --------------------------------------------------------
        feature_data = extract_feature_envelope(swModel, overall_box_mm)
        log_progress(f"特征包络分析完成，主分段轴：{feature_data.get('feature_axis')}，分段数：{len(feature_data.get('segments', []))}。")

        debug_json_path = os.path.join(output_dir, f"{clean_title}_feature_debug.json")
        if CONFIG["SAVE_DEBUG_JSON"]:
            try:
                create_debug_json(debug_json_path, title, overall_box_mm, feature_data)
            except Exception:
                debug_json_path = ""
        else:
            debug_json_path = ""

        # --------------------------------------------------------
        # 2) SolidWorks 多视角截图
        # --------------------------------------------------------
        views = [
            {"id": 1, "name": "Front", "label": "前视图"},
            {"id": 5, "name": "Top", "label": "上视图"},
            {"id": 6, "name": "Bottom", "label": "后/底视图"},
            {"id": 7, "name": "ISO", "label": "前等轴测图"},
        ]

        saved = {}
        view_matrix = None

        for view in views:
            try:
                swModel.ShowNamedView2("", view["id"])
                try:
                    swModel.ViewZoomtofit2()
                except Exception:
                    com_get(swModel, "ViewZoomtofit2", None)
                try:
                    swModel.GraphicsRedraw2()
                except Exception:
                    com_get(swModel, "GraphicsRedraw2", None)

                if view["id"] == 7:
                    try:
                        transform = swModel.ActiveView.Orientation3
                        if transform:
                            view_matrix = list(transform.ArrayData)
                    except Exception:
                        view_matrix = None

                path = os.path.normpath(os.path.join(output_dir, f"temp_view_{view['id']}.png"))
                if save_current_view_png(swModel, path):
                    saved[view["name"]] = path
                    time.sleep(0.15)
            except Exception:
                pass

        # 后等轴测
        back_iso_path = os.path.normpath(os.path.join(output_dir, "temp_view_back_iso.png"))
        try:
            swModel.ShowNamedView2("", 7)
            swModel.ActiveView.RotateAboutCenter(0.0, math.pi)
            try:
                swModel.ViewZoomtofit2()
            except Exception:
                pass
            try:
                swModel.GraphicsRedraw2()
            except Exception:
                pass
            if save_current_view_png(swModel, back_iso_path):
                saved["BackISO"] = back_iso_path
                time.sleep(0.15)
        except Exception:
            pass

        # 尽量恢复 ISO 视角，避免脚本结束后留在背面。
        try:
            swModel.ShowNamedView2("", 7)
            swModel.ViewZoomtofit2()
            swModel.GraphicsRedraw2()
        except Exception:
            pass

        # 基准图片尺寸
        base_w, base_h = 1920, 1080
        first_path = next(iter(saved.values()), None)
        if first_path and os.path.exists(first_path):
            try:
                with Image.open(first_path) as im:
                    base_w, base_h = im.size
            except Exception:
                pass

        # --------------------------------------------------------
        # 3) 生成中心“简化特征包络”图
        # --------------------------------------------------------
        schematic_path = os.path.normpath(os.path.join(output_dir, "temp_feature_envelope.png"))
        draw_feature_envelope_schematic(
            overall_box_mm,
            feature_data,
            schematic_path,
            base_w,
            base_h,
            view_matrix,
        )

        # --------------------------------------------------------
        # 4) 3 x 2 工程展板
        # --------------------------------------------------------
        panel_specs = [
            (saved.get("Front", ""), "前视图"),
            (saved.get("Top", ""), "上视图"),
            (saved.get("Bottom", ""), "后/底视图"),
            (saved.get("ISO", ""), "前等轴测图"),
            (schematic_path, "简化特征包络与尺寸"),
            (saved.get("BackISO", ""), "后等轴测图"),
        ]

        panels = []
        for p, label in panel_specs:
            if p and os.path.exists(p) and os.path.getsize(p) > 0:
                try:
                    with Image.open(p) as im:
                        im.load()
                        panel = im.convert("RGB")
                        if panel.size != (base_w, base_h):
                            panel = panel.resize((base_w, base_h), Image.Resampling.LANCZOS)
                        # 中央 schematic 自带说明，仍加统一底部标签以保持版式一致
                        panel = add_panel_label(panel, label)
                        panels.append(panel)
                except Exception:
                    panels.append(add_panel_label(Image.new("RGB", (base_w, base_h), "white"), label))
            else:
                panels.append(add_panel_label(Image.new("RGB", (base_w, base_h), "white"), label))

        banner_h = int(base_h * 0.12)
        cols, rows = 3, 2
        total_w = base_w * cols
        total_h = base_h * rows + banner_h
        combined = Image.new("RGB", (total_w, total_h), (255, 255, 255))
        dc = ImageDraw.Draw(combined)

        title_text = f"模型名称: {title}（工程多视角与特征包络尺寸展板）"
        title_font = load_font(max(28, int(banner_h * 0.42)), bold=True)
        tw, th = text_size(dc, title_text, title_font)
        dc.text(((total_w - tw) / 2, (banner_h - th) / 2 - 2), title_text, fill=(25, 25, 25), font=title_font)
        dc.line([(0, banner_h - 2), (total_w, banner_h - 2)], fill=(210, 210, 210), width=2)

        for i, panel in enumerate(panels):
            c, r = i % cols, i // cols
            x, y = c * base_w, banner_h + r * base_h
            combined.paste(panel, (x, y))
            # 网格分隔线
            if c > 0:
                dc.line([(x, banner_h), (x, total_h)], fill=(218, 218, 218), width=2)
            if r > 0:
                dc.line([(0, y), (total_w, y)], fill=(218, 218, 218), width=2)

        combined_img_path = os.path.normpath(os.path.join(output_dir, f"{clean_title}_全景与特征包络尺寸图.png"))
        combined.save(combined_img_path)

        # --------------------------------------------------------
        # 5) 清理 temp 图片（保留 debug JSON 与最终图）
        # --------------------------------------------------------
        temp_files = list(saved.values()) + [schematic_path]
        for f in temp_files:
            if f and os.path.exists(f) and os.path.basename(f).startswith("temp_"):
                try:
                    os.remove(f)
                except Exception:
                    pass

        result = {
            "status": "success",
            "title": title,
            "mass_g": mass_g,
            "volume_mm3": volume_mm3,
            "dim_X": dim_X,
            "dim_Y": dim_Y,
            "dim_Z": dim_Z,
            "feature_axis": feature_data["feature_axis"],
            "feature_extraction_mode": feature_data.get("extraction_mode", ""),
            "body_count": feature_data.get("body_count", 0),
            "significant_body_count": feature_data.get("significant_body_count", 0),
            "feature_segments": [
                {
                    "name": s.get("name", ""),
                    "shape": s.get("shape", "box"),
                    "start_mm": round(s["start"], 3),
                    "end_mm": round(s["end"], 3),
                    "length_mm": round(s["length"], 3),
                }
                for s in feature_data["segments"]
            ],
            "combined_image": combined_img_path,
            "debug_json": debug_json_path,
        }
        print(json.dumps(result, ensure_ascii=False))

    except Exception as e:
        err = {
            "status": "error",
            "msg": str(e),
            "traceback": traceback.format_exc(),
        }
        print(json.dumps(err, ensure_ascii=False))


if __name__ == "__main__":
    extract_model_data()
