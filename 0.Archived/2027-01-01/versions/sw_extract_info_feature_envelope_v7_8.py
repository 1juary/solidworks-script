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
    # ============================================================
    # V7.5：V7.4 + Real Planar Face 精测（BBox 粗筛 + 真实平面尺寸）
    # 逻辑实体驱动简化包络
    # ============================================================
    # 核心原则：
    # 1) 以 SolidWorks 当前“可见”的独立 Solid Body 为基本分析单元；
    # 2) Body 的 Min/Max 位置形成轴向事件面；
    # 3) 只有事件面前后的整体截面包络发生显著变化，才保留为台阶；
    # 4) 不识别“镜头/法兰/主体”等固定语义，不针对单一产品定制；
    # 5) X / Y / Z 三个方向独立分析，主轴只用于中央 3D 示意的视图组织。

    # ---- SolidWorks / COM ----
    "PREPARE_COM_TYPELIB": True,
    "VERBOSE_STDERR": True,
    "SAVE_DEBUG_JSON": True,

    # 只分析 SolidWorks 当前可见的实体。
    # GetBodies2(0, True) 中第二个参数 True 即 VisibleOnly。
    "VISIBLE_BODIES_ONLY": True,

    # ---- 实体事件面 ----
    # 多个实体端面距离很近时合并为同一个候选事件面。
    "EVENT_MERGE_TOL_MM": 0.30,
    "EVENT_MERGE_TOL_RATIO": 0.006,

    # ---- 截面稳健包络 ----
    # 在某个轴向区间内，只让横截面积足够大的实体参与“整体截面包络”。
    # 这是几何过滤，不依赖实体名称；用于避免小螺钉/小电子件制造假台阶。
    "SECTION_BODY_AREA_REL_TO_LARGEST": 0.060,
    "SECTION_BODY_AREA_REL_TO_OVERALL": 0.020,

    # ---- 台阶判定 ----
    # 相邻区间的四条截面边界（u_min/u_max/v_min/v_max）变化超过以下条件时，
    # 认为该实体事件面形成了有效台阶。
    "STEP_MIN_EDGE_CHANGE_MM": 0.60,
    "STEP_MIN_EDGE_CHANGE_RATIO": 0.022,
    "STEP_MIN_AREA_CHANGE_RATIO": 0.075,
    "STEP_MIN_CENTER_SHIFT_RATIO": 0.020,

    # ---- V7.4：台阶面面积约束 ----
    # 候选台阶除了必须引起外包络变化，还必须由“足够大的实体端面”支撑。
    # 这里不依赖 Face API，而是把在候选事件面处开始/结束的 Logical Entity
    # 投影到该事件面的二维 Bounding Box 做并集，作为“有效台阶面面积”的稳健近似。
    # 例如 0.10 表示：台阶支撑面至少占模型在该轴正交总截面的 10%。
    "STEP_REQUIRE_SUPPORT_AREA": True,
    "STEP_MIN_SUPPORT_AREA_RATIO": 0.10,

    # ---- V7.6：任意方向 Planar Face Family + 局部法向精测 ----
    # Body / Logical Entity 仍然负责粗筛、Core 与特征轴归属；工程尺寸优先来自
    # SolidWorks 真实 Planar Face。与 V7.5 不同，这里不再要求 Face 平行于全局 X/Y/Z，
    # 而是按真实法向聚类，然后沿各自局部法向测量平行平面间距。
    "REAL_FACE_DIMENSION_ENABLE": True,
    # 只要真实平面法向在当前粗筛轴上有足够分量，就允许参与该轴的局部尺寸精测。
    # 例如斜 45° 的安装面可同时具有明显 Y/Z 分量，但仍由粗筛特征轴决定归属。
    "REAL_FACE_MIN_AXIS_COMPONENT": 0.20,
    # 法向聚类阈值：abs(dot(n1,n2)) >= cos(angle)。0.985 约 10°。
    "REAL_FACE_NORMAL_FAMILY_COS": 0.985,
    # 单个/合并平面组最小真实面积（mm²）。
    "REAL_FACE_MIN_AREA_MM2": 8.0,
    # 同一法向族内，面积还需达到该族最大平面组的一定比例；与绝对面积取 max。
    "REAL_FACE_MIN_AREA_RATIO_TO_FAMILY_MAX": 0.08,
    # 共面 Face 合并容差。
    "REAL_FACE_COPLANAR_TOL_MM": 0.18,
    # 两个平面在自身局部平面坐标上的最小投影重合比例。
    "REAL_FACE_PAIR_MIN_OVERLAP_RATIO": 0.20,
    # 可显示的真实平面间最小距离。
    "REAL_FACE_PAIR_MIN_DISTANCE_MM": 0.45,
    # 极远的两个平面通常是整体两端，不作为局部台阶；总尺寸已有单独标注。
    "REAL_FACE_PAIR_MAX_DISTANCE_RATIO": 0.70,
    # 每个轴最多显示的真实平面间距离。
    "REAL_FACE_MAX_DIMENSIONS_PER_AXIS": 3,
    # 粗筛 BBox 分段与“真实局部法向距离投影到当前轴”的匹配容差。
    # 这是把 6.64 这种全局轴投影与 9.7 这种真实斜面法向距离关联起来的关键。
    "REAL_FACE_PROJECTED_HINT_TOL_MM": 2.0,
    "REAL_FACE_PROJECTED_HINT_RATIO": 0.28,
    # 面对大量 STEP Body 时，只扫描 Core + 当前轴归属特征相关 Body 的 Face。
    "REAL_FACE_TARGETED_BODY_ONLY": True,
    # 对粗筛后的少量 Body，优先一次性 GetFaces；失败/返回不完整时再走链式遍历。
    "REAL_FACE_PREFER_GETFACES": True,

    # 很窄的区间如果前后几何几乎一样就合并；如果截面变化明显则仍保留。
    "MIN_INTERVAL_MM": 0.15,
    "CONTIGUOUS_TOL_MM": 0.08,

    # 每个轴最多保留多少个结构区间。超过时按“台阶强度”优先保留。
    # 这是为了工程图可读性，不代表模型只有这么多真实结构。
    "MAX_SEGMENTS_PER_AXIS": 3,

    # ---- 简化 3D 包络 ----
    # X/Y/Z 重要事件面交叉形成正交网格，再由“参与外轮廓的可见实体”决定网格占用。
    "MAX_GRID_CELLS": 900,

    # ---- 尺寸显示 ----
    "MAX_CHAIN_DIMENSIONS_PER_AXIS": 3,

    # 主显示轴：AUTO 仅影响中央示意图尺寸链布局，不限制其他轴的分析。
    "PRIMARY_DISPLAY_AXIS": "AUTO",

    # ---- 逻辑实体合并（继承 V6，用于消除 CAD 拆体接缝） ----
    # 两个 Body 若在一个轴上首尾相接，同时在另外两个轴上的投影高度重合、尺寸接近，
    # 就把它们视为同一个 Logical Entity。典型场景：圆环/外壳被 STEP 拆成左右两半。
    "LOGICAL_MERGE_TOUCH_TOL_MM": 0.35,
    "LOGICAL_MERGE_TOUCH_TOL_RATIO": 0.007,
    "LOGICAL_MERGE_ORTH_OVERLAP_RATIO": 0.82,
    "LOGICAL_MERGE_ORTH_SPAN_SIMILARITY": 0.72,
    "LOGICAL_MERGE_ORTH_EDGE_MATCH_RATIO": 0.085,
    "LOGICAL_MERGE_CROSS_AREA_SIMILARITY": 0.62,
    "LOGICAL_MERGE_MAX_PASSES": 10,

    # ---- 候选事件面二次验证（继承 V6） ----
    # Body/Logical Entity 的 Min/Max 只负责提出“候选面”；真正保留前，必须验证候选面
    # 左右两侧的整体外包络是否发生显著变化。这样 CAD 拆体缝不会成为尺寸分段。
    "VALIDATE_EVENT_BY_OUTER_ENVELOPE": True,

    # ---- V7：Core Envelope + Feature Axis Attribution ----
    # 先自动找“主体核心包络”，再判断其它 Logical Entity 是沿 X/Y/Z 哪个方向
    # 真正向核心外侧伸出。当前轴分析只使用 Core + 归属于当前轴的特征实体，
    # 避免一个 Y 向凸出结构在 X/Z 扫描时被误判为 X/Z 台阶。
    "CORE_CANDIDATE_MIN_VOLUME_RATIO": 0.010,
    "CORE_CANDIDATE_MIN_MAX_SPAN_RATIO": 0.22,
    "CORE_FOOTPRINT_MIN_OVERLAP": 0.78,
    "CORE_FOOTPRINT_MIN_SPAN_SIMILARITY": 0.80,
    "CORE_FOOTPRINT_MAX_EDGE_MISMATCH_RATIO": 0.085,
    "CORE_GROUP_MAX_AXIS_GAP_MM": 0.80,
    "CORE_GROUP_MAX_AXIS_GAP_RATIO": 0.020,

    # 某实体相对 Core 在某轴上向外伸出的最小量。
    "FEATURE_AXIS_MIN_PROTRUSION_MM": 0.60,
    "FEATURE_AXIS_MIN_PROTRUSION_RATIO": 0.015,

    # 若一个实体被认为是某轴特征，其在另外两轴上应与 Core 有足够投影重合，
    # 且横截面积不能小到像螺钉/贴片。
    "FEATURE_AXIS_MIN_ORTH_OVERLAP": 0.35,
    "FEATURE_AXIS_MIN_PROJECTED_AREA_RATIO": 0.030,

    # 对近似处于 Core 内部、没有真正向外伸出的实体，不参与任何台阶分析。
    "FEATURE_AXIS_ALLOW_MULTI_AXIS": True,

    "FEATURE_EXTRACTION_MODE": "CORE_AXIS_ATTRIBUTION_LOCAL_NORMAL_REAL_FACE_V7_6",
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

def _body_visibility_state(body):
    """尽力读取 Body 的可见状态。返回 True / False / None。"""
    for name in ("Visible", "GetVisible"):
        try:
            value = getattr(body, name)
            if callable(value):
                value = value()
            if value is None:
                continue
            if isinstance(value, bool):
                return value
            try:
                return int(value) != 0
            except Exception:
                return bool(value)
        except Exception:
            pass
    return None


def get_part_bodies(swModel):
    """
    V6：只把 SolidWorks 当前可见的 Solid Body 当成物理实体输入。

    主路径固定使用 GetBodies2(swSolidBody=0, VisibleOnly=True)。
    这样用户在 SolidWorks 中 Hide Body 后，该实体自然退出简化包络分析。

    只有在 VisibleOnly 接口不可用时，才尝试单实体 API；该回退主要用于
    简单单实体零件，不主动使用 GetBodies2(..., False)，避免把隐藏实体混入。
    """
    log_progress("V7：读取当前可见 Solid Body...")

    try:
        bodies = swModel.GetBodies2(0, bool(CONFIG.get("VISIBLE_BODIES_ONLY", True)))
        if bodies is not None:
            try:
                result = list(bodies)
            except TypeError:
                result = [bodies]
            result = [b for b in result if b is not None]
            if result:
                log_progress(f"GetBodies2(0, VisibleOnly={bool(CONFIG.get('VISIBLE_BODIES_ONLY', True))}) 成功：分析实体 {len(result)} 个。")
                return result
    except Exception as e:
        log_progress(f"GetBodies2(0, True) 失败：{e}")

    # 单实体兼容回退。
    for api_name in ("IBodyObject2", "Body"):
        try:
            fn = getattr(swModel, api_name)
            body = fn() if callable(fn) else fn
            if body is None:
                continue
            vis = _body_visibility_state(body)
            if vis is False:
                log_progress(f"{api_name} 返回实体，但该实体当前隐藏；不参与分析。")
                return []
            log_progress(f"通过 {api_name} 获取单个可见/未判定实体。")
            return [body]
        except Exception:
            pass

    log_progress("未取得当前可见 Solid Body；V7 将退化为总体包络。")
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
# V6：逻辑实体 + 外包络事件验证
# ============================================================

def bbox_volume_mm3(box_mm):
    if not box_mm:
        return 0.0
    return max(0.0, box_len(box_mm, "X") * box_len(box_mm, "Y") * box_len(box_mm, "Z"))


def _make_geom_record(index, name, bb, overall_box_mm, member_indices=None, record_kind="body"):
    overall_dims = {a: max(box_len(overall_box_mm, a), 1e-9) for a in AXES}
    overall_volume = max(bbox_volume_mm3(overall_box_mm), 1e-9)
    lengths = {a: max(0.0, box_len(bb, a)) for a in AXES}
    cross_area = {}
    for axis in AXES:
        u, v = other_axes(axis)
        cross_area[axis] = lengths[u] * lengths[v]
    return {
        "entity_index": int(index),
        "name": str(name or ""),
        "box": list(bb),
        "lengths": lengths,
        "center": {a: 0.5 * (box_min(bb, a) + box_max(bb, a)) for a in AXES},
        "bbox_volume": lengths["X"] * lengths["Y"] * lengths["Z"],
        "bbox_volume_ratio": (lengths["X"] * lengths["Y"] * lengths["Z"]) / overall_volume,
        "cross_area": cross_area,
        "span_ratio": {a: lengths[a] / overall_dims[a] for a in AXES},
        "visible": True,
        "record_kind": record_kind,
        "member_entity_indices": sorted(set(member_indices or [int(index)])),
    }


def extract_entity_records(swModel, overall_box_mm):
    """读取 SolidWorks 当前可见的物理 Body，仅记录几何，不猜零件语义。"""
    bodies = get_part_bodies(swModel)
    records = []
    log_progress(f"V7：准备读取 {len(bodies)} 个当前可见 Body 的 Bounding Box...")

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
        if max(box_len(bb, a) for a in AXES) <= 1e-6:
            continue

        name = com_get(body, "Name", "") or ""
        records.append(_make_geom_record(i, name, bb, overall_box_mm, [i], "body"))

    log_progress(f"V7：有效可见 Body Bounding Box {len(records)} 个。")
    return records


def _interval_overlap_len(a0, a1, b0, b1):
    return max(0.0, min(a1, b1) - max(a0, b0))


def _span_similarity(a_len, b_len):
    hi = max(a_len, b_len, 1e-9)
    return min(a_len, b_len) / hi


def _union_box(a, b):
    return [
        min(a[0], b[0]), min(a[1], b[1]), min(a[2], b[2]),
        max(a[3], b[3]), max(a[4], b[4]), max(a[5], b[5]),
    ]


def _logical_merge_test(a, b, overall_box_mm):
    """
    判断两个物理/逻辑实体是否只是“同一外形被 CAD 拆体”。

    只依据几何：
      1) 在某一个 seam_axis 上两个包围盒首尾接近；
      2) 另外两个轴的投影高度重合；
      3) 另外两个轴的跨度相近，避免把小螺钉并入大壳体；
      4) 横截面积相近。

    满足时返回用于调试的 merge_info，否则 None。
    """
    ba, bb = a["box"], b["box"]
    best = None

    for seam_axis in AXES:
        total = max(box_len(overall_box_mm, seam_axis), 1e-9)
        touch_tol = max(
            CONFIG["LOGICAL_MERGE_TOUCH_TOL_MM"],
            total * CONFIG["LOGICAL_MERGE_TOUCH_TOL_RATIO"],
        )

        amin, amax = box_min(ba, seam_axis), box_max(ba, seam_axis)
        bmin, bmax = box_min(bb, seam_axis), box_max(bb, seam_axis)
        seam_error = min(abs(amax - bmin), abs(bmax - amin))
        if seam_error > touch_tol:
            continue

        orth = other_axes(seam_axis)
        overlap_scores = []
        span_scores = []
        edge_scores = []
        valid = True
        for oa in orth:
            a0, a1 = box_min(ba, oa), box_max(ba, oa)
            b0, b1 = box_min(bb, oa), box_max(bb, oa)
            la, lb = max(a1 - a0, 0.0), max(b1 - b0, 0.0)
            if min(la, lb) <= 1e-9:
                valid = False
                break
            ov = _interval_overlap_len(a0, a1, b0, b1) / max(min(la, lb), 1e-9)
            sim = _span_similarity(la, lb)
            edge_match = max(abs(a0 - b0), abs(a1 - b1)) / max(box_len(overall_box_mm, oa), 1e-9)
            overlap_scores.append(ov)
            span_scores.append(sim)
            edge_scores.append(edge_match)

            if ov < CONFIG["LOGICAL_MERGE_ORTH_OVERLAP_RATIO"]:
                valid = False
                break
            if sim < CONFIG["LOGICAL_MERGE_ORTH_SPAN_SIMILARITY"]:
                valid = False
                break
            if edge_match > CONFIG["LOGICAL_MERGE_ORTH_EDGE_MATCH_RATIO"]:
                valid = False
                break

        if not valid:
            continue

        ua, va = orth
        area_a = box_len(ba, ua) * box_len(ba, va)
        area_b = box_len(bb, ua) * box_len(bb, va)
        area_sim = _span_similarity(area_a, area_b)
        if area_sim < CONFIG["LOGICAL_MERGE_CROSS_AREA_SIMILARITY"]:
            continue

        score = (
            sum(overlap_scores) / 2.0
            + sum(span_scores) / 2.0
            + area_sim
            - seam_error / max(touch_tol, 1e-9) * 0.15
            - sum(edge_scores) * 0.5
        )
        info = {
            "seam_axis": seam_axis,
            "seam_error_mm": seam_error,
            "orth_overlap": overlap_scores,
            "orth_span_similarity": span_scores,
            "cross_area_similarity": area_sim,
            "score": score,
        }
        if best is None or score > best["score"]:
            best = info

    return best


def build_logical_entities(entity_records, overall_box_mm):
    """
    迭代合并几何上明显只是“拆体接缝”的 Body。

    注意：这里的 Logical Entity 不是 CAD 语义零件，也不依赖名称。
    对本工具而言，如果两个 Body 拼接后外包络连续且没有尺寸台阶，合并正是期望行为。
    """
    groups = []
    for r in entity_records:
        groups.append({
            "box": list(r["box"]),
            "members": list(r.get("member_entity_indices", [r["entity_index"]])),
            "names": [r.get("name", "")],
            "merge_history": [],
        })

    max_passes = max(1, int(CONFIG["LOGICAL_MERGE_MAX_PASSES"]))
    total_merges = 0
    for pass_no in range(max_passes):
        best_pair = None
        best_info = None
        # 每次找全局最可信的一对合并，然后重新搜索，避免顺序强烈影响结果。
        for i in range(len(groups)):
            ga = _make_geom_record(i, "", groups[i]["box"], overall_box_mm, groups[i]["members"], "logical_temp")
            for j in range(i + 1, len(groups)):
                gb = _make_geom_record(j, "", groups[j]["box"], overall_box_mm, groups[j]["members"], "logical_temp")
                info = _logical_merge_test(ga, gb, overall_box_mm)
                if info is None:
                    continue
                if best_info is None or info["score"] > best_info["score"]:
                    best_pair = (i, j)
                    best_info = info

        if best_pair is None:
            break

        i, j = best_pair
        a, b = groups[i], groups[j]
        new_group = {
            "box": _union_box(a["box"], b["box"]),
            "members": sorted(set(a["members"]) | set(b["members"])),
            "names": list(a["names"]) + list(b["names"]),
            "merge_history": list(a["merge_history"]) + list(b["merge_history"]) + [{
                "members_a": list(a["members"]),
                "members_b": list(b["members"]),
                **best_info,
            }],
        }
        groups[i] = new_group
        groups.pop(j)
        total_merges += 1

    logical = []
    for li, g in enumerate(groups):
        names = [n for n in g["names"] if n]
        display_name = names[0] if len(names) == 1 else f"LogicalEntity_{li}"
        r = _make_geom_record(li, display_name, g["box"], overall_box_mm, g["members"], "logical")
        r["merge_history"] = g["merge_history"]
        r["source_body_count"] = len(g["members"])
        logical.append(r)

    log_progress(
        f"V7：逻辑实体合并完成：物理 Body {len(entity_records)} -> Logical Entity {len(logical)}，"
        f"消除拆体接缝合并 {total_merges} 次。"
    )
    return logical



def _axis_gap_between_boxes(a_box, b_box, axis):
    """两个包围盒在某轴上的净间隙；重叠时为 0。"""
    a0, a1 = box_min(a_box, axis), box_max(a_box, axis)
    b0, b1 = box_min(b_box, axis), box_max(b_box, axis)
    if a1 < b0:
        return b0 - a1
    if b1 < a0:
        return a0 - b1
    return 0.0


def _range_overlap_ratio_to_smaller(a0, a1, b0, b1):
    la, lb = max(a1 - a0, 0.0), max(b1 - b0, 0.0)
    if min(la, lb) <= 1e-9:
        return 0.0
    return _interval_overlap_len(a0, a1, b0, b1) / min(la, lb)


def _footprint_match_for_core(a, b, axis, overall_box_mm):
    """
    判断两个 Logical Entity 是否具有“近似相同的横截面足迹”。

    这个测试只用于 Core Envelope 识别，不会改变原 Logical Entity。
    典型情况：一个主体在轴向上由两段实体组成，但 X/Z（或其它正交轴）
    的外轮廓几乎一致，它们应被视为同一个连续核心结构。
    """
    orth = other_axes(axis)
    overlap_scores = []
    span_scores = []
    edge_mismatch = []

    for oa in orth:
        a0, a1 = box_min(a["box"], oa), box_max(a["box"], oa)
        b0, b1 = box_min(b["box"], oa), box_max(b["box"], oa)
        la, lb = max(a1 - a0, 0.0), max(b1 - b0, 0.0)
        if min(la, lb) <= 1e-9:
            return None

        ov = _range_overlap_ratio_to_smaller(a0, a1, b0, b1)
        sim = _span_similarity(la, lb)
        mismatch = max(abs(a0 - b0), abs(a1 - b1)) / max(box_len(overall_box_mm, oa), 1e-9)

        if ov < CONFIG["CORE_FOOTPRINT_MIN_OVERLAP"]:
            return None
        if sim < CONFIG["CORE_FOOTPRINT_MIN_SPAN_SIMILARITY"]:
            return None
        if mismatch > CONFIG["CORE_FOOTPRINT_MAX_EDGE_MISMATCH_RATIO"]:
            return None

        overlap_scores.append(ov)
        span_scores.append(sim)
        edge_mismatch.append(mismatch)

    total = max(box_len(overall_box_mm, axis), 1e-9)
    gap_tol = max(CONFIG["CORE_GROUP_MAX_AXIS_GAP_MM"], total * CONFIG["CORE_GROUP_MAX_AXIS_GAP_RATIO"])
    gap = _axis_gap_between_boxes(a["box"], b["box"], axis)
    if gap > gap_tol:
        return None

    return {
        "axis": axis,
        "axis_gap_mm": gap,
        "orth_overlap": overlap_scores,
        "orth_span_similarity": span_scores,
        "orth_edge_mismatch_ratio": edge_mismatch,
    }


def _core_candidate_filter(logical_entities):
    """去掉极小实体，减少 Core 识别被贴片/Logo/螺钉干扰。"""
    out = []
    for r in logical_entities:
        max_span = max(r.get("span_ratio", {}).values() or [0.0])
        if (
            r.get("bbox_volume_ratio", 0.0) >= CONFIG["CORE_CANDIDATE_MIN_VOLUME_RATIO"]
            or max_span >= CONFIG["CORE_CANDIDATE_MIN_MAX_SPAN_RATIO"]
        ):
            out.append(r)
    return out or list(logical_entities)


def _connected_components(nodes, edges):
    graph = {n: set() for n in nodes}
    for a, b in edges:
        graph[a].add(b)
        graph[b].add(a)

    comps = []
    seen = set()
    for n in nodes:
        if n in seen:
            continue
        stack = [n]
        seen.add(n)
        comp = []
        while stack:
            cur = stack.pop()
            comp.append(cur)
            for nxt in graph[cur]:
                if nxt not in seen:
                    seen.add(nxt)
                    stack.append(nxt)
        comps.append(comp)
    return comps


def detect_core_envelope(logical_entities, overall_box_mm):
    """
    自动识别主体 Core Envelope。

    思路：
      1) 对 X/Y/Z 分别寻找“正交足迹几乎一致”的 Logical Entity 组；
      2) 允许这些实体在当前轴上重叠、接触或只有很小间隙；
      3) 选择同时具有较大横截面覆盖率和轴向连续长度的组作为 Core；
      4) Core 只是一种几何参考，不表示 CAD 零件语义。
    """
    candidates = _core_candidate_filter(logical_entities)
    by_id = {r["entity_index"]: r for r in candidates}
    all_groups = []

    for axis in AXES:
        ids = list(by_id.keys())
        edges = []
        pair_debug = []
        for i in range(len(ids)):
            a = by_id[ids[i]]
            for j in range(i + 1, len(ids)):
                b = by_id[ids[j]]
                info = _footprint_match_for_core(a, b, axis, overall_box_mm)
                if info is not None:
                    edges.append((ids[i], ids[j]))
                    pair_debug.append({
                        "a": ids[i], "b": ids[j], **info
                    })

        comps = _connected_components(ids, edges)
        # 单实体也允许成为 Core 候选，以兼容真正的一体化模型。
        for comp in comps:
            boxes = [by_id[eid]["box"] for eid in comp]
            ub = list(boxes[0])
            for b in boxes[1:]:
                ub = _union_box(ub, b)

            orth = other_axes(axis)
            core_footprint = box_len(ub, orth[0]) * box_len(ub, orth[1])
            overall_footprint = max(
                box_len(overall_box_mm, orth[0]) * box_len(overall_box_mm, orth[1]),
                1e-9,
            )
            footprint_ratio = clamp(core_footprint / overall_footprint, 0.0, 1.5)
            axial_span_ratio = clamp(
                box_len(ub, axis) / max(box_len(overall_box_mm, axis), 1e-9),
                0.0,
                1.5,
            )
            volume_sum_ratio = sum(by_id[eid].get("bbox_volume_ratio", 0.0) for eid in comp)
            volume_term = min(1.0, math.sqrt(max(volume_sum_ratio, 0.0)))

            # 偏向“横截面大 + 沿某轴连续”的主体结构。
            score = (
                0.52 * min(1.0, footprint_ratio)
                + 0.33 * min(1.0, axial_span_ratio)
                + 0.15 * volume_term
            )

            all_groups.append({
                "axis": axis,
                "member_entity_indices": sorted(comp),
                "box": ub,
                "footprint_ratio": footprint_ratio,
                "axial_span_ratio": axial_span_ratio,
                "bbox_volume_ratio_sum": volume_sum_ratio,
                "score": score,
            })

    if not all_groups:
        # 极端 fallback：直接使用 bbox 体积最大的实体。
        r = max(logical_entities, key=lambda x: x.get("bbox_volume", 0.0))
        best = {
            "axis": "X",
            "member_entity_indices": [r["entity_index"]],
            "box": list(r["box"]),
            "footprint_ratio": 0.0,
            "axial_span_ratio": 0.0,
            "bbox_volume_ratio_sum": r.get("bbox_volume_ratio", 0.0),
            "score": 0.0,
        }
    else:
        best = max(all_groups, key=lambda g: (
            g["score"],
            len(g["member_entity_indices"]),
            g["bbox_volume_ratio_sum"],
        ))

    core_record = _make_geom_record(
        -1,
        "CORE_ENVELOPE",
        best["box"],
        overall_box_mm,
        best["member_entity_indices"],
        "core",
    )
    core_record["source_body_count"] = sum(
        len(next((r.get("member_entity_indices", []) for r in logical_entities
                  if r["entity_index"] == eid), []))
        for eid in best["member_entity_indices"]
    )

    best_debug = dict(best)
    best_debug["box_mm"] = list(best_debug.pop("box"))
    best_debug["candidate_group_count"] = len(all_groups)
    best_debug["top_candidates"] = sorted(
        [
            {
                "axis": g["axis"],
                "member_entity_indices": g["member_entity_indices"],
                "box_mm": g["box"],
                "footprint_ratio": g["footprint_ratio"],
                "axial_span_ratio": g["axial_span_ratio"],
                "bbox_volume_ratio_sum": g["bbox_volume_ratio_sum"],
                "score": g["score"],
            }
            for g in all_groups
        ],
        key=lambda x: x["score"],
        reverse=True,
    )[:12]

    return core_record, best_debug


def _orthogonal_overlap_with_core(entity, core_record, axis):
    vals = []
    for oa in other_axes(axis):
        e0, e1 = box_min(entity["box"], oa), box_max(entity["box"], oa)
        c0, c1 = box_min(core_record["box"], oa), box_max(core_record["box"], oa)
        vals.append(_range_overlap_ratio_to_smaller(e0, e1, c0, c1))
    return vals


def attribute_feature_axes(logical_entities, core_record, core_debug, overall_box_mm):
    """
    判断每个 Logical Entity 真正属于哪个“向外凸出方向”。

    关键区别：
      - 一个 Y 向凸出的实体，即使它在 X/Z 上有宽度，也不会因此制造 X/Z 台阶；
      - 只有实体实际超出 Core 在某轴的 min/max，且横截面足够大，才归属于该轴。
    """
    core_members = set(core_debug.get("member_entity_indices", []))
    result = {}
    by_axis = {a: [] for a in AXES}

    for r in logical_entities:
        eid = r["entity_index"]
        if eid in core_members:
            result[eid] = {
                "axes": [],
                "role": "core_member",
                "protrusion_mm": {a: 0.0 for a in AXES},
            }
            continue

        axis_candidates = []
        details = {}
        for axis in AXES:
            cmin, cmax = box_min(core_record["box"], axis), box_max(core_record["box"], axis)
            emin, emax = box_min(r["box"], axis), box_max(r["box"], axis)
            neg = max(0.0, cmin - emin)
            pos = max(0.0, emax - cmax)
            protrusion = max(neg, pos)
            protrusion_total = neg + pos

            overall_len = max(box_len(overall_box_mm, axis), 1e-9)
            min_protrusion = max(
                CONFIG["FEATURE_AXIS_MIN_PROTRUSION_MM"],
                overall_len * CONFIG["FEATURE_AXIS_MIN_PROTRUSION_RATIO"],
            )

            orth_overlap = _orthogonal_overlap_with_core(r, core_record, axis)
            orth = other_axes(axis)
            core_cross = max(
                box_len(core_record["box"], orth[0]) * box_len(core_record["box"], orth[1]),
                1e-9,
            )
            projected_ratio = r["cross_area"][axis] / core_cross

            qualifies = (
                protrusion >= min_protrusion
                and min(orth_overlap) >= CONFIG["FEATURE_AXIS_MIN_ORTH_OVERLAP"]
                and projected_ratio >= CONFIG["FEATURE_AXIS_MIN_PROJECTED_AREA_RATIO"]
            )

            # 一个简单的轴归属强度，用于多轴时保留真正主要方向。
            strength = (
                protrusion / overall_len
                * (0.55 + 0.25 * min(orth_overlap) + 0.20 * min(1.0, projected_ratio))
            )
            details[axis] = {
                "negative_protrusion_mm": neg,
                "positive_protrusion_mm": pos,
                "protrusion_mm": protrusion,
                "total_outside_mm": protrusion_total,
                "min_required_protrusion_mm": min_protrusion,
                "orth_overlap": orth_overlap,
                "projected_area_ratio_to_core": projected_ratio,
                "strength": strength,
                "qualifies": qualifies,
            }
            if qualifies:
                axis_candidates.append((axis, strength))

        if axis_candidates and not CONFIG.get("FEATURE_AXIS_ALLOW_MULTI_AXIS", True):
            axis_candidates = [max(axis_candidates, key=lambda x: x[1])]

        axes = [a for a, _ in sorted(axis_candidates, key=lambda x: x[1], reverse=True)]
        result[eid] = {
            "axes": axes,
            "role": "feature" if axes else "inside_or_minor",
            "details": details,
        }
        for axis in axes:
            by_axis[axis].append(eid)

    return result, by_axis



def _v3_dot(a, b):
    return float(a[0])*float(b[0]) + float(a[1])*float(b[1]) + float(a[2])*float(b[2])


def _v3_norm(v):
    return math.sqrt(max(0.0, _v3_dot(v, v)))


def _v3_normalize(v):
    n = _v3_norm(v)
    if n <= 1e-12:
        return None
    return (float(v[0])/n, float(v[1])/n, float(v[2])/n)


def _v3_cross(a, b):
    return (
        a[1]*b[2] - a[2]*b[1],
        a[2]*b[0] - a[0]*b[2],
        a[0]*b[1] - a[1]*b[0],
    )


def _canonical_normal(n):
    """把 ±n 规范到同一半球，使相反法向的平行面可以进入同一法向族。"""
    n = _v3_normalize(n)
    if n is None:
        return None
    k = max(range(3), key=lambda i: abs(n[i]))
    if n[k] < 0:
        n = tuple(-x for x in n)
    return n


def _plane_basis(normal):
    """为任意平面法向建立稳定的局部 u/v 正交基。"""
    n = _v3_normalize(normal)
    if n is None:
        return None, None
    ref = (0.0, 0.0, 1.0) if abs(n[2]) < 0.88 else (0.0, 1.0, 0.0)
    u = _v3_normalize(_v3_cross(ref, n))
    if u is None:
        ref = (1.0, 0.0, 0.0)
        u = _v3_normalize(_v3_cross(ref, n))
    v = _v3_normalize(_v3_cross(n, u)) if u is not None else None
    return u, v


def _bbox_corners(box_mm):
    if not box_mm:
        return []
    x0, y0, z0, x1, y1, z1 = box_mm
    return [
        (x, y, z)
        for x in (x0, x1)
        for y in (y0, y1)
        for z in (z0, z1)
    ]


def _project_bbox_to_basis(box_mm, u, v):
    pts = _bbox_corners(box_mm)
    if not pts or u is None or v is None:
        return None
    us = [_v3_dot(p, u) for p in pts]
    vs = [_v3_dot(p, v) for p in pts]
    return (min(us), max(us), min(vs), max(vs))


def _body_faces_targeted(body, diag=None):
    """
    V7.6：对已经粗筛出的少量 Body，优先 GetFaces()。
    过去链式 GetFirstFace/GetNextFace 在部分 STEP + pywin32 组合里只返回 1 个 Face，
    这会导致明明存在真实大平面，最终 real_plane_groups 仍为空。
    """
    diag = diag if isinstance(diag, dict) else {}
    expected = 0
    try:
        expected = int(com_get(body, "GetFaceCount", 0) or 0)
    except Exception:
        expected = 0
    diag["expected_face_count"] = expected

    faces = []
    getfaces_ok = False
    if CONFIG.get("REAL_FACE_PREFER_GETFACES", True):
        try:
            raw = body.GetFaces()
            if raw:
                faces = list(raw) if not isinstance(raw, list) else raw
                getfaces_ok = len(faces) > 0
        except Exception:
            faces = []
    diag["getfaces_count"] = len(faces)
    diag["getfaces_ok"] = bool(getfaces_ok)

    # 如果 GetFaces 不可用，或者显著少于 FaceCount，则补做链式遍历。
    need_chain = (not faces) or (expected > 0 and len(faces) < expected)
    chain_faces = []
    if need_chain:
        try:
            face = body.GetFirstFace()
        except Exception:
            face = com_call(body, "GetFirstFace", default=None)
        guard = 0
        seen = set()
        while face is not None and guard < 20000:
            key = id(face)
            if key in seen:
                break
            seen.add(key)
            chain_faces.append(face)
            try:
                nxt = face.GetNextFace()
            except Exception:
                nxt = com_call(face, "GetNextFace", default=None)
            if nxt is None:
                break
            face = nxt
            guard += 1
    diag["chain_count"] = len(chain_faces)

    if len(chain_faces) > len(faces):
        faces = chain_faces
    diag["final_face_count"] = len(faces)
    return faces


def _logical_to_physical_body_map(logical_entities):
    """logical_entity_index -> 物理 Body index 列表。"""
    out = {}
    body_to_logical = {}
    for r in logical_entities or []:
        lid = int(r.get("entity_index", -999999))
        members = [int(v) for v in r.get("member_entity_indices", [])]
        out[lid] = members
        for bi in members:
            body_to_logical[bi] = lid
    return out, body_to_logical


def _axis_target_body_indices(axis, logical_entities, core_debug, feature_by_axis):
    logical_to_body, body_to_logical = _logical_to_physical_body_map(logical_entities)
    logical_ids = set(int(v) for v in core_debug.get("member_entity_indices", []))
    logical_ids.update(int(v) for v in feature_by_axis.get(axis, []))
    bodies = set()
    for lid in logical_ids:
        bodies.update(logical_to_body.get(lid, []))
    return sorted(bodies), body_to_logical


def _face_plane_record(surface):
    """读取任意方向真实平面，返回 {normal, root_mm}；不再限制必须平行 XYZ。"""
    if surface is None:
        return None
    try:
        is_plane = bool(com_call(surface, "IsPlane", default=False))
    except Exception:
        is_plane = False
    if not is_plane:
        return None
    pp = com_get(surface, "PlaneParams", None)
    if not pp or len(pp) < 6:
        return None
    n = _canonical_normal((safe_float(pp[0]), safe_float(pp[1]), safe_float(pp[2])))
    if n is None:
        return None
    root = (
        safe_float(pp[3]) * 1000.0,
        safe_float(pp[4]) * 1000.0,
        safe_float(pp[5]) * 1000.0,
    )
    return {"normal": n, "root_mm": root}


def _extract_targeted_planar_faces(swModel, logical_entities, core_debug, feature_by_axis, overall_box_mm):
    """
    V7.6：只扫描 Core + 特征轴相关少量 Body，但允许任意方向 Planar Face。
    一个 Face 只在“Core 或当前轴归属特征 Body”上下文中进入对应轴，避免跨轴污染。
    """
    out = {a: [] for a in AXES}
    diag = {
        "target_body_count": 0,
        "body_diagnostics": [],
        "raw_face_count": 0,
        "planar_face_count": 0,
        "axis_compatible_face_count": {a: 0 for a in AXES},
        "oblique_planar_face_count": 0,
    }
    if not CONFIG.get("REAL_FACE_DIMENSION_ENABLE", True):
        return out, diag

    bodies = get_part_bodies(swModel)
    if not bodies:
        return out, diag

    _, body_to_logical = _logical_to_physical_body_map(logical_entities)
    core_lids = set(int(v) for v in core_debug.get("member_entity_indices", []))
    feature_lids_by_axis = {a: set(int(v) for v in feature_by_axis.get(a, [])) for a in AXES}

    target_body_ids = set()
    for axis in AXES:
        ids, _ = _axis_target_body_indices(axis, logical_entities, core_debug, feature_by_axis)
        target_body_ids.update(ids)
    if not CONFIG.get("REAL_FACE_TARGETED_BODY_ONLY", True):
        target_body_ids = set(range(len(bodies)))

    diag["target_body_count"] = len(target_body_ids)
    log_progress(f"V7.6：任意方向真实平面精测，目标 Body {len(target_body_ids)} / {len(bodies)} 个。")

    min_axis_comp = float(CONFIG.get("REAL_FACE_MIN_AXIS_COMPONENT", 0.20))

    for bi in sorted(target_body_ids):
        if bi < 0 or bi >= len(bodies):
            continue
        body = bodies[bi]
        logical_id = body_to_logical.get(bi)
        is_core = logical_id in core_lids
        feature_axes = [a for a in AXES if logical_id in feature_lids_by_axis[a]]
        allowed_axes = AXES if is_core else feature_axes
        if not allowed_axes:
            continue

        bdiag = {"body_index": int(bi), "logical_entity_index": logical_id, "allowed_axes": list(allowed_axes)}
        faces = _body_faces_targeted(body, bdiag)
        diag["raw_face_count"] += len(faces)
        if not faces:
            diag["body_diagnostics"].append(bdiag)
            continue

        planar_on_body = 0
        axis_added = {a: 0 for a in AXES}
        for fi, face in enumerate(faces):
            surface = com_call(face, "GetSurface", default=None)
            if surface is None:
                surface = com_get(face, "GetSurface", None)
            plane = _face_plane_record(surface)
            if plane is None:
                continue
            planar_on_body += 1
            diag["planar_face_count"] += 1
            normal = plane["normal"]
            root = plane["root_mm"]
            if max(abs(normal[i]) for i in range(3)) < 0.985:
                diag["oblique_planar_face_count"] += 1

            area_m2 = com_get(face, "GetArea", 0.0)
            area_mm2 = max(0.0, safe_float(area_m2) * 1e6)
            if area_mm2 <= 1e-8:
                continue

            fb = m_box_to_mm(com_call(face, "GetBox", default=None))
            if not fb:
                fb = m_box_to_mm(com_get(face, "GetBox", None))
            if not fb:
                continue

            roles = (["core"] if is_core else []) + [f"feature_{a}" for a in feature_axes]
            base = {
                "area_mm2": float(area_mm2),
                "body_index": int(bi),
                "logical_entity_index": logical_id,
                "face_index": int(fi),
                "normal": tuple(normal),
                "root_mm": tuple(root),
                "box_mm": fb,
                "roles": roles,
            }
            for axis in allowed_axes:
                ai = AXIS_INDEX[axis]
                if abs(normal[ai]) < min_axis_comp:
                    continue
                rec = dict(base)
                rec["analysis_axis"] = axis
                rec["axis_component"] = abs(normal[ai])
                out[axis].append(rec)
                axis_added[axis] += 1
                diag["axis_compatible_face_count"][axis] += 1

        bdiag["planar_face_count"] = planar_on_body
        bdiag["axis_added"] = axis_added
        diag["body_diagnostics"].append(bdiag)

    return out, diag


def _cluster_normal_families(faces):
    """按真实法向聚类；相反法向通过 canonical normal 自动视为同一族。"""
    if not faces:
        return []
    cos_tol = float(CONFIG.get("REAL_FACE_NORMAL_FAMILY_COS", 0.985))
    families = []
    for f in sorted(faces, key=lambda r: r.get("area_mm2", 0.0), reverse=True):
        n = _canonical_normal(f.get("normal", (0,0,0)))
        if n is None:
            continue
        chosen = None
        best_dot = -1.0
        for fam in families:
            d = abs(_v3_dot(n, fam["normal"]))
            if d >= cos_tol and d > best_dot:
                chosen = fam
                best_dot = d
        if chosen is None:
            families.append({"normal": n, "faces": [f]})
        else:
            chosen["faces"].append(f)
            # 面积加权更新代表法向，并再次 canonical 化。
            sx = sy = sz = sw = 0.0
            for x in chosen["faces"]:
                w = max(float(x.get("area_mm2", 0.0)), 1e-6)
                nn = _canonical_normal(x.get("normal", n)) or n
                sx += nn[0]*w; sy += nn[1]*w; sz += nn[2]*w; sw += w
            chosen["normal"] = _canonical_normal((sx/max(sw,1e-9), sy/max(sw,1e-9), sz/max(sw,1e-9))) or chosen["normal"]
    return families


def _merge_real_plane_groups(axis, faces):
    """V7.6：先按任意方向法向族聚类，再在每个族内按真实平面偏移量合并共面 Face。"""
    if not faces:
        return []
    tol = float(CONFIG.get("REAL_FACE_COPLANAR_TOL_MM", 0.18))
    families = _cluster_normal_families(faces)
    groups = []
    group_index = 0

    for fi, fam in enumerate(families):
        n = fam["normal"]
        u, v = _plane_basis(n)
        if u is None or v is None:
            continue
        enriched = []
        for face in fam["faces"]:
            root = face["root_mm"]
            plane_offset = _v3_dot(n, root)
            uv = _project_bbox_to_basis(face.get("box_mm"), u, v)
            if uv is None:
                continue
            rec = dict(face)
            rec["plane_offset_mm"] = float(plane_offset)
            rec["uv_bounds"] = uv
            enriched.append(rec)
        if not enriched:
            continue
        enriched.sort(key=lambda r: r["plane_offset_mm"])

        clusters = []
        for f in enriched:
            if not clusters:
                clusters.append([f]); continue
            prev = clusters[-1]
            wsum = sum(max(x["area_mm2"], 1e-6) for x in prev)
            center = sum(x["plane_offset_mm"]*max(x["area_mm2"],1e-6) for x in prev) / max(wsum,1e-9)
            if abs(f["plane_offset_mm"] - center) <= tol:
                prev.append(f)
            else:
                clusters.append([f])

        for grp in clusters:
            area_sum = sum(x["area_mm2"] for x in grp)
            off = sum(x["plane_offset_mm"]*max(x["area_mm2"],1e-6) for x in grp) / max(area_sum,1e-9)
            rx = sum(x["root_mm"][0]*max(x["area_mm2"],1e-6) for x in grp) / max(area_sum,1e-9)
            ry = sum(x["root_mm"][1]*max(x["area_mm2"],1e-6) for x in grp) / max(area_sum,1e-9)
            rz = sum(x["root_mm"][2]*max(x["area_mm2"],1e-6) for x in grp) / max(area_sum,1e-9)
            umins = [x["uv_bounds"][0] for x in grp]
            umaxs = [x["uv_bounds"][1] for x in grp]
            vmins = [x["uv_bounds"][2] for x in grp]
            vmaxs = [x["uv_bounds"][3] for x in grp]
            groups.append({
                "plane_group_index": group_index,
                "normal_family_index": fi,
                "analysis_axis": axis,
                "normal": tuple(n),
                "axis_component": abs(n[AXIS_INDEX[axis]]),
                "plane_offset_mm": float(off),
                "axis_anchor_mm": (rx, ry, rz)[AXIS_INDEX[axis]],
                "root_mm": (rx, ry, rz),
                "area_mm2": float(area_sum),
                "u_min": min(umins), "u_max": max(umaxs),
                "v_min": min(vmins), "v_max": max(vmaxs),
                "body_indices": sorted(set(x["body_index"] for x in grp)),
                "logical_entity_indices": sorted(set(x["logical_entity_index"] for x in grp if x["logical_entity_index"] is not None)),
                "roles": sorted(set(role for x in grp for role in x.get("roles", []))),
                "face_refs": [
                    {"body_index": x["body_index"], "face_index": x["face_index"], "area_mm2": x["area_mm2"]}
                    for x in grp
                ],
            })
            group_index += 1
    return groups


def _rect_overlap_ratio_to_smaller(a, b):
    iu = max(0.0, min(a["u_max"], b["u_max"]) - max(a["u_min"], b["u_min"]))
    iv = max(0.0, min(a["v_max"], b["v_max"]) - max(a["v_min"], b["v_min"]))
    inter = iu * iv
    aa = max((a["u_max"]-a["u_min"]) * (a["v_max"]-a["v_min"]), 1e-9)
    ab = max((b["u_max"]-b["u_min"]) * (b["v_max"]-b["v_min"]), 1e-9)
    return inter / max(min(aa, ab), 1e-9)


def _nearest_internal_boundary_distance(pos, bbox_boundaries):
    vals = list(bbox_boundaries or [])
    if len(vals) > 2:
        vals = vals[1:-1]
    if not vals:
        return 1e9
    return min(abs(float(pos) - float(v)) for v in vals)


def _bbox_segment_hints(boundaries):
    vals = sorted(float(v) for v in (boundaries or []))
    return [(vals[i], vals[i+1], vals[i+1]-vals[i]) for i in range(len(vals)-1)]


def _build_real_face_dimension_pairs(axis, plane_groups, bbox_boundaries, core_debug, feature_by_axis, overall_box_mm):
    """
    V7.6：只在同一真实法向族内配对平面，距离沿局部法向计算。
    粗筛 BBox 的相邻段长度只作为“投影提示”：
        local_distance * |normal·axis| ≈ bbox_projected_step
    这样可把例如 9.70 mm 的真实斜面法向距离与 6.64 mm 的全局 Z 投影关联起来。
    """
    if len(plane_groups) < 2:
        return []

    core_lids = set(int(v) for v in core_debug.get("member_entity_indices", []))
    feat_lids = set(int(v) for v in feature_by_axis.get(axis, []))
    overall_len = max(box_len(overall_box_mm, axis), 1e-9)
    model_diag = math.sqrt(sum(max(box_len(overall_box_mm, a), 0.0)**2 for a in AXES))
    min_dist = float(CONFIG.get("REAL_FACE_PAIR_MIN_DISTANCE_MM", 0.45))
    max_dist = max(overall_len, model_diag*0.35) * float(CONFIG.get("REAL_FACE_PAIR_MAX_DISTANCE_RATIO", 0.70))
    min_overlap = float(CONFIG.get("REAL_FACE_PAIR_MIN_OVERLAP_RATIO", 0.20))
    hint_tol_mm = float(CONFIG.get("REAL_FACE_PROJECTED_HINT_TOL_MM", 2.0))
    hint_tol_ratio = float(CONFIG.get("REAL_FACE_PROJECTED_HINT_RATIO", 0.28))
    seg_hints = _bbox_segment_hints(bbox_boundaries)

    by_family = {}
    for g in plane_groups:
        by_family.setdefault(g.get("normal_family_index", -1), []).append(g)

    pairs = []
    for fam_idx, fam_groups in by_family.items():
        if len(fam_groups) < 2:
            continue
        fam_largest = max(g["area_mm2"] for g in fam_groups)
        min_area = max(
            float(CONFIG.get("REAL_FACE_MIN_AREA_MM2", 8.0)),
            fam_largest * float(CONFIG.get("REAL_FACE_MIN_AREA_RATIO_TO_FAMILY_MAX", 0.08)),
        )
        major = [g for g in fam_groups if g["area_mm2"] >= min_area]
        if len(major) < 2:
            continue

        n = major[0].get("normal", (0,0,1))
        axis_comp = abs(float(n[AXIS_INDEX[axis]]))
        for i in range(len(major)):
            a = major[i]
            for j in range(i+1, len(major)):
                b = major[j]
                dist = abs(float(b["plane_offset_mm"]) - float(a["plane_offset_mm"]))
                if dist < min_dist or dist > max_dist:
                    continue
                overlap = _rect_overlap_ratio_to_smaller(a, b)
                if overlap < min_overlap:
                    continue

                a_lids = set(a.get("logical_entity_indices", []))
                b_lids = set(b.get("logical_entity_indices", []))
                a_core = bool(a_lids & core_lids); b_core = bool(b_lids & core_lids)
                a_feat = bool(a_lids & feat_lids); b_feat = bool(b_lids & feat_lids)
                if (a_core and b_feat) or (b_core and a_feat):
                    role_class = "core_feature"; role_bonus = 2.6
                elif a_feat and b_feat:
                    role_class = "feature_feature"; role_bonus = 1.9
                elif a_feat or b_feat:
                    role_class = "feature_related"; role_bonus = 1.45
                elif a_core and b_core:
                    role_class = "core_core"; role_bonus = 0.75
                else:
                    role_class = "other"; role_bonus = 0.20

                area_norm = math.sqrt(
                    min(1.0, a["area_mm2"]/max(fam_largest,1e-9)) *
                    min(1.0, b["area_mm2"]/max(fam_largest,1e-9))
                )
                projected = dist * axis_comp

                best_seg = None
                best_err = 1e9
                for s0, s1, slen in seg_hints:
                    err = abs(projected - abs(slen))
                    tol = max(hint_tol_mm, abs(slen)*hint_tol_ratio)
                    if err < best_err:
                        best_err = err
                        best_seg = (s0, s1, slen, tol)
                projected_hint_ok = bool(best_seg and best_err <= best_seg[3])
                projected_bonus = 2.25 if projected_hint_ok else max(0.0, 0.65 - best_err/max(overall_len*0.20, 1e-6))

                # 局部法向越偏离全局轴，越能说明“这不是普通 XYZ 面”，但仍要求 axis_comp 有意义。
                oblique_bonus = 0.35 if axis_comp < 0.94 else 0.0
                score = role_bonus + overlap*1.6 + area_norm*1.35 + projected_bonus + oblique_bonus

                # 绘图锚点：若与某个 BBox 投影段高度吻合，就沿该粗筛段画线；
                # 文本数值仍是真实局部法向距离。
                if projected_hint_ok:
                    ds, de = sorted([best_seg[0], best_seg[1]])
                else:
                    ds, de = sorted([float(a.get("axis_anchor_mm", 0.0)), float(b.get("axis_anchor_mm", 0.0))])

                ang = math.degrees(math.acos(clamp(axis_comp, -1.0, 1.0))) if axis_comp <= 1.0 else 0.0
                pairs.append({
                    "axis": axis,
                    "start": ds,
                    "end": de,
                    "distance_mm": float(dist),
                    "projected_to_axis_mm": float(projected),
                    "normal": tuple(n),
                    "normal_angle_to_axis_deg": float(ang),
                    "dimension_kind": "axis_aligned" if axis_comp >= 0.985 else "oblique_local_normal",
                    "plane_a_offset_mm": a["plane_offset_mm"],
                    "plane_b_offset_mm": b["plane_offset_mm"],
                    "plane_a_axis_anchor_mm": a.get("axis_anchor_mm"),
                    "plane_b_axis_anchor_mm": b.get("axis_anchor_mm"),
                    "plane_a_area_mm2": a["area_mm2"],
                    "plane_b_area_mm2": b["area_mm2"],
                    "projection_overlap_ratio": overlap,
                    "role_class": role_class,
                    "bbox_projected_hint_ok": projected_hint_ok,
                    "bbox_projected_hint_error_mm": None if best_seg is None else best_err,
                    "bbox_projected_hint_segment_mm": None if best_seg is None else abs(best_seg[2]),
                    "score": score,
                    "normal_family_index": fam_idx,
                    "plane_a_group": a["plane_group_index"],
                    "plane_b_group": b["plane_group_index"],
                    "plane_a_body_indices": a["body_indices"],
                    "plane_b_body_indices": b["body_indices"],
                    "plane_a_face_refs": a["face_refs"],
                    "plane_b_face_refs": b["face_refs"],
                    "evidence": "real_planar_faces_local_normal",
                })

    pairs.sort(key=lambda p: (p["score"], min(p["plane_a_area_mm2"], p["plane_b_area_mm2"])), reverse=True)
    selected = []
    bbox_step_count = max(1, len(list(bbox_boundaries or [])) - 2)
    max_dims = min(max(1, int(CONFIG.get("REAL_FACE_MAX_DIMENSIONS_PER_AXIS", 3))), bbox_step_count)
    dedupe_tol = max(0.20, float(CONFIG.get("REAL_FACE_COPLANAR_TOL_MM", 0.18))*1.5)
    for p in pairs:
        duplicate = False
        for q in selected:
            same_distance = abs(p["distance_mm"] - q["distance_mm"]) <= dedupe_tol
            same_family = p.get("normal_family_index") == q.get("normal_family_index")
            same_display = abs(p["start"]-q["start"]) <= dedupe_tol and abs(p["end"]-q["end"]) <= dedupe_tol
            if same_display or (same_distance and same_family and p["role_class"] == q["role_class"]):
                duplicate = True; break
        if duplicate:
            continue
        selected.append(p)
        if len(selected) >= max_dims:
            break
    return sorted(selected, key=lambda p: (p["start"], p["end"]))


def attach_real_planar_face_dimensions(swModel, overall_box_mm, logical_entities, core_debug, feature_by_axis, axis_analysis):
    """V7.6：BBox 只粗筛位置；最终尺寸优先来自任意方向真实平面族的局部法向距离。"""
    for axis in AXES:
        axis_analysis[axis]["bbox_dimension_boundaries"] = list(axis_analysis[axis].get("boundaries", []))
        axis_analysis[axis]["real_plane_groups"] = []
        axis_analysis[axis]["real_face_dimensions"] = []
        axis_analysis[axis]["real_face_diagnostics"] = {}
        axis_analysis[axis]["dimension_source"] = "bbox_fallback"

    if not CONFIG.get("REAL_FACE_DIMENSION_ENABLE", True):
        return {a: [] for a in AXES}

    planar_faces, diagnostics = _extract_targeted_planar_faces(
        swModel, logical_entities, core_debug, feature_by_axis, overall_box_mm
    )
    for axis in AXES:
        groups = _merge_real_plane_groups(axis, planar_faces.get(axis, []))
        pairs = _build_real_face_dimension_pairs(
            axis, groups, axis_analysis[axis].get("boundaries", []),
            core_debug, feature_by_axis, overall_box_mm,
        )
        axis_diag = dict(diagnostics)
        axis_diag["analysis_axis"] = axis
        axis_diag["axis_face_count"] = len(planar_faces.get(axis, []))
        axis_diag["normal_family_count"] = len(set(g.get("normal_family_index") for g in groups)) if groups else 0
        axis_diag["plane_group_count"] = len(groups)
        axis_diag["selected_dimension_count"] = len(pairs)
        axis_analysis[axis]["real_plane_groups"] = groups
        axis_analysis[axis]["real_face_dimensions"] = pairs
        axis_analysis[axis]["real_face_diagnostics"] = axis_diag
        if pairs:
            axis_analysis[axis]["dimension_source"] = "real_planar_face_local_normal_pairs"
        elif len(planar_faces.get(axis, [])) > 0:
            axis_analysis[axis]["dimension_source"] = "bbox_fallback_after_real_face_scan"
        log_progress(
            f"V7.6 {axis}轴真实平面：兼容 Face {len(planar_faces.get(axis, []))}，"
            f"法向族 {axis_diag['normal_family_count']}，平面组 {len(groups)}，最终尺寸 {len(pairs)}。"
        )
    return planar_faces


def build_axis_analysis_records(axis, logical_entities, core_record, axis_feature_ids):
    """当前轴只使用一个合成 Core + 真正归属于当前轴的特征实体。"""
    wanted = set(axis_feature_ids)
    records = [core_record]
    records.extend(r for r in logical_entities if r["entity_index"] in wanted)
    return records


def _cluster_positions(values, total_len, force_min=None, force_max=None):
    tol = max(CONFIG["EVENT_MERGE_TOL_MM"], total_len * CONFIG["EVENT_MERGE_TOL_RATIO"])
    vals = sorted(float(v) for v in (values or []))
    groups = []
    for v in vals:
        if not groups or abs(v - sum(groups[-1]) / len(groups[-1])) > tol:
            groups.append([v])
        else:
            groups[-1].append(v)
    out = [sum(g) / len(g) for g in groups]

    if force_min is not None:
        out = [p for p in out if abs(p - force_min) > tol]
        out.append(float(force_min))
    if force_max is not None:
        out = [p for p in out if abs(p - force_max) > tol]
        out.append(float(force_max))
    return sorted(set(round(v, 9) for v in out))


def build_axis_events(axis, logical_entities, overall_box_mm):
    """Logical Entity 的 min/max 只生成候选事件面，不直接等同于台阶。"""
    vals = []
    for r in logical_entities:
        vals.extend([box_min(r["box"], axis), box_max(r["box"], axis)])
    total = max(box_len(overall_box_mm, axis), 1e-9)
    return _cluster_positions(
        vals, total,
        force_min=box_min(overall_box_mm, axis),
        force_max=box_max(overall_box_mm, axis),
    )


def _section_envelope(axis, pos, records, overall_box_mm):
    """
    计算 pos 截面处的稳健外包络。

    records 在 V6 中主要是 Logical Entity。仍然使用横截面积比例过滤局部小零件，
    但不会依据 Body 名称或产品类型做任何判断。
    """
    u_axis, v_axis = other_axes(axis)
    full_cross = max(box_len(overall_box_mm, u_axis) * box_len(overall_box_mm, v_axis), 1e-9)

    active = []
    for r in records:
        b = r["box"]
        if box_min(b, axis) - 1e-7 <= pos <= box_max(b, axis) + 1e-7:
            area = r["cross_area"][axis]
            if area > 1e-9:
                active.append((r, area))
    if not active:
        return None

    largest = max(area for _, area in active)
    if largest < full_cross * CONFIG["SECTION_BODY_AREA_REL_TO_OVERALL"]:
        return None

    threshold = max(
        largest * CONFIG["SECTION_BODY_AREA_REL_TO_LARGEST"],
        full_cross * CONFIG["SECTION_BODY_AREA_REL_TO_OVERALL"],
    )
    kept = [(r, area) for r, area in active if area >= threshold]
    if not kept:
        return None

    ui, vi = AXIS_INDEX[u_axis], AXIS_INDEX[v_axis]
    u_min = min(r["box"][ui] for r, _ in kept)
    u_max = max(r["box"][ui + 3] for r, _ in kept)
    v_min = min(r["box"][vi] for r, _ in kept)
    v_max = max(r["box"][vi + 3] for r, _ in kept)

    return {
        "u_axis": u_axis,
        "v_axis": v_axis,
        "u_min": u_min, "u_max": u_max,
        "v_min": v_min, "v_max": v_max,
        "width": max(0.0, u_max - u_min),
        "height": max(0.0, v_max - v_min),
        "center_u": 0.5 * (u_min + u_max),
        "center_v": 0.5 * (v_min + v_max),
        "entity_indices": sorted({r["entity_index"] for r, _ in kept}),
        "source_body_indices": sorted({bi for r, _ in kept for bi in r.get("member_entity_indices", [])}),
        "active_entity_count": len(active),
        "kept_entity_count": len(kept),
    }


def _envelope_change(axis, a, b, overall_box_mm):
    """比较两个截面外包络是否真的发生工程上显著变化。"""
    u_axis, v_axis = other_axes(axis)
    u_full = max(box_len(overall_box_mm, u_axis), 1e-9)
    v_full = max(box_len(overall_box_mm, v_axis), 1e-9)

    du0 = abs(a["u_min"] - b["u_min"])
    du1 = abs(a["u_max"] - b["u_max"])
    dv0 = abs(a["v_min"] - b["v_min"])
    dv1 = abs(a["v_max"] - b["v_max"])
    edge_mm = max(du0, du1, dv0, dv1)
    edge_rel = max(du0 / u_full, du1 / u_full, dv0 / v_full, dv1 / v_full)

    area_a = max(a["width"] * a["height"], 1e-9)
    area_b = max(b["width"] * b["height"], 1e-9)
    area_rel = abs(area_a - area_b) / max(area_a, area_b)
    center_rel = max(
        abs(a["center_u"] - b["center_u"]) / u_full,
        abs(a["center_v"] - b["center_v"]) / v_full,
    )

    significant = (
        (edge_mm >= CONFIG["STEP_MIN_EDGE_CHANGE_MM"] and edge_rel >= CONFIG["STEP_MIN_EDGE_CHANGE_RATIO"])
        or area_rel >= CONFIG["STEP_MIN_AREA_CHANGE_RATIO"]
        or center_rel >= CONFIG["STEP_MIN_CENTER_SHIFT_RATIO"]
    )
    strength = max(edge_rel * 2.2, area_rel * 1.25, center_rel * 2.0)
    return {
        "edge_change_mm": edge_mm,
        "edge_change_ratio": edge_rel,
        "area_change_ratio": area_rel,
        "center_shift_ratio": center_rel,
        "strength": strength,
        "significant": significant,
    }


def _rect_union_area(rects):
    """计算一组轴对齐二维矩形的并集面积。rect=(u0,v0,u1,v1)。"""
    cleaned = []
    xs = set()
    for r in rects or []:
        if not r or len(r) < 4:
            continue
        u0, v0, u1, v1 = map(float, r[:4])
        if u1 < u0:
            u0, u1 = u1, u0
        if v1 < v0:
            v0, v1 = v1, v0
        if u1 - u0 <= 1e-9 or v1 - v0 <= 1e-9:
            continue
        cleaned.append((u0, v0, u1, v1))
        xs.add(u0)
        xs.add(u1)
    if not cleaned or len(xs) < 2:
        return 0.0

    xs = sorted(xs)
    area = 0.0
    for xa, xb in zip(xs, xs[1:]):
        if xb - xa <= 1e-12:
            continue
        intervals = []
        xm = 0.5 * (xa + xb)
        for u0, v0, u1, v1 in cleaned:
            if u0 - 1e-12 <= xm <= u1 + 1e-12:
                intervals.append((v0, v1))
        if not intervals:
            continue
        intervals.sort()
        merged = []
        for a, b in intervals:
            if not merged or a > merged[-1][1] + 1e-12:
                merged.append([a, b])
            else:
                merged[-1][1] = max(merged[-1][1], b)
        covered_v = sum(max(0.0, b - a) for a, b in merged)
        area += (xb - xa) * covered_v
    return area


def _event_support_area(axis, position, records, overall_box_mm):
    """
    估算候选事件面真正由多大“端面”支撑。

    做法：找到在 position 附近开始/结束的 Logical Entity，将它们在正交平面上的
    Bounding Box 矩形求并集。这样可以过滤掉仅由小螺钉、小圆角拆体、小局部零件
    引起的事件，同时不要求 SolidWorks Face API 必须可用。
    """
    total_axis_len = max(box_len(overall_box_mm, axis), 1e-9)
    tol = max(CONFIG["EVENT_MERGE_TOL_MM"], total_axis_len * CONFIG["EVENT_MERGE_TOL_RATIO"])
    u_axis, v_axis = other_axes(axis)
    ui, vi = AXIS_INDEX[u_axis], AXIS_INDEX[v_axis]
    full_area = max(box_len(overall_box_mm, u_axis) * box_len(overall_box_mm, v_axis), 1e-9)

    rects = []
    entity_ids = []
    source_body_ids = []
    for r in records or []:
        b = r.get("box")
        if not b:
            continue
        d0 = abs(box_min(b, axis) - position)
        d1 = abs(box_max(b, axis) - position)
        if min(d0, d1) <= tol:
            u0, u1 = b[ui], b[ui + 3]
            v0, v1 = b[vi], b[vi + 3]
            if u1 - u0 > 1e-9 and v1 - v0 > 1e-9:
                rects.append((u0, v0, u1, v1))
                if "entity_index" in r:
                    entity_ids.append(r["entity_index"])
                source_body_ids.extend(r.get("member_entity_indices", []))

    support_area = _rect_union_area(rects)
    ratio = support_area / full_area if full_area > 1e-9 else 0.0
    return {
        "support_area_mm2": support_area,
        "support_area_ratio": ratio,
        "support_entity_count": len(set(entity_ids)),
        "support_entity_indices": sorted(set(entity_ids)),
        "support_body_indices": sorted(set(source_body_ids)),
    }


def validate_axis_events(axis, candidate_events, logical_entities, overall_box_mm):
    """
    V7.5：BBox候选面仍需通过“左右外包络变化”与“台阶支撑面积”验证。

    如果只是 CAD 将一个圆环/壳体切成两半，那么候选面左右的整体截面外包络基本相同，
    该事件会被标记为 suppressed_seam，而不是尺寸台阶。
    """
    if len(candidate_events) <= 2 or not CONFIG.get("VALIDATE_EVENT_BY_OUTER_ENVELOPE", True):
        return list(candidate_events), []

    kept = [candidate_events[0]]
    debug = []
    for i in range(1, len(candidate_events) - 1):
        prev_p, p, next_p = candidate_events[i - 1], candidate_events[i], candidate_events[i + 1]
        # 不在事件面本身取样，避免同时命中左右 Body 的边界。
        left_pos = 0.5 * (prev_p + p)
        right_pos = 0.5 * (p + next_p)
        left_env = _section_envelope(axis, left_pos, logical_entities, overall_box_mm)
        right_env = _section_envelope(axis, right_pos, logical_entities, overall_box_mm)

        if left_env is None and right_env is None:
            keep = False
            metrics = {"significant": False, "strength": 0.0}
            reason = "empty_both_sides"
        elif left_env is None or right_env is None:
            # 真正的外形出现/消失，应保留。
            keep = True
            metrics = {"significant": True, "strength": 9.0}
            reason = "outline_appears_or_disappears"
        else:
            metrics = _envelope_change(axis, left_env, right_env, overall_box_mm)
            keep = bool(metrics["significant"])
            reason = "outer_envelope_changed" if keep else "suppressed_seam_no_outer_change"

        # V7.5 粗筛阶段：即使外包络发生变化，也要求该事件面本身有足够大的几何支撑面积。
        # 外轮廓端点（首/尾）不经过这里；这里只过滤内部台阶。
        support = _event_support_area(axis, p, logical_entities, overall_box_mm)
        support_ok = (
            (not CONFIG.get("STEP_REQUIRE_SUPPORT_AREA", True))
            or support["support_area_ratio"] >= CONFIG["STEP_MIN_SUPPORT_AREA_RATIO"]
        )
        if keep and not support_ok:
            keep = False
            reason = "suppressed_small_step_support_area"

        debug.append({
            "position": p,
            "left_sample": left_pos,
            "right_sample": right_pos,
            "left_envelope": left_env,
            "right_envelope": right_env,
            "keep": keep,
            "reason": reason,
            "support_ok": support_ok,
            **support,
            **metrics,
        })
        if keep:
            kept.append(p)

    kept.append(candidate_events[-1])
    kept = _cluster_positions(
        kept,
        max(box_len(overall_box_mm, axis), 1e-9),
        force_min=box_min(overall_box_mm, axis),
        force_max=box_max(overall_box_mm, axis),
    )
    return kept, debug


def _limit_validated_events_to_segment_cap(axis, events, validation, overall_box_mm):
    """硬限制每个轴最多 MAX_SEGMENTS_PER_AXIS 段，优先保留强且支撑面积大的台阶。"""
    max_segments = max(1, int(CONFIG.get("MAX_SEGMENTS_PER_AXIS", 3)))
    max_internal = max(0, max_segments - 1)
    if len(events) <= 2 or len(events) - 2 <= max_internal:
        selected = set(events[1:-1])
        for d in validation:
            if d.get("keep"):
                d["selected_by_segment_cap"] = True
                d["final_keep"] = True
        return list(events), validation

    info_by_pos = {}
    for d in validation:
        if d.get("keep"):
            info_by_pos[round(float(d.get("position", 0.0)), 9)] = d

    ranked = []
    for p in events[1:-1]:
        d = info_by_pos.get(round(float(p), 9), {})
        strength = float(d.get("strength", 0.0) or 0.0)
        support = float(d.get("support_area_ratio", 0.0) or 0.0)
        # 强度反映轮廓变化；支撑面积反映“这个台阶面够不够大”。
        quality = strength * (0.65 + min(1.0, support)) + support * 0.35
        ranked.append((quality, support, strength, p))

    ranked.sort(reverse=True)
    keep_internal = {p for _, _, _, p in ranked[:max_internal]}
    limited = [events[0]] + sorted(keep_internal) + [events[-1]]

    for d in validation:
        if not d.get("keep"):
            d["final_keep"] = False
            continue
        p = float(d.get("position", 0.0))
        selected = any(abs(p - kp) <= 1e-7 for kp in keep_internal)
        d["selected_by_segment_cap"] = selected
        d["final_keep"] = selected
        if not selected:
            d["final_reason"] = "suppressed_by_max_segments"

    limited = _cluster_positions(
        limited,
        max(box_len(overall_box_mm, axis), 1e-9),
        force_min=box_min(overall_box_mm, axis),
        force_max=box_max(overall_box_mm, axis),
    )
    return limited, validation


def build_raw_axis_intervals(axis, logical_entities, overall_box_mm):
    candidate_events = build_axis_events(axis, logical_entities, overall_box_mm)
    events, validation = validate_axis_events(axis, candidate_events, logical_entities, overall_box_mm)
    events, validation = _limit_validated_events_to_segment_cap(
        axis, events, validation, overall_box_mm
    )
    intervals = []
    for a, b in zip(events, events[1:]):
        length = b - a
        if length <= max(1e-6, CONFIG["MIN_INTERVAL_MM"] * 0.15):
            continue
        mid = 0.5 * (a + b)
        env = _section_envelope(axis, mid, logical_entities, overall_box_mm)
        if env is None:
            continue
        intervals.append({"start": a, "end": b, "length": length, **env})
    return candidate_events, events, validation, intervals


def _merge_two_intervals(a, b):
    u_min = min(a["u_min"], b["u_min"])
    u_max = max(a["u_max"], b["u_max"])
    v_min = min(a["v_min"], b["v_min"])
    v_max = max(a["v_max"], b["v_max"])
    return {
        "start": min(a["start"], b["start"]),
        "end": max(a["end"], b["end"]),
        "length": max(a["end"], b["end"]) - min(a["start"], b["start"]),
        "u_axis": a["u_axis"], "v_axis": a["v_axis"],
        "u_min": u_min, "u_max": u_max,
        "v_min": v_min, "v_max": v_max,
        "width": u_max - u_min, "height": v_max - v_min,
        "center_u": 0.5 * (u_min + u_max),
        "center_v": 0.5 * (v_min + v_max),
        "entity_indices": sorted(set(a.get("entity_indices", [])) | set(b.get("entity_indices", []))),
        "source_body_indices": sorted(set(a.get("source_body_indices", [])) | set(b.get("source_body_indices", []))),
        "active_entity_count": max(a.get("active_entity_count", 0), b.get("active_entity_count", 0)),
        "kept_entity_count": max(a.get("kept_entity_count", 0), b.get("kept_entity_count", 0)),
    }


def simplify_axis_intervals(axis, raw_intervals, overall_box_mm):
    if not raw_intervals:
        return []
    tol = CONFIG["CONTIGUOUS_TOL_MM"]
    merged = [dict(raw_intervals[0])]
    for cur in raw_intervals[1:]:
        prev = merged[-1]
        contiguous = abs(cur["start"] - prev["end"]) <= tol
        metrics = _envelope_change(axis, prev, cur, overall_box_mm) if contiguous else None
        if contiguous and metrics and not metrics["significant"]:
            merged[-1] = _merge_two_intervals(prev, cur)
        else:
            merged.append(dict(cur))

    max_segments = max(1, int(CONFIG["MAX_SEGMENTS_PER_AXIS"]))
    guard = 0
    while len(merged) > max_segments and guard < 100:
        candidates = []
        for i in range(len(merged) - 1):
            if abs(merged[i]["end"] - merged[i + 1]["start"]) > tol:
                continue
            m = _envelope_change(axis, merged[i], merged[i + 1], overall_box_mm)
            candidates.append((m["strength"], i))
        if not candidates:
            break
        _, i = min(candidates, key=lambda x: x[0])
        merged[i] = _merge_two_intervals(merged[i], merged[i + 1])
        merged.pop(i + 1)
        guard += 1
    return merged


def analyze_axis_events(axis, logical_entities, overall_box_mm):
    candidate_events, events, validation, raw = build_raw_axis_intervals(axis, logical_entities, overall_box_mm)
    segments = simplify_axis_intervals(axis, raw, overall_box_mm)

    steps = []
    for i in range(len(segments) - 1):
        left, right = segments[i], segments[i + 1]
        if abs(left["end"] - right["start"]) > CONFIG["CONTIGUOUS_TOL_MM"]:
            continue
        m = _envelope_change(axis, left, right, overall_box_mm)
        if m["significant"]:
            steps.append({
                "position": 0.5 * (left["end"] + right["start"]),
                "left_segment": i,
                "right_segment": i + 1,
                **m,
            })

    boundaries = []
    for seg in segments:
        boundaries.extend([seg["start"], seg["end"]])
    boundaries = _cluster_positions(boundaries, max(box_len(overall_box_mm, axis), 1e-9))
    score = sum(st["strength"] for st in steps) + len(steps) * 0.75
    suppressed_count = sum(1 for d in validation if not d.get("keep"))
    return {
        "axis": axis,
        "candidate_events": candidate_events,
        "events": events,
        "event_validation": validation,
        "suppressed_seam_count": suppressed_count,
        "raw_intervals": raw,
        "segments": segments,
        "steps": steps,
        "boundaries": boundaries,
        "score": score,
    }


def _cell_center(box6):
    return (0.5 * (box6[0] + box6[3]), 0.5 * (box6[1] + box6[4]), 0.5 * (box6[2] + box6[5]))


def _point_inside_box(pt, box6, tol=1e-7):
    return (
        box6[0] - tol <= pt[0] <= box6[3] + tol
        and box6[1] - tol <= pt[1] <= box6[4] + tol
        and box6[2] - tol <= pt[2] <= box6[5] + tol
    )


def build_orthogonal_envelope_grid(axis_analysis, logical_entities, overall_box_mm):
    contributor_ids = set()
    for data in axis_analysis.values():
        for seg in data.get("segments", []):
            contributor_ids.update(seg.get("entity_indices", []))

    contributors = [r for r in logical_entities if r["entity_index"] in contributor_ids]
    if not contributors:
        contributors = list(logical_entities)

    axis_bounds = {}
    for axis in AXES:
        vals = [box_min(overall_box_mm, axis), box_max(overall_box_mm, axis)]
        # 尺寸链边界来自当前轴分析。
        vals.extend(axis_analysis[axis].get("boundaries", []))
        # V7 绘图几何还需要保留 Core / Feature 在其它轴上的真实宽度。
        # 这些边界只用于中央包络造型，不会自动生成该轴尺寸分段。
        for r in contributors:
            vals.extend([box_min(r["box"], axis), box_max(r["box"], axis)])
        axis_bounds[axis] = _cluster_positions(
            vals, max(box_len(overall_box_mm, axis), 1e-9),
            force_min=box_min(overall_box_mm, axis), force_max=box_max(overall_box_mm, axis),
        )

    nx = max(0, len(axis_bounds["X"]) - 1)
    ny = max(0, len(axis_bounds["Y"]) - 1)
    nz = max(0, len(axis_bounds["Z"]) - 1)
    theoretical = nx * ny * nz
    while theoretical > CONFIG["MAX_GRID_CELLS"]:
        axis = max(AXES, key=lambda a: len(axis_bounds[a]))
        vals = axis_bounds[axis]
        if len(vals) <= 3:
            break
        gaps = [(vals[i + 1] - vals[i], i) for i in range(len(vals) - 1)]
        _, gi = min(gaps, key=lambda x: x[0])
        remove_i = gi + 1 if 0 < gi + 1 < len(vals) - 1 else gi
        if 0 < remove_i < len(vals) - 1:
            vals.pop(remove_i)
        else:
            break
        nx = max(0, len(axis_bounds["X"]) - 1)
        ny = max(0, len(axis_bounds["Y"]) - 1)
        nz = max(0, len(axis_bounds["Z"]) - 1)
        theoretical = nx * ny * nz

    cells = []
    for ix in range(len(axis_bounds["X"]) - 1):
        x0, x1 = axis_bounds["X"][ix], axis_bounds["X"][ix + 1]
        if x1 - x0 <= 1e-6:
            continue
        for iy in range(len(axis_bounds["Y"]) - 1):
            y0, y1 = axis_bounds["Y"][iy], axis_bounds["Y"][iy + 1]
            if y1 - y0 <= 1e-6:
                continue
            for iz in range(len(axis_bounds["Z"]) - 1):
                z0, z1 = axis_bounds["Z"][iz], axis_bounds["Z"][iz + 1]
                if z1 - z0 <= 1e-6:
                    continue
                cb = [x0, y0, z0, x1, y1, z1]
                c = _cell_center(cb)
                hit = None
                for r in contributors:
                    if _point_inside_box(c, r["box"]):
                        hit = r["entity_index"]
                        break
                if hit is not None:
                    cells.append({"ix": ix, "iy": iy, "iz": iz, "box": cb, "source_entity": hit})

    if not cells:
        cells = [{"ix": 0, "iy": 0, "iz": 0, "box": list(overall_box_mm), "source_entity": None}]
        axis_bounds = {a: [box_min(overall_box_mm, a), box_max(overall_box_mm, a)] for a in AXES}

    return axis_bounds, cells, sorted(contributor_ids)


def extract_entity_event_envelope(swModel, overall_box_mm):
    physical_entities = extract_entity_records(swModel, overall_box_mm)

    if not physical_entities:
        axis_analysis = {}
        for axis in AXES:
            u, v = other_axes(axis)
            ui, vi = AXIS_INDEX[u], AXIS_INDEX[v]
            seg = {
                "start": box_min(overall_box_mm, axis), "end": box_max(overall_box_mm, axis),
                "length": box_len(overall_box_mm, axis),
                "u_axis": u, "v_axis": v,
                "u_min": overall_box_mm[ui], "u_max": overall_box_mm[ui + 3],
                "v_min": overall_box_mm[vi], "v_max": overall_box_mm[vi + 3],
                "width": box_len(overall_box_mm, u), "height": box_len(overall_box_mm, v),
                "center_u": 0.5 * (overall_box_mm[ui] + overall_box_mm[ui + 3]),
                "center_v": 0.5 * (overall_box_mm[vi] + overall_box_mm[vi + 3]),
                "entity_indices": [], "source_body_indices": [],
            }
            axis_analysis[axis] = {
                "axis": axis, "candidate_events": [seg["start"], seg["end"]],
                "events": [seg["start"], seg["end"]], "event_validation": [],
                "suppressed_seam_count": 0, "raw_intervals": [seg], "segments": [seg],
                "steps": [], "boundaries": [seg["start"], seg["end"]], "score": 0.0,
                "analysis_entity_indices": [],
                "attributed_feature_entity_indices": [],
                "bbox_dimension_boundaries": [seg["start"], seg["end"]],
                "real_plane_groups": [],
                "real_face_dimensions": [],
                "dimension_source": "bbox_fallback",
            }
        logical_entities = []
        primary = "X"
        grid_bounds = {a: [box_min(overall_box_mm, a), box_max(overall_box_mm, a)] for a in AXES}
        grid_cells = [{"ix": 0, "iy": 0, "iz": 0, "box": list(overall_box_mm), "source_entity": None}]
        contributor_ids = []
        core_record = _make_geom_record(-1, "CORE_ENVELOPE", overall_box_mm, overall_box_mm, [], "core")
        core_debug = {
            "axis": None,
            "member_entity_indices": [],
            "box_mm": list(overall_box_mm),
            "score": 0.0,
            "candidate_group_count": 0,
            "top_candidates": [],
        }
        attribution = {}
        by_axis = {a: [] for a in AXES}
    else:
        logical_entities = build_logical_entities(physical_entities, overall_box_mm)

        # V7 核心：先识别 Core，再做特征轴归属。
        core_record, core_debug = detect_core_envelope(logical_entities, overall_box_mm)
        attribution, by_axis = attribute_feature_axes(
            logical_entities, core_record, core_debug, overall_box_mm
        )

        axis_analysis = {}
        all_analysis_records = {core_record["entity_index"]: core_record}
        for axis in AXES:
            records = build_axis_analysis_records(
                axis, logical_entities, core_record, by_axis.get(axis, [])
            )
            for r in records:
                all_analysis_records[r["entity_index"]] = r

            data = analyze_axis_events(axis, records, overall_box_mm)
            data["analysis_entity_indices"] = [r["entity_index"] for r in records]
            data["attributed_feature_entity_indices"] = list(by_axis.get(axis, []))
            axis_analysis[axis] = data

        # V7.6：BBox/Logical Entity 只负责粗筛和包络；最终台阶尺寸优先用任意方向真实平面族的局部法向距离。
        attach_real_planar_face_dimensions(
            swModel, overall_box_mm, logical_entities, core_debug, by_axis, axis_analysis
        )

        forced = str(CONFIG.get("PRIMARY_DISPLAY_AXIS", "AUTO")).upper()
        primary = forced if forced in AXES else max(AXES, key=lambda a: axis_analysis[a]["score"])

        # 网格也只使用 Core + 至少归属于一个轴的特征实体，
        # 避免内部电子件/拆体边界把中央示意图切得过碎。
        envelope_records = [core_record]
        feature_union = set(eid for ids in by_axis.values() for eid in ids)
        envelope_records.extend(
            r for r in logical_entities if r["entity_index"] in feature_union
        )
        grid_bounds, grid_cells, contributor_ids = build_orthogonal_envelope_grid(
            axis_analysis, envelope_records, overall_box_mm
        )

    for axis in AXES:
        data = axis_analysis[axis]
        log_progress(
            f"{axis} 轴：归属特征 {len(data.get('attributed_feature_entity_indices', []))}，"
            f"候选事件 {len(data.get('candidate_events', []))} -> 验证后 {len(data.get('events', []))}，"
            f"抑制假接缝 {data.get('suppressed_seam_count', 0)}，"
            f"简化区间 {len(data.get('segments', []))}，显著台阶 {len(data.get('steps', []))}。"
        )

    primary_segments = axis_analysis[primary]["segments"]
    return {
        "extraction_mode": "CORE_AXIS_ATTRIBUTION_LOCAL_NORMAL_REAL_FACE_V7_6",
        "feature_axis": primary,
        "primary_display_axis": primary,
        "axis_scores": {a: axis_analysis[a]["score"] for a in AXES},
        "axis_analysis": axis_analysis,
        "segments": primary_segments,
        "entity_count": len(physical_entities),
        "body_count": len(physical_entities),
        "logical_entity_count": len(logical_entities),
        "contributor_entity_count": len(contributor_ids),
        "contributor_entity_indices": contributor_ids,
        "entity_records": physical_entities,
        "logical_entity_records": logical_entities,
        "core_record": core_record,
        "core_debug": core_debug,
        "feature_axis_attribution": attribution,
        "feature_entities_by_axis": by_axis,
        "grid_bounds": grid_bounds,
        "grid_cells": grid_cells,
        "face_count": sum(len(axis_analysis[a].get("real_plane_groups", [])) for a in AXES),
        "merged_planes": {a: [] for a in AXES},
        "cylinders": {a: [] for a in AXES},
    }


def extract_feature_envelope(swModel, overall_box_mm):
    """V7.6 主入口：BBox 粗筛 + Core/特征轴归属 + 任意方向 Planar Face 局部法向精测。"""
    log_progress("开始 V7.6：BBox 粗筛 + Local-Normal Real Planar Face 精测...")
    data = extract_entity_event_envelope(swModel, overall_box_mm)
    core = data.get("core_debug", {})
    log_progress(
        f"V7.6 分析完成：可见 Body {data.get('entity_count', 0)}，"
        f"Logical Entity {data.get('logical_entity_count', 0)}，"
        f"Core轴 {core.get('axis')} / Core实体 {len(core.get('member_entity_indices', []))}，"
        f"主显示轴 {data.get('primary_display_axis')}，网格单元 {len(data.get('grid_cells', []))}。"
    )
    return data


# ============================================================
# 特征包络绘制
# ============================================================

def make_projector(overall_box_mm, img_w, img_h, view_matrix=None, safe_rect=None):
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

    # 展示层安全区域：中央包络图尽量限制在标题/分析框之外。
    # safe_rect = (left, top, right, bottom)，由绘图函数根据图例位置传入。
    if safe_rect is None:
        safe_rect = (img_w * 0.12, img_h * 0.22, img_w * 0.88, img_h * 0.82)
    sl, st, sr, sb = safe_rect
    region_w = max(sr - sl, img_w * 0.25)
    region_h = max(sb - st, img_h * 0.25)
    # 再留一圈内部余量，给总尺寸/链式尺寸的引线与数字使用。
    safe_w = region_w * 0.70
    safe_h = region_h * 0.70
    scale = min(safe_w / proj_w, safe_h / proj_h)

    cx_raw, cy_raw = 0.5 * (min_px + max_px), 0.5 * (min_py + max_py)
    ox, oy = 0.5 * (sl + sr), 0.5 * (st + sb) + img_h * 0.015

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


def _rects_overlap(a, b, pad=4):
    return not (
        a[2] + pad <= b[0] or b[2] + pad <= a[0] or
        a[3] + pad <= b[1] or b[3] + pad <= a[1]
    )


def _label_rect(tx, ty, tw, th, pad_x=5, pad_y=3):
    return (tx - pad_x, ty - pad_y, tx + tw + pad_x, ty + th + pad_y)


def _clamp_label_origin(tx, ty, tw, th, img_w, img_h, margin=8):
    tx = min(max(tx, margin), max(margin, img_w - tw - margin))
    ty = min(max(ty, margin), max(margin, img_h - th - margin))
    return tx, ty


def _choose_nonoverlap_label_position(mid_x, mid_y, nx, ny, tx0, ty0, tw, th,
                                      img_w, img_h, reserved_rects=None, used_rects=None,
                                      lane_gap=None, first_lane=0):
    """沿尺寸线法向向外错层摆放文字，避免同轴多尺寸和图例互相压字。"""
    reserved_rects = reserved_rects or []
    used_rects = used_rects if used_rects is not None else []
    lane_gap = lane_gap or max(16, int(th * 1.25))

    # 先从建议层开始向外找；若仍冲突，再沿切向小幅交替移动。
    tx_vec, ty_vec = -ny, nx
    for attempt in range(18):
        lane = first_lane + attempt
        outward = lane * lane_gap
        tangent = 0.0
        if attempt >= 8:
            step = 1 + (attempt - 8) // 2
            tangent = (1 if attempt % 2 == 0 else -1) * step * max(12, tw * 0.18)
        tx = tx0 + nx * outward + tx_vec * tangent
        ty = ty0 + ny * outward + ty_vec * tangent
        tx, ty = _clamp_label_origin(tx, ty, tw, th, img_w, img_h)
        r = _label_rect(tx, ty, tw, th)
        if any(_rects_overlap(r, rr, pad=8) for rr in reserved_rects):
            continue
        if any(_rects_overlap(r, rr, pad=5) for rr in used_rects):
            continue
        return tx, ty, r, outward, tangent

    tx, ty = _clamp_label_origin(tx0, ty0, tw, th, img_w, img_h)
    r = _label_rect(tx, ty, tw, th)
    return tx, ty, r, 0.0, 0.0


def _leader_anchor_on_label_rect(rect, target):
    """返回标签矩形上最接近 target 的连接点。"""
    x0, y0, x1, y1 = rect
    tx, ty = target
    cx = min(max(tx, x0), x1)
    cy = min(max(ty, y0), y1)

    # target 投影在矩形内部时，选最近的边，避免引线从文字中间穿出。
    if x0 <= tx <= x1 and y0 <= ty <= y1:
        d = [
            (abs(tx - x0), (x0, ty)),
            (abs(tx - x1), (x1, ty)),
            (abs(ty - y0), (tx, y0)),
            (abs(ty - y1), (tx, y1)),
        ]
        return min(d, key=lambda it: it[0])[1]
    return (cx, cy)


def _draw_leader_to_target(draw, rect, target, color, line_w, arrow_size=8, bend=None):
    """标签矩形 -> 引导线 -> 箭头 -> target。箭头尖端始终落在 target。"""
    anchor = _leader_anchor_on_label_rect(rect, target)
    leader_col = tuple(int(c * 0.86 + 255 * 0.14) for c in color)
    w = max(1, line_w - 1)

    if bend is None:
        draw.line([anchor, target], fill=leader_col, width=w)
        shaft = (anchor[0] - target[0], anchor[1] - target[1])
    else:
        draw.line([anchor, bend, target], fill=leader_col, width=w)
        shaft = (bend[0] - target[0], bend[1] - target[1])

    draw_arrow_head(draw, target, shaft, color, size=max(7, arrow_size), width=w)


def draw_dynamic_dimension(draw, project, screen_center, pA3, pB3, label, color, font, line_w, offset_px,
                           img_w=None, img_h=None, reserved_rects=None, used_label_rects=None,
                           first_lane=0):
    """
    V7.3 总尺寸：尺寸线上不再放数字。

    尺寸线本体只保留工程尺寸线/端部箭头；文字被放到尺寸线外侧，
    并通过带箭头的引导线指向尺寸线中点。这样总尺寸和分段尺寸采用一致语言。
    """
    pA, pB = project(*pA3), project(*pB3)
    dx, dy = pB[0] - pA[0], pB[1] - pA[1]
    length = math.hypot(dx, dy)
    if length < 1e-6:
        return None

    txv, tyv = dx / length, dy / length
    nx, ny = -tyv, txv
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
    draw_arrow_head(draw, a, (b[0] - a[0], b[1] - a[1]), color,
                    size=max(8, line_w * 4), width=line_w)
    draw_arrow_head(draw, b, (a[0] - b[0], a[1] - b[1]), color,
                    size=max(8, line_w * 4), width=line_w)

    target = (0.5 * (a[0] + b[0]), 0.5 * (a[1] + b[1]))
    tw, th = text_size(draw, label, font)

    # 总尺寸标签统一放到尺寸线更外侧；不同轴/first_lane 再错开一层。
    label_out = max(th * 2.0, 26) + first_lane * max(th * 0.75, 13)
    tx0 = target[0] + nx * label_out - tw / 2
    ty0 = target[1] + ny * label_out - th / 2

    if img_w is not None and img_h is not None:
        tx, ty, rect, outward, tangent = _choose_nonoverlap_label_position(
            target[0], target[1], nx, ny,
            tx0, ty0, tw, th, img_w, img_h,
            reserved_rects=reserved_rects, used_rects=used_label_rects,
            first_lane=max(1, first_lane),
        )
    else:
        tx, ty = tx0, ty0
        rect = _label_rect(tx, ty, tw, th)

    # 先画引导线，再盖白底文字。
    _draw_leader_to_target(
        draw, rect, target, color, line_w,
        arrow_size=max(8, line_w * 3),
    )

    draw.rectangle([tx - 5, ty - 3, tx + tw + 5, ty + th + 3], fill=(255, 255, 255))
    draw.text((tx, ty), label, fill=color, font=font)

    if used_label_rects is not None:
        used_label_rects.append(rect)
    return rect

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


def _box_face_vertices(box6):
    x0, y0, z0, x1, y1, z1 = box6
    return {
        "-X": [(x0,y0,z0),(x0,y1,z0),(x0,y1,z1),(x0,y0,z1)],
        "+X": [(x1,y0,z0),(x1,y0,z1),(x1,y1,z1),(x1,y1,z0)],
        "-Y": [(x0,y0,z0),(x0,y0,z1),(x1,y0,z1),(x1,y0,z0)],
        "+Y": [(x0,y1,z0),(x1,y1,z0),(x1,y1,z1),(x0,y1,z1)],
        "-Z": [(x0,y0,z0),(x1,y0,z0),(x1,y1,z0),(x0,y1,z0)],
        "+Z": [(x0,y0,z1),(x0,y1,z1),(x1,y1,z1),(x1,y0,z1)],
    }


def _draw_v6_grid_envelope(draw, overlay, project, depth_func, cells, line_w):
    """
    绘制 V6 正交阶梯包络。

    与逐 Cell 线框不同，这里先找“暴露面”，再消除同一平面上相邻 Cell
    之间的内部网格线，只保留真实外轮廓边 / 折线边。
    """
    occupied = {(c["ix"], c["iy"], c["iz"]): c for c in cells}
    dirs = {
        "-X": (-1,0,0), "+X": (1,0,0),
        "-Y": (0,-1,0), "+Y": (0,1,0),
        "-Z": (0,0,-1), "+Z": (0,0,1),
    }
    faces = []
    edge_use = {}

    def pkey(p):
        return tuple(round(float(v), 6) for v in p)

    def ekey(a, b):
        aa, bb = pkey(a), pkey(b)
        return tuple(sorted((aa, bb)))

    for key, cell in occupied.items():
        ix, iy, iz = key
        fv = _box_face_vertices(cell["box"])
        for face_name, delta in dirs.items():
            nb = (ix + delta[0], iy + delta[1], iz + delta[2])
            if nb in occupied:
                continue
            verts = fv[face_name]
            depth = sum(depth_func(*p) for p in verts) / 4.0
            faces.append((depth, face_name, verts))
            for i in range(4):
                k = ekey(verts[i], verts[(i + 1) % 4])
                edge_use.setdefault(k, []).append(face_name)

    # 远面先填充。
    faces.sort(key=lambda x: x[0])
    for _, _, verts in faces:
        pts = [project(*p) for p in verts]
        overlay.polygon(pts, fill=(70, 165, 245, 30))

    # 只画真正的外边 / 折线边：
    # - 仅被一个暴露面使用 -> 外轮廓边
    # - 被多个不同朝向面使用 -> 几何折边
    # - 被两个同朝向面使用 -> 同一大平面内部的网格分界，省略
    for k, normals in edge_use.items():
        unique_normals = set(normals)
        if len(normals) > 1 and len(unique_normals) == 1:
            continue
        a, b = k
        draw.line([project(*a), project(*b)], fill=(24,118,230), width=line_w)


def _edge_point_for_axis(pA, pB, axis, value):
    # pA/pB 来自与某一全局轴平行的 bbox edge，另外两坐标相同。
    out = [pA[0], pA[1], pA[2]]
    out[AXIS_INDEX[axis]] = value
    return tuple(out)


def _draw_axis_chain_dimensions(draw, project, screen_center, overall_box_mm, axis, boundaries,
                                font, line_w, img_w, img_h, band_index=0,
                                reserved_rects=None, used_label_rects=None):
    """
    V7.3：尺寸链只画线段；所有尺寸数字都改成“外置标签 + 箭头引导线”。

    设计原则：
      1) 同一轴所有分段共用一条尺寸链轨道，链条上不放任何数字；
      2) 每个分段的目标点为该段线段中点；
      3) 标签放在链条更外侧的标签轨道上，并保持与分段顺序一致；
      4) 标签通过引导线 + 箭头明确指向对应分段；
      5) 标签若互相/与标题图例冲突，只沿切向滑动或向外增加一层，
         不再把文字自由散落到尺寸链附近。
    """
    if not boundaries or len(boundaries) < 3:
        return

    boundaries = sorted(boundaries)
    max_dims = max(1, int(CONFIG["MAX_CHAIN_DIMENSIONS_PER_AXIS"]))
    if len(boundaries) - 1 > max_dims:
        idxs = [round(i * (len(boundaries) - 1) / max_dims) for i in range(max_dims + 1)]
        boundaries = [boundaries[i] for i in sorted(set(idxs))]

    edge = get_best_edge_for_axis(project, overall_box_mm, axis, screen_center)
    if not edge:
        return

    pA3, pB3 = edge
    pA2, pB2 = project(*pA3), project(*pB3)
    dx, dy = pB2[0] - pA2[0], pB2[1] - pA2[1]
    length = math.hypot(dx, dy)
    if length < 1e-6:
        return

    txv, tyv = dx / length, dy / length
    nx, ny = -tyv, txv
    mx, my = 0.5 * (pA2[0] + pB2[0]), 0.5 * (pA2[1] + pB2[1])
    vx, vy = mx - screen_center[0], my - screen_center[1]
    if nx * vx + ny * vy < 0:
        nx, ny = -nx, -ny

    colors = {"X": (215, 55, 55), "Y": (45, 155, 65), "Z": (50, 95, 215)}
    col = colors[axis]
    guide = (176, 184, 194)

    # 一根公共尺寸链；三个轴的基础距离略错开，Z 斜向给更多空间。
    axis_extra = {"X": 0.000, "Y": 0.012, "Z": 0.032}.get(axis, 0.0)
    chain_offset = min(img_w, img_h) * (0.058 + 0.020 * band_index + axis_extra)

    font_px = max(16, int(getattr(font, "size", 20)))
    label_lane_gap = max(34, int(font_px * 1.75))
    label_clearance = max(30, int(font_px * 1.45))
    boundary_tick = max(7, int(font_px * 0.38))
    arrow_size = max(7, line_w * 3)

    # 模型边界点和公共尺寸链上的点。
    base_points = []
    chain_points = []
    for value in boundaries:
        p3 = _edge_point_for_axis(pA3, pB3, axis, value)
        p = project(*p3)
        base_points.append(p)
        chain_points.append((p[0] + nx * chain_offset, p[1] + ny * chain_offset))

    # ------------------------------------------------------------
    # 1) 公共尺寸链：只有界线、刻线和各段线段，不放任何数字。
    # ------------------------------------------------------------
    for p, q in zip(base_points, chain_points):
        q_ext = (q[0] + nx * 4, q[1] + ny * 4)
        draw.line([p, q_ext], fill=guide, width=max(1, line_w - 1))
        # 边界短刻线，让连续分段关系更明确。
        t0 = (q[0] - nx * boundary_tick * 0.45, q[1] - ny * boundary_tick * 0.45)
        t1 = (q[0] + nx * boundary_tick * 0.45, q[1] + ny * boundary_tick * 0.45)
        draw.line([t0, t1], fill=col, width=max(1, line_w - 1))

    for i in range(len(chain_points) - 1):
        draw.line([chain_points[i], chain_points[i + 1]], fill=col, width=max(1, line_w - 1))

    # ------------------------------------------------------------
    # 2) 为每段建立标签请求。目标点始终是“尺寸链对应段的中点”。
    # ------------------------------------------------------------
    segs = []
    for i in range(len(boundaries) - 1):
        a, b = chain_points[i], chain_points[i + 1]
        target = (0.5 * (a[0] + b[0]), 0.5 * (a[1] + b[1]))
        dim = abs(boundaries[i + 1] - boundaries[i])
        label = f"{dim:.2f}"
        tw, th = text_size(draw, label, font)
        s_target = target[0] * txv + target[1] * tyv
        # 文本是水平绘制的，估算其在尺寸链切向上的投影宽度。
        half_extent_t = 0.5 * (abs(txv) * tw + abs(tyv) * th) + max(8, font_px * 0.30)
        segs.append({
            "i": i,
            "target": target,
            "label": label,
            "tw": tw,
            "th": th,
            "s_target": s_target,
            "half_t": half_extent_t,
        })

    # 按尺寸链顺序做一维“有序打包”：标签顺序永远与各段顺序一致，避免引导线交叉。
    segs.sort(key=lambda s: s["s_target"])
    min_gap = max(12, font_px * 0.55)
    prev_s = None
    prev_half = 0.0
    for seg in segs:
        s = seg["s_target"]
        if prev_s is not None:
            s = max(s, prev_s + prev_half + seg["half_t"] + min_gap)
        seg["s_label"] = s
        prev_s, prev_half = s, seg["half_t"]

    # 让整组标签不要单向漂移太远：把“打包后中心”拉回“目标中心”。
    if segs:
        desired_center = 0.5 * (segs[0]["s_target"] + segs[-1]["s_target"])
        packed_center = 0.5 * (segs[0]["s_label"] + segs[-1]["s_label"])
        group_shift = desired_center - packed_center
        for seg in segs:
            seg["s_label"] += group_shift

    used = used_label_rects if used_label_rects is not None else []
    reserved = reserved_rects or []

    # ------------------------------------------------------------
    # 3) 外置标签：只在尺寸链外侧形成 1~N 条规则标签轨道。
    #    每个标签都用引导线 + 箭头指向对应分段中点。
    # ------------------------------------------------------------
    for order_idx, seg in enumerate(segs):
        target = seg["target"]
        delta_s = seg["s_label"] - seg["s_target"]

        chosen = None
        # 第一标签轨道在尺寸链外侧。若碰到图例/其他标签，优先：
        # 1) 沿尺寸链切向小幅平移；2) 再向外增加一条标签轨道。
        # 这样可避免极端情况下标签被迫落入左上/右上保留区。
        shift_step = max(26, int(font_px * 1.25))
        tangent_shifts = [0]
        for kk in range(1, 9):
            tangent_shifts.extend([kk * shift_step, -kk * shift_step])

        fallback_candidates = []
        for lane in range(0, 8):
            outward = label_clearance + lane * label_lane_gap
            for extra_shift in tangent_shifts:
                center = (
                    target[0] + txv * (delta_s + extra_shift) + nx * outward,
                    target[1] + tyv * (delta_s + extra_shift) + ny * outward,
                )
                lx = center[0] - seg["tw"] / 2
                ly = center[1] - seg["th"] / 2
                lx, ly = _clamp_label_origin(lx, ly, seg["tw"], seg["th"], img_w, img_h)
                rect = _label_rect(lx, ly, seg["tw"], seg["th"])

                hit_reserved = sum(1 for rr in reserved if _rects_overlap(rect, rr, pad=8))
                hit_used = sum(1 for rr in used if _rects_overlap(rect, rr, pad=6))
                if hit_reserved == 0 and hit_used == 0:
                    chosen = (lx, ly, rect, outward)
                    break

                # 保存一个“最不坏”的候选，作为真正无解时的兜底。
                # 保留区碰撞的代价远高于普通标签碰撞。
                cost = hit_reserved * 1000 + hit_used * 50 + lane * 2 + abs(extra_shift) / max(shift_step, 1)
                fallback_candidates.append((cost, lx, ly, rect, outward))
            if chosen is not None:
                break

        if chosen is None:
            fallback_candidates.sort(key=lambda it: it[0])
            _, lx, ly, rect, outward = fallback_candidates[0]
        else:
            lx, ly, rect, outward = chosen

        # 引导线采用“标签 -> 折点 -> 分段中点”的二段式结构。
        # 折点与 target 具有相同切向坐标，因此箭头最后一段基本沿法向落到尺寸链，
        # 多个标签的引导线更规整，也不容易互相交叉。
        rect_center = ((rect[0] + rect[2]) * 0.5, (rect[1] + rect[3]) * 0.5)
        actual_out = ((rect_center[0] - target[0]) * nx + (rect_center[1] - target[1]) * ny)
        bend = (
            target[0] + nx * max(label_clearance * 0.52, actual_out * 0.55),
            target[1] + ny * max(label_clearance * 0.52, actual_out * 0.55),
        )
        _draw_leader_to_target(
            draw, rect, target, col, line_w,
            arrow_size=arrow_size,
            bend=bend,
        )

        # 白底最后覆盖引导线，保证数字绝不被线穿过。
        draw.rectangle([lx - 5, ly - 3, lx + seg["tw"] + 5, ly + seg["th"] + 3],
                       fill=(255, 255, 255))
        draw.text((lx, ly), seg["label"], fill=col, font=font)
        used.append(rect)


def _draw_axis_real_face_dimensions(draw, project, screen_center, overall_box_mm, axis, pairs,
                                    font, line_w, img_w, img_h, band_index=0,
                                    reserved_rects=None, used_label_rects=None):
    """V7.6：按真实 Planar Face 配对画尺寸；线段位置可借用粗筛轴投影，数值为真实局部法向距离。"""
    if not pairs:
        return
    edge = get_best_edge_for_axis(project, overall_box_mm, axis, screen_center)
    if not edge:
        return
    pA3, pB3 = edge
    pA2, pB2 = project(*pA3), project(*pB3)
    dx, dy = pB2[0]-pA2[0], pB2[1]-pA2[1]
    L = math.hypot(dx, dy)
    if L < 1e-6:
        return
    txv, tyv = dx/L, dy/L
    nx, ny = -tyv, txv
    mx, my = 0.5*(pA2[0]+pB2[0]), 0.5*(pA2[1]+pB2[1])
    vx, vy = mx-screen_center[0], my-screen_center[1]
    if nx*vx + ny*vy < 0:
        nx, ny = -nx, -ny

    colors = {"X": (215,55,55), "Y": (45,155,65), "Z": (50,95,215)}
    col = colors[axis]
    guide = (176,184,194)
    font_px = max(16, int(getattr(font, "size", 20)))
    base_offset = min(img_w, img_h) * (0.060 + 0.020*band_index + (0.020 if axis == "Z" else 0.0))
    lane_gap = max(26, int(font_px*1.35))
    label_gap = max(30, int(font_px*1.50))
    tick = max(7, int(font_px*0.36))
    used = used_label_rects if used_label_rects is not None else []
    reserved = reserved_rects or []

    ordered = sorted(pairs, key=lambda p: (p.get("start", 0.0), p.get("end", 0.0)))
    for idx, pair in enumerate(ordered):
        a_val, b_val = float(pair["start"]), float(pair["end"])
        p0 = project(*_edge_point_for_axis(pA3, pB3, axis, a_val))
        p1 = project(*_edge_point_for_axis(pA3, pB3, axis, b_val))
        off = base_offset + idx*lane_gap
        q0 = (p0[0]+nx*off, p0[1]+ny*off)
        q1 = (p1[0]+nx*off, p1[1]+ny*off)

        draw.line([p0, q0], fill=guide, width=max(1, line_w-1))
        draw.line([p1, q1], fill=guide, width=max(1, line_w-1))
        draw.line([q0, q1], fill=col, width=max(1, line_w-1))
        for q in (q0, q1):
            draw.line([(q[0]-nx*tick*0.45, q[1]-ny*tick*0.45),
                       (q[0]+nx*tick*0.45, q[1]+ny*tick*0.45)],
                      fill=col, width=max(1, line_w-1))

        target = (0.5*(q0[0]+q1[0]), 0.5*(q0[1]+q1[1]))
        label = f"{float(pair['distance_mm']):.2f}"
        tw, th = text_size(draw, label, font)

        chosen = None
        candidates = []
        for lane in range(0, 7):
            outward = label_gap + lane*max(30, int(font_px*1.55))
            # 标签沿切向轻微错开，避免多对真实面尺寸仍然堆在一点。
            for shift in [0, 1, -1, 2, -2, 3, -3]:
                tang = shift * max(24, int(font_px*1.20))
                center = (target[0] + nx*outward + txv*tang,
                          target[1] + ny*outward + tyv*tang)
                lx = center[0]-tw/2
                ly = center[1]-th/2
                lx, ly = _clamp_label_origin(lx, ly, tw, th, img_w, img_h)
                rect = _label_rect(lx, ly, tw, th)
                hr = sum(1 for rr in reserved if _rects_overlap(rect, rr, pad=8))
                hu = sum(1 for rr in used if _rects_overlap(rect, rr, pad=6))
                cost = hr*1000 + hu*80 + lane*3 + abs(shift)
                candidates.append((cost, lx, ly, rect))
                if hr == 0 and hu == 0:
                    chosen = (lx, ly, rect)
                    break
            if chosen:
                break
        if chosen is None:
            candidates.sort(key=lambda x: x[0])
            _, lx, ly, rect = candidates[0]
        else:
            lx, ly, rect = chosen

        rect_center = ((rect[0]+rect[2])*0.5, (rect[1]+rect[3])*0.5)
        bend = (target[0] + nx*max(label_gap*0.55, 18), target[1] + ny*max(label_gap*0.55, 18))
        _draw_leader_to_target(draw, rect, target, col, line_w,
                               arrow_size=max(7, line_w*3), bend=bend)
        draw.rectangle([lx-5, ly-3, lx+tw+5, ly+th+3], fill=(255,255,255))
        draw.text((lx, ly), label, fill=col, font=font)
        used.append(rect)


def draw_feature_envelope_schematic(overall_box_mm, feature_data, output_path, img_w, img_h, view_matrix=None):
    base_img = Image.new("RGB", (img_w, img_h), (255, 255, 255))
    draw = ImageDraw.Draw(base_img)
    overlay_img = Image.new("RGBA", (img_w, img_h), (0, 0, 0, 0))
    overlay = ImageDraw.Draw(overlay_img)

    line_w = max(2, int(img_h * 0.0030))
    font_size = max(22, int(img_h * 0.030))
    small_size = max(18, int(img_h * 0.024))
    font_small = load_font(small_size)
    font_title = load_font(max(24, int(img_h * 0.034)), bold=True)

    analysis = feature_data.get("axis_analysis", {})
    colors = {"X": (220,45,45), "Y": (45,165,65), "Z": (45,95,220)}

    # ---------------- 左上标题框：先计算占位，再让中心图避开 ----------------
    title1 = "Core-Axis Feature Envelope"
    title2 = "核心包络 + 特征轴归属"
    x0, y0 = int(img_w * 0.030), int(img_h * 0.030)
    tw1, th1 = text_size(draw, title1, font_title)
    tw2, th2 = text_size(draw, title2, font_small)
    pad = 12
    box_w = max(tw1, tw2) + pad * 2
    box_h = th1 + th2 + pad * 2 + 4
    title_rect = (x0, y0, min(img_w - 15, x0 + box_w), y0 + box_h)

    # ---------------- 右上分析框：按最终文案提前计算占位 ----------------
    entity_count = feature_data.get("entity_count", 0)
    logical_count = feature_data.get("logical_entity_count", entity_count)
    contributor_count = feature_data.get("contributor_entity_count", 0)
    core_dbg = feature_data.get("core_debug", {})
    core_axis = core_dbg.get("axis")
    core_members = core_dbg.get("member_entity_indices", [])
    legend_lines = [
        ("核心特征轴分析", (45,45,45)),
        (f"可见 Body: {entity_count}", (70,80,95)),
        (f"Logical Entity: {logical_count}", (70,80,95)),
        (f"Core: {core_axis or '-'} / {len(core_members)} 实体", (80,90,110)),
        (f"外轮廓贡献实体: {contributor_count}", (70,80,95)),
    ]
    for axis in AXES:
        d = analysis.get(axis, {})
        legend_lines.append((
            f"{axis}: {len(d.get('steps', []))} 台阶 / 特征 {len(d.get('attributed_feature_entity_indices', []))} / 抑制 {d.get('suppressed_seam_count', 0)}",
            colors[axis]
        ))
    legend_lines.append((f"主显示轴: {feature_data.get('primary_display_axis', '')}", (35,85,145)))

    lh = max(22, int(small_size * 1.25))
    maxw = max(text_size(draw, t, font_small)[0] for t, _ in legend_lines)
    legend_w = maxw + 28
    legend_h = lh * len(legend_lines) + 20
    legend_x = max(int(img_w * 0.70), img_w - legend_w - int(img_w * 0.025))
    legend_y = int(img_h * 0.030)
    legend_rect = (legend_x, legend_y, min(img_w - 15, legend_x + legend_w), min(img_h - 15, legend_y + legend_h))

    # 中央几何安全区：上方给两个图例留空间；右下给“本图仅供参考”留空间。
    top_safe = max(title_rect[3], legend_rect[3]) + int(img_h * 0.035)
    safe_rect = (
        int(img_w * 0.10),
        min(int(img_h * 0.34), top_safe),
        int(img_w * 0.90),
        int(img_h * 0.83),
    )
    if safe_rect[1] >= safe_rect[3] - img_h * 0.25:
        safe_rect = (int(img_w * 0.10), int(img_h * 0.24), int(img_w * 0.90), int(img_h * 0.82))

    project, depth_func, view_depth, screen_center, scale = make_projector(
        overall_box_mm, img_w, img_h, view_matrix, safe_rect=safe_rect
    )

    # 先画中心包络几何。
    cells = feature_data.get("grid_cells", [])
    _draw_v6_grid_envelope(draw, overlay, project, depth_func, cells, line_w)
    base_img = Image.alpha_composite(base_img.convert("RGBA"), overlay_img).convert("RGB")
    draw = ImageDraw.Draw(base_img)

    # 图例矩形作为文字避让区；同一个列表也记录已经放过的尺寸数字。
    reserved_rects = [title_rect, legend_rect]
    used_label_rects = []

    # 总尺寸。采用碰撞避让，必要时会把数字向外推一层。
    overall_offsets = {"X": 0.155, "Y": 0.185, "Z": 0.215}
    for axis_idx, axis in enumerate(AXES):
        edge = get_best_edge_for_axis(project, overall_box_mm, axis, screen_center)
        if edge:
            draw_dynamic_dimension(
                draw, project, screen_center,
                edge[0], edge[1],
                f"{axis}: {box_len(overall_box_mm, axis):.2f} mm",
                colors[axis], font_small, max(2, line_w),
                offset_px=min(img_w, img_h) * overall_offsets[axis],
                img_w=img_w, img_h=img_h,
                reserved_rects=reserved_rects,
                used_label_rects=used_label_rects,
                first_lane=axis_idx,
            )

    # X/Y/Z 台阶尺寸：V7.6 优先使用任意方向真实 Planar Face 的局部法向配对；若读取不到真实平面，
    # 才回退到 V7.4 的 BBox/Logical Entity 尺寸链。
    for band_index, axis in enumerate(AXES):
        data = analysis.get(axis, {})
        real_pairs = data.get("real_face_dimensions", [])
        if real_pairs:
            _draw_axis_real_face_dimensions(
                draw, project, screen_center, overall_box_mm, axis, real_pairs,
                font_small, line_w, img_w, img_h, band_index=band_index,
                reserved_rects=reserved_rects,
                used_label_rects=used_label_rects,
            )
            continue

        segments = data.get("segments", [])
        if len(segments) <= 1:
            continue
        boundaries = []
        for seg in segments:
            boundaries.extend([seg["start"], seg["end"]])
        boundaries = _cluster_positions(boundaries, max(box_len(overall_box_mm, axis), 1e-9))
        _draw_axis_chain_dimensions(
            draw, project, screen_center, overall_box_mm, axis, boundaries,
            font_small, line_w, img_w, img_h, band_index=band_index,
            reserved_rects=reserved_rects,
            used_label_rects=used_label_rects,
        )

    # 左上标题框最后覆盖，确保没有几何线穿过文字。
    draw.rounded_rectangle(title_rect, radius=8,
                           fill=(250,252,255), outline=(195,210,230), width=2)
    draw.text((x0 + pad, y0 + 7), title1, fill=(35,85,145), font=font_title)
    draw.text((x0 + pad, y0 + 10 + th1), title2, fill=(80,105,135), font=font_small)

    # 右上角分析框。
    draw.rounded_rectangle(
        legend_rect, radius=8, fill=(253,253,253), outline=(205,210,218), width=2
    )
    yy = legend_y + 10
    for i, (t, col) in enumerate(legend_lines):
        f = load_font(small_size, bold=True) if i == 0 else font_small
        draw.text((legend_x + 14, yy), t, fill=col, font=f)
        yy += lh

    draw_axis_triad(draw, project, overall_box_mm, img_w, img_h, font_small, line_w)

    # 右下角只保留简短免责声明，不再显示版本号和算法说明。
    note = "本图仅供参考"
    nw, nh = text_size(draw, note, font_small)
    note_x = img_w - nw - max(18, int(img_w * 0.025))
    note_y = img_h - nh - max(18, int(img_h * 0.030))
    draw.text((note_x, note_y), note, fill=(115,120,128), font=font_small)

    base_img.save(output_path)
    return output_path




def draw_feature_envelope_inset_image(overall_box_mm, feature_data, img_w, img_h, view_matrix=None):
    """生成与当前视角一致的简化包络小窗：仅保留蓝色包络，不显示尺寸、图例与标题。"""
    base_img = Image.new("RGB", (img_w, img_h), (255, 255, 255))
    draw = ImageDraw.Draw(base_img)
    overlay_img = Image.new("RGBA", (img_w, img_h), (0, 0, 0, 0))
    overlay = ImageDraw.Draw(overlay_img)

    line_w = max(1, int(img_h * 0.020))
    safe_rect = (int(img_w * 0.14), int(img_h * 0.14), int(img_w * 0.86), int(img_h * 0.86))
    project, depth_func, view_depth, screen_center, scale = make_projector(
        overall_box_mm, img_w, img_h, view_matrix, safe_rect=safe_rect
    )
    cells = feature_data.get("grid_cells", [])
    _draw_v6_grid_envelope(draw, overlay, project, depth_func, cells, line_w)
    base_img = Image.alpha_composite(base_img.convert("RGBA"), overlay_img).convert("RGB")

    # 白底蓝框小窗，更容易与主模型图区区分。
    framed = Image.new("RGB", (img_w, img_h), (255, 255, 255))
    framed.paste(base_img, (0, 0))
    d = ImageDraw.Draw(framed)
    margin = max(2, int(min(img_w, img_h) * 0.02))
    d.rounded_rectangle([margin, margin, img_w - margin - 1, img_h - margin - 1],
                        radius=max(6, int(min(img_w, img_h) * 0.05)),
                        outline=(76, 120, 220), width=max(2, int(min(img_w, img_h) * 0.025)),
                        fill=None)
    return framed


def add_inset_to_panel(img, inset_img, rel_w=0.26, margin_ratio=0.02):
    """在面板右下角叠加一个包络小窗。"""
    img = img.copy().convert("RGB")
    if inset_img is None:
        return img
    panel_w, panel_h = img.size
    inset_w = max(120, int(panel_w * rel_w))
    inset_h = int(inset_w * inset_img.size[1] / max(1, inset_img.size[0]))
    inset_h = min(inset_h, int(panel_h * 0.28))
    inset_w = int(inset_h * inset_img.size[0] / max(1, inset_img.size[1]))
    inset_resized = inset_img.resize((inset_w, inset_h), Image.Resampling.LANCZOS)

    margin = max(12, int(min(panel_w, panel_h) * margin_ratio))
    x = panel_w - inset_w - margin
    y = panel_h - inset_h - margin - int(panel_h * 0.10)  # 避开底部标签

    # 白底卡片与轻微边框
    card = Image.new("RGB", (inset_w + 8, inset_h + 8), (255, 255, 255))
    dc = ImageDraw.Draw(card)
    dc.rounded_rectangle([0, 0, inset_w + 7, inset_h + 7], radius=10,
                         fill=(255, 255, 255), outline=(205, 210, 220), width=2)
    card.paste(inset_resized, (4, 4))
    img.paste(card, (x - 4, y - 4))
    return img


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
    def clean(v):
        if isinstance(v, float):
            return round(v, 5)
        if isinstance(v, dict):
            return {str(k): clean(x) for k, x in v.items()}
        if isinstance(v, (list, tuple, set)):
            return [clean(x) for x in v]
        return v

    entities = []
    for r in feature_data.get("entity_records", []):
        entities.append({
            "entity_index": r.get("entity_index"),
            "name": r.get("name", ""),
            "visible": True,
            "box_mm": clean(r.get("box")),
            "lengths_mm": clean(r.get("lengths")),
            "cross_area_mm2": clean(r.get("cross_area")),
            "span_ratio": clean(r.get("span_ratio")),
        })

    logical_entities = []
    for r in feature_data.get("logical_entity_records", []):
        logical_entities.append({
            "logical_entity_index": r.get("entity_index"),
            "source_body_count": r.get("source_body_count", len(r.get("member_entity_indices", []))),
            "member_body_indices": r.get("member_entity_indices", []),
            "box_mm": clean(r.get("box")),
            "lengths_mm": clean(r.get("lengths")),
            "merge_history": clean(r.get("merge_history", [])),
        })

    axis_data = {}
    for axis, d in feature_data.get("axis_analysis", {}).items():
        axis_data[axis] = {
            "score": clean(d.get("score", 0.0)),
            "candidate_events_mm": clean(d.get("candidate_events", [])),
            "validated_events_mm": clean(d.get("events", [])),
            "suppressed_seam_count": d.get("suppressed_seam_count", 0),
            "event_validation": clean(d.get("event_validation", [])),
            "segments": clean(d.get("segments", [])),
            "significant_steps": clean(d.get("steps", [])),
            "dimension_boundaries_mm": clean(d.get("boundaries", [])),
            "bbox_dimension_boundaries_mm": clean(d.get("bbox_dimension_boundaries", d.get("boundaries", []))),
            "dimension_source": d.get("dimension_source", "bbox_fallback"),
            "real_plane_groups": clean(d.get("real_plane_groups", [])),
            "real_face_dimensions": clean(d.get("real_face_dimensions", [])),
            "real_face_diagnostics": clean(d.get("real_face_diagnostics", {})),
            "analysis_entity_indices": clean(d.get("analysis_entity_indices", [])),
            "attributed_feature_entity_indices": clean(d.get("attributed_feature_entity_indices", [])),
        }

    obj = {
        "title": title,
        "algorithm": "CORE_AXIS_ATTRIBUTION_LOCAL_NORMAL_REAL_FACE_V7_6",
        "principle": "Visible Body -> Logical Entity/Core-axis coarse screening -> targeted Planar Face extraction -> arbitrary normal families -> local-normal parallel-plane distance; BBox is only projection hint/fallback",
        "overall_box_mm": clean(overall_box_mm),
        "overall_dimensions_mm": {a: round(box_len(overall_box_mm, a), 5) for a in AXES},
        "visible_entity_count": feature_data.get("entity_count", 0),
        "logical_entity_count": feature_data.get("logical_entity_count", 0),
        "logical_entities": logical_entities,
        "contributor_entity_count": feature_data.get("contributor_entity_count", 0),
        "contributor_entity_indices": feature_data.get("contributor_entity_indices", []),
        "core_envelope": clean(feature_data.get("core_debug", {})),
        "feature_axis_attribution": clean(feature_data.get("feature_axis_attribution", {})),
        "feature_entities_by_axis": clean(feature_data.get("feature_entities_by_axis", {})),
        "primary_display_axis": feature_data.get("primary_display_axis"),
        "axis_analysis": axis_data,
        "visible_entities": entities,
        "grid_bounds_mm": clean(feature_data.get("grid_bounds", {})),
        "grid_cell_count": len(feature_data.get("grid_cells", [])),
        "config": clean(CONFIG),
    }
    with open(path, "w", encoding="utf-8") as f:
        json.dump(obj, f, ensure_ascii=False, indent=2)
    return path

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
        debug_dir = os.path.join(script_dir, "output_debug")
        os.makedirs(output_dir, exist_ok=True)
        os.makedirs(debug_dir, exist_ok=True)

        # --------------------------------------------------------
        # 1) 特征包络提取
        # --------------------------------------------------------
        feature_data = extract_feature_envelope(swModel, overall_box_mm)
        log_progress(f"V7 包络分析完成，主显示轴：{feature_data.get('primary_display_axis')}，可见 Body：{feature_data.get('entity_count', 0)}，Logical Entity：{feature_data.get('logical_entity_count', 0)}。")

        debug_json_path = os.path.join(debug_dir, f"{clean_title}_feature_debug.json")
        if CONFIG["SAVE_DEBUG_JSON"]:
            try:
                create_debug_json(debug_json_path, title, overall_box_mm, feature_data)
            except Exception:
                debug_json_path = ""
        else:
            debug_json_path = ""

        # --------------------------------------------------------
        # 2) SolidWorks 多视角截图（9宫格：增加左/右/后视图）
        # --------------------------------------------------------
        views = [
            {"id": 1, "name": "Front", "label": "前视图"},
            {"id": 5, "name": "Top", "label": "上视图"},
            {"id": 2, "name": "Back", "label": "后视图"},
            {"id": 3, "name": "Left", "label": "左视图"},
            {"id": 4, "name": "Right", "label": "右视图"},
            {"id": 6, "name": "Bottom", "label": "底视图"},
            {"id": 7, "name": "ISO", "label": "前等轴测图"},
        ]

        saved = {}
        view_matrices = {}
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

                try:
                    transform = swModel.ActiveView.Orientation3
                    if transform:
                        arr = list(transform.ArrayData)
                        view_matrices[view["name"]] = arr
                        if view["id"] == 7:
                            view_matrix = arr
                    elif view["id"] == 7:
                        view_matrix = None
                except Exception:
                    if view["id"] == 7:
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
            try:
                transform = swModel.ActiveView.Orientation3
                if transform:
                    view_matrices["BackISO"] = list(transform.ArrayData)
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
        # 4) 3 x 3 工程展板（帮助理解 SW 全局 XYZ 下的模型摆放）
        # --------------------------------------------------------
        panel_specs = [
            (saved.get("Front", ""), "前视图", "Front"),
            (saved.get("Top", ""), "上视图", "Top"),
            (saved.get("Back", ""), "后视图", "Back"),
            (saved.get("Left", ""), "左视图", "Left"),
            (schematic_path, "简化特征包络与尺寸", None),
            (saved.get("Right", ""), "右视图", "Right"),
            (saved.get("ISO", ""), "前等轴测图", "ISO"),
            (saved.get("Bottom", ""), "底视图", "Bottom"),
            (saved.get("BackISO", ""), "后等轴测图", "BackISO"),
        ]

        panels = []
        for p, label, inset_view_name in panel_specs:
            if p and os.path.exists(p) and os.path.getsize(p) > 0:
                try:
                    with Image.open(p) as im:
                        im.load()
                        panel = im.convert("RGB")
                        if panel.size != (base_w, base_h):
                            panel = panel.resize((base_w, base_h), Image.Resampling.LANCZOS)
                        if inset_view_name:
                            vm = view_matrices.get(inset_view_name)
                            if vm:
                                inset_img = draw_feature_envelope_inset_image(overall_box_mm, feature_data,
                                                                             max(220, int(base_w * 0.26)),
                                                                             max(150, int(base_h * 0.18)),
                                                                             vm)
                                panel = add_inset_to_panel(panel, inset_img)
                        # 中央 schematic 自带说明，仍加统一底部标签以保持版式一致
                        panel = add_panel_label(panel, label)
                        panels.append(panel)
                except Exception:
                    panels.append(add_panel_label(Image.new("RGB", (base_w, base_h), "white"), label))
            else:
                panels.append(add_panel_label(Image.new("RGB", (base_w, base_h), "white"), label))

        banner_h = int(base_h * 0.12)
        cols, rows = 3, 3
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
        # 5) 清理 temp 图片（最终图保留在 output_images，debug JSON 保留在 output_debug）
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
            "contributor_entity_count": feature_data.get("contributor_entity_count", 0),
            "axis_analysis": {
                axis: {
                    "segment_count": len(feature_data.get("axis_analysis", {}).get(axis, {}).get("segments", [])),
                    "step_count": len(feature_data.get("axis_analysis", {}).get(axis, {}).get("steps", [])),
                    "segment_lengths_mm": [
                        round(s.get("length", 0.0), 3)
                        for s in feature_data.get("axis_analysis", {}).get(axis, {}).get("segments", [])
                    ],
                    "step_positions_mm": [
                        round(s.get("position", 0.0), 3)
                        for s in feature_data.get("axis_analysis", {}).get(axis, {}).get("steps", [])
                    ],
                }
                for axis in AXES
            },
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
