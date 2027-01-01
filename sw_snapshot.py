"""Per-export provenance and isolated output directories. No SolidWorks writes."""
from collections import Counter
from datetime import datetime
import hashlib
import json
import os
from pathlib import Path
import re
import tempfile
import uuid


def read(obj, key, *args):
    try:
        value = getattr(obj, key)
        # pywin32 dispatch properties are callable too. Calling them invokes
        # the default COM member and loses ConfigurationManager/ActiveConfiguration.
        if not args and hasattr(value, "_oleobj_"):
            return value
        return value(*args) if callable(value) else value
    except Exception:
        return None


def model_name(title):
    name = re.sub(r"(?i)(?:\.(?:sldprt|sldasm|stp|step))+$", "", title.strip())
    name = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", name).strip(" .") or "Untitled"
    if re.fullmatch(r"(?i)CON|PRN|AUX|NUL|(?:LPT|COM)[0-9¹²³]", name.split(".")[0].rstrip()):
        name = "_" + name
    if len(name) > 48:
        name = name[:38] + "_" + hashlib.sha256(title.encode()).hexdigest()[:8]
    return name


def objects(value):
    if value is None:
        return []
    return list(value) if isinstance(value, (list, tuple)) else [value]


def visibility(model, kind, groups=None):
    state = dict(unit="body" if kind == 1 else "component", total=None,
                 visible=None, hidden=None, hidden_names=[], suppressed_names=[],
                 visibility_status="unknown", read_errors=[])
    try:
        if kind == 1:
            shown_groups = []
            total = visible = 0
            for body_type in (0, 1):
                # Match within each type. Body order may differ between calls.
                bodies = objects(model.GetBodies2(body_type, False))
                shown = objects(model.GetBodies2(body_type, True))
                if any(b is None for b in bodies + shown):
                    raise ValueError("存在无法读取的体")
                if len(shown) > len(bodies):
                    raise ValueError("可见数量超过总数")
                total += len(bodies)
                visible += len(shown)
                shown_groups.append(shown)
                if len(bodies) != len(shown):
                    names = Counter(read(b, "Name") for b in bodies)
                    active = Counter(read(b, "Name") for b in shown)
                    if active - names:
                        raise ValueError("两次读取的对象不一致")
                    for name, count in (names - active).items():
                        if not name or active[name]:
                            state["read_errors"].append("隐藏体名称缺失或重名")
                        else:
                            state["hidden_names"].extend([name] * count)
        elif kind == 2:
            components = objects(model.GetComponents(False))
            total, visible = len(components), 0
            for index, component in enumerate(components):
                name = read(component, "Name2") or f"#{index+1}"
                node = component
                hidden = False
                while node is not None:
                    suppressed = node.IsSuppressed()
                    if suppressed is None:
                        raise ValueError("无法判断组件压缩状态")
                    if suppressed:
                        state["suppressed_names"].append(name)
                        break
                    node_hidden = node.IsHidden(False)
                    if node_hidden is None:
                        raise ValueError("无法判断组件可见性")
                    hidden = hidden or bool(node_hidden)
                    node = node.GetParent()
                else:
                    if hidden:
                        state["hidden_names"].append(name)
                    else:
                        visible += 1
        else:
            raise ValueError("不支持的文档类型")
        if not total:
            raise ValueError("未取得对象清单")
        if kind == 1 and groups is not None:
            groups.extend(shown_groups)
        suppressed = len(state["suppressed_names"])
        state.update(total=total, visible=visible, hidden=total-visible-suppressed,
                     visibility_status="all" if total == visible else "partial")
    except Exception as exc:
        state["read_errors"].append(str(exc))
    return state


def explosion(model):
    extension = read(model, "Extension")
    result = read(extension, "IsExploded")
    if isinstance(result, tuple):
        return next((v for v in result if isinstance(v, bool)), None)
    if isinstance(result, bool):
        return result
    try:
        import pythoncom
        from win32com.client import VARIANT
        name = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_BSTR, "")
        return read(extension, "IsExploded", name)
    except Exception:
        return None


def resolve_imported_step(document_path, title, working_directory=None):
    """Find the STEP named by SolidWorks' synthetic ``*.step.SLDPRT`` path."""
    step_name = None
    for value in (document_path, title):
        if not value:
            continue
        name = Path(str(value)).name
        match = re.fullmatch(r"(.+\.(?:stp|step))\.sldprt", name, re.IGNORECASE)
        if match:
            step_name = match.group(1)
            break
    if not step_name:
        return None

    candidates = []
    if working_directory:
        candidates.append(Path(working_directory))
    if document_path:
        candidates.append(Path(document_path).parent)
    for directory in dict.fromkeys(candidates):
        try:
            if not directory.is_absolute() or not directory.is_dir():
                continue
            candidate = directory / step_name
            if candidate.is_file() and candidate.suffix.lower() in (".stp", ".step"):
                return candidate.resolve()
        except (OSError, ValueError):
            continue
    return None


def capture(model, title, kind, source=None, note="", working_directory=None, groups=None, inventory=None):
    path = read(model, "GetPathName")
    document = Path(path) if path and Path(path).is_absolute() else None
    origin = None
    method = "unknown"
    if source:
        origin = Path(source).resolve()
        if origin.suffix.lower() not in (".stp", ".step") or not origin.is_file():
            raise ValueError("--source 必须指定已存在的 STP 或 STEP 文件")
        method = "user_step"
    elif document and document.is_file():
        origin = document
        method = "document"
    else:
        origin = resolve_imported_step(path, title, working_directory)
        if origin:
            method = "solidworks_working_directory"
    config = read(read(model, "ConfigurationManager"), "ActiveConfiguration")
    displays = objects(read(config, "GetDisplayStates"))
    modified = read(model, "GetSaveFlag")
    status = "unsaved" if path == "" else (
        "modified" if modified else "saved" if modified is not None and document else "unknown")
    exploded = explosion(model)
    return dict(title=title, document_path=path, source_file=str(origin) if origin else None,
                path_source=method, document_status=status, document_modified=modified,
                configuration=read(config, "Name"), display_state=displays[0] if displays else None,
                exploded=exploded, note=note, export_time=datetime.now().astimezone().isoformat(),
                **visibility(model if inventory is None else inventory, kind, groups))


def write_result(folder, data):
    temp = folder / "result.tmp"
    with temp.open("w", encoding="utf-8") as stream:
        json.dump(data, stream, ensure_ascii=False, indent=2)
    os.replace(temp, folder / "result.json")


PATH_UNIT_LIMIT = 245
AUXILIARY_NAME_UNITS = 54


def _utf16_units(value):
    return len(str(value).encode("utf-16-le")) // 2


def _layout_fits(folder, filename):
    return (_utf16_units(folder) + max(AUXILIARY_NAME_UNITS, _utf16_units(filename))
            <= PATH_UNIT_LIMIT)


def _short_name(name, limit):
    if len(name) <= limit:
        return name
    suffix = "_" + hashlib.sha256(name.encode("utf-8")).hexdigest()[:8]
    prefix = name[:max(0, limit - len(suffix))].rstrip(" ._")
    return prefix + suffix


def _layouts(name, label, stamp, token):
    """Readable names first; shorter variants keep deep source folders writable."""
    yield name, f"{stamp}_{label}_{token}", f"{name}_{label}_{token}.png"
    for limit in range(min(len(name) - 1, 47), 8, -1):
        alias = _short_name(name, limit)
        yield alias, f"{stamp}_{label}_{token}", f"{alias}_{label}_{token}.png"
    alias = _short_name(name, 9)
    yield alias, f"{stamp}_{token}", f"{alias}_{token}.png"
    yield alias, token, f"{token}.png"


def start(state, script_dir):
    source = state["source_file"]
    name = model_name(Path(source).name if source else state["title"])
    label = {"all":"全部可见", "partial":"部分可见", "unknown":"可见性未知"}[state["visibility_status"]]
    stamp = datetime.fromisoformat(state["export_time"]).strftime("%Y%m%d_%H%M%S")
    roots = [Path(source).parent] if source else []
    roots.extend([Path(script_dir), Path(tempfile.gettempdir())])
    reasons = [] if source else ["无法确认源文件路径"]
    for root in dict.fromkeys(roots):
        for _ in range(4):
            token = uuid.uuid4().hex[:10]
            layout = next(((alias, run, filename)
                           for alias, run, filename in _layouts(name, label, stamp, token)
                           if _layout_fits(root / "SW_Output" / alias / run, filename)), None)
            if layout is None:
                reasons.append(f"{root}: 输出路径过长")
                break
            alias, run, filename = layout
            folder = root / "SW_Output" / alias / run
            try:
                folder.mkdir(parents=True, exist_ok=False)
            except FileExistsError as exc:
                if folder.exists():
                    continue
                reasons.append(f"{root}: {exc}")
                break
            except OSError as exc:
                reasons.append(f"{root}: {exc}")
                break
            data = dict(snapshot=state, run_id=token, output_dir=str(folder),
                        result_json=str(folder / "result.json"), output_fallback=" | ".join(reasons) or None)
            try:
                (folder / "debug").mkdir()
                write_result(folder, dict(data, status="in_progress"))
            except OSError as exc:
                reasons.append(f"{folder}: {exc}")
                try:
                    write_result(folder, dict(data, status="error", msg=str(exc)))
                except OSError:
                    pass
                break
            return folder, filename, data
        else:
            reasons.append(f"{root}: 快照编号连续冲突")
    raise OSError("无法创建独立快照 " + " | ".join(reasons))


def caption_parts(state, token):
    label = {"all":"全部可见", "partial":"部分可见", "unknown":"可见性未知"}[state["visibility_status"]]
    unit = "体" if state["unit"] == "body" else "组件"
    if state["total"] is not None:
        label += f" {state['visible']}/{state['total']} {unit}  隐藏 {state['hidden']}"
        if state["suppressed_names"]:
            label += f"  压缩 {len(state['suppressed_names'])}"
    status = {"unsaved":"未保存文档", "modified":"有未保存修改", "saved":"已保存",
              "unknown":"保存状态未知"}[state["document_status"]]
    return label, status, state["export_time"][:19].replace("T", " "), token


def caption(state, token):
    return "  |  ".join(caption_parts(state, token))
