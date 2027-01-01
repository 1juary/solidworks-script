# SolidWorks 模型信息与包络提取

正式入口为 `sw_extract_info.py`。V8 调试已结束，验证过的修复已合入正式文件；`sw_extract_info_feature_envelope_v8.py` 保留为历史快照。

## 运行

在 SolidWorks 打开模型后，继续使用原来的命令：

```powershell
.\.venv\Scripts\python.exe .\sw_extract_info.py
```

- 图片：`output_images`
- 调试记录：`output_debug`
- 标准输出保持 JSON，保留原有字段，另提供 `envelope_mode`、`fallback_reason` 等诊断。
- 版本标记：`V8_MERGED_SAFE_ENVELOPE_9GRID`。

## 已合并修复

读取可见实体体及曲面体，优先使用几何极值计算尺寸；发现读取不完整或简化范围明显缺失时回退整体包络。截图按当前视角全部几何的投影极值统一比例配准，过滤蓝色坐标细线，保留实心彩色小零件。总尺寸文字定位已修正。

调试 JSON 先写临时文件再替换，写入失败时保留先前有效记录；图片生成后的诊断更新失败仅记录提示，不把整次图片导出报为失败。

装配体组件遍历与原生相机像素标定未在本次扩展；装配体可能使用整体包络回退，极小孤立蓝色细线仍可能与坐标轴混淆。其他细节见 `docs/v8-usage.md`。

## 验证与备份

```powershell
.\.venv\Scripts\python.exe -B tests\test_v8_envelope.py -q
```

测试默认针对正式入口；27 项测试包括历史漏镜头回归、曲面极值、旋转投影、彩色几何、输出路径及诊断写入失败保护。历史错误输入固定保存在 `tests/fixtures/camera_missing_lens.json`，不会随日常导出被覆盖。

相机模型已通过正式入口实测：29 个实体体和 2 个曲面体，31 个体极值读取成功，整体尺寸约 23.00 × 21.00 × 18.01 mm，八个视角均生成配准诊断。

合并前代码和该相机模型旧输出备份：`backups/before_v8_merge_20260928_143324`。
