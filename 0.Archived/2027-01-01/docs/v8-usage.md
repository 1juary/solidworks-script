# V8 包络试验版（已结束调试）

V8 已验证修复已合入正式入口 `sw_extract_info.py`，后续正常使用请运行正式入口；其输出保持 `output_images`、`output_debug`。V8 文件及其独立输出目录作为历史快照保留。下文记录 V8 调试版的行为。

## 使用

在 SolidWorks 中打开待分析模型，再用当前项目 Python 环境运行：

```powershell
.\.venv\Scripts\python.exe .\sw_extract_info_feature_envelope_v8.py
```

V8 图片写入 `output_images_v8`，调试记录写入 `output_debug_v8`，不会覆盖旧版的两个输出目录。它沿用原脚本的截图流程，会调整当前视角与背景；已经在用户打开的相机模型上完成实测。

## 改动

- 分别读取可见实体体和曲面体；记录查询错误、无效包围盒、类型和数量。
- 优先通过 `GetExtremePoint` 读取每个体的六方向极值。全部可见体成功时，由同一批几何的极值计算整体尺寸，避免裁剪曲面的近似盒大幅偏大；否则保留近似盒并在 debug 中标明来源。
- 检查输入及简化结果的六个极值边界。明显缺失、越界、读取不完整或网格为空时，显示整体盒并标记回退。
- 截图叠图用全部可见体在当前视角的四方向极值作为配准基准，横纵统一比例；接口失败时回退整体盒投影。支持绿色 PCB 等彩色几何，保留小型离散元件，过滤图内与边角的蓝色坐标细线。
- 修正总尺寸文字的顶部定位，避免字体偏移导致底部文字截断。

`envelope_mode` 为 `feature` 或 `overall_fallback`。后者的原因在 `geometry_diagnostics.fallback_reason`：

| 原因 | 含义 |
| --- | --- |
| `no_supported_visible_bodies` | 未取得支持的可见体，装配体当前也使用此回退 |
| `body_read_incomplete` | 某种体查询失败或包围盒无效 |
| `input_extent_mismatch` | 输入几何范围与整体盒存在明显差异 |
| `simplified_extent_mismatch` | 简化过程丢失明显范围 |
| `grid_no_occupied_cells` | 曲面等几何未形成可用占用网格 |

范围比较允许每轴 0.6 mm 或轴长 3%（取较大值）的误差；这只是发现明显异常的检查，不是几何完整性证明。`geometry_diagnostics.body_read.overall_box_source` 说明整体盒来源，`exact_box_count` 记录极值读取成功数量；每个体保留 `box_source` 和原近似盒 `approximate_box_mm`。仅有部分几何时，整体盒回退提供外框，不恢复真实镜头台阶。曲面体按包围盒参与概略分析，不会被自动缝合成实体。

截图配准仍需要检测截图中的模型像素区域；极小、孤立、蓝色细线形状的真实几何可能与坐标轴混淆。本版未实现原生相机/视口像素标定，也未新增装配体组件遍历。`view_projection_bounds_mm` 和 `overlay_diagnostics` 记录逐视角配准基准。

## 已验证与待验证

24 项离线测试通过；此前已重放 14 份历史 debug。`output_images_v8/offline_missing_lens_preview.png` 与 `output_debug_v8/offline_missing_lens_replay.json` 是初版用旧数据生成的离线回退示例。

用户相机模型原生验证：29 个实体体 + 2 个曲面体，31 个体均成功读取极值，整体尺寸约 23.00 × 21.00 × 18.01 mm；特征包络的六个边界与输入整体范围吻合，不再触发整体盒回退。初版 V8 的原生图和 debug 已备份到两个输出目录的 `before_precise_日期时间` 子目录。`native_probe` 是调查过程中导出的诊断数据。

其他模型如需排查，优先提供实际使用的 `.SLDPRT`，可一并提供原始 `.stp/.step`；仅有原始 STEP 也可以，但导入设置可能改变体类型。也可提供 V8 对应的新 debug JSON、九宫格 PNG 和终端错误信息。

测试默认检查合并后的正式入口：`.\.venv\Scripts\python.exe -B tests\test_v8_envelope.py`，当前共 27 项。要检查冻结 V8，可设置 `SW_EXTRACT_SOURCE=sw_extract_info_feature_envelope_v8.py`；正式版专属的 3 项集成与写入保护测试会跳过。
