# SolidWorks 模型信息与包络提取

## 自适应视图排版

默认（标准导出和快速预览）只输出三个整体尺寸与八个模型视角，不再生成或展示局部分区。脚本按各对正交视图的投影宽高选主视图，优先放大投影面积最大的一对，并根据长宽比选择并排或上下排列。快速模式画布宽 2048 px，标准导出按截图倍率放大，高度随布局调整。各视图等比缩放，视图之间不保证同比例，请以页首尺寸和 JSON 的 dimensions_mm 为准。

红 X、绿 Y、蓝 Z 箭头表示对应等轴测图的原生正轴方向。`dim_X/Y/Z` 是整体包络的两位小数显示值，`dimensions_mm.X/Y/Z` 是未经显示舍入的毫米值。标准导出在 debug 中保存原始视图与处理面板；默认不写特征分区调试 JSON。result.json 的 layout 记录成品尺寸和各区域像素坐标。布局实现位于 sw_board.py。uTools 无需换代码，已启动的连续进程需在退出后才会加载新版。

局部分区与简化特征包络已临时停用，左视图只显示视图名称，不再出现 `6.390 / 1.585 / 2.299` 等分段约值。实验代码保留，可用 `--with-partitions` 显式重新开启；启用后的主显示轴分段仍只是简化外形分区的约值，不是 SolidWorks 两平行面的实测距离。

最右面板始终是固定的“后等轴测图”，不沿用导出前用户旋转、缩放或平移后的视角：每轮都切到标准 ISO，再绕中心旋转半周、适配视口并截图。运行前视角只用于导出结束后恢复 SolidWorks，不会替换展板上的任何展示视图。`result.json.rear_view_source` 为兼容旧调用保留，固定为 `synthesized_back_iso`。

坐标轴以 SolidWorks 原生视口三角轴为唯一基准：对固定后等轴测截取当时的 `Orientation3`，直接取三行的屏幕投影并保留原始长度比例，不交换行列、不取反。前等轴测、后等轴测都按各自固定姿态的实测矩阵绘制。若倾斜使两个字母靠近，绘制器只沿各自的轴向外错开标签，箭头不动。每根正向箭头的背面另有同色浅虚线表示负方向：线更细、颜色更淡，长度沿用该轴的投影缩短比例，用来增强三轴的空间层次。

工件的八个模型截图保持 SolidWorks 原生姿态，不调用视图滚转去改变图片。坐标轴改用 `IModelView.Transform` 中模型到屏幕的真实投影：变换矩阵前三行的三列分别给出全局 X/Y/Z 在屏幕上的方向和投影长度，三角轴据此一起旋转、缩短；指向屏幕内的轴不再硬画成可见箭头。这样手动旋转模型和视图后，模型画面保持原样，坐标轴朝向跟随模型旋转。该显示变换不参与尺寸计算，顶部与 JSON 的 XYZ 仍来自全局可见体严格包络。

为消除背景颜色对排版和尺寸界线的影响，导出截图期间会临时把 SolidWorks 文档场景背景设为纯白（`BackgroundType=1`、RGB 白色），导出结束立即恢复原背景类型与颜色。三点褪色、渐变、背景图片等只影响原文档观感，不再进入前景检测；成图中的模型面板统一在白底生成，`capture_background` 记录原背景类型及是否应用了临时设置。模型和文档场景均不会保存修改。

当端面正交视图仍以原生姿态显示 X/Y 平面、但全局 X/Y 在画面里已旋转时，脚本会在原始截图上增加旋转的 XY 尺寸示意图：沿全局 X、Y 的真实屏幕方向找出模型在该方向的两个支撑点，在模型外侧分别画平行的尺寸线、尺寸界线、双箭头和随轴旋转的 `X 5.46 / Y 5.46` 文字。只叠加标注，不旋转、不重绘模型像素；已水平或竖直的普通视图继续使用常规尺寸线。


## 严格测量与批量加速（2027-01-01）

```powershell
.\.venv\Scripts\python.exe .\sw_extract_info.py --strict
.\.venv\Scripts\python.exe .\sw_extract_info.py --batch
.\.venv\Scripts\python.exe .\sw_extract_info.py --batch --measure-only
.\.venv\Scripts\python.exe .\sw_extract_info.py --batch --stream
.\.venv\Scripts\python.exe .\sw_extract_info.py --batch --with-partitions  # 仅恢复实验性分区
```

- 无参数仍按原方式运行。只加 `--strict` 保留标准图片与图像调试归档，可配合 `--fast`。严格模式只接受零件可见实体体和曲面体的完整六向极值。清单不可靠、体数不符、极值失败或装配体会返回 error，不发布 XYZ。读取结果先检查 status。旧字段 dim_X/Y/Z 保留两位小数，dimensions_mm.X/Y/Z 为未经显示舍入的毫米值。严格范围限于整体坐标轴包络，不能证明加工公差准确；质量与体积见下节。
- `--batch` 隐含严格和快速模式，通过 sw_batch.py 生成临时 .swb 宏，在 SolidWorks 内调用 GetExtremePoint，以二进制双精度返回数据。不会修改宏安全设置。若宏不可用，改用 `--strict --fast`。快速预览使用 960×540 BMP，保留八视角展板，省略调试归档。
- `--measure-only` 隐含严格模式，只返回和保存测量 JSON，不操作视角。可不加 --batch。
- `--stream` 通过标准输入逐行接收 export，每行返回一份 JSON。输入 quit 或关闭输入结束。重复使用 Python 进程，每次重新读取活动模型，无几何结果缓存。原有单次调用不会自动进入此模式。
- 操作时请保持活动文档、配置和可见状态稳定。2027-01-01 使用 224/225 可见体的同一零件，逐体核对 1,344 个极值，全部与 Python 直接调用一致。两种快速路径的成品图仅标题栏有差异，视角和偏好恢复检查通过。

| 测试方式 | 5 次墙钟耗时（秒） | 中位数 |
|---|---|---|
| 批量只测量，每次启动 Python 到退出 | 0.469 / 0.492 / 0.478 / 0.446 / 0.468 | 0.469 |
| 批量九宫格，每次启动 Python 到退出 | 1.112 / 1.047 / 1.060 / 0.971 / 1.043 | 1.047 |
| 批量九宫格，进程内连续请求到收到 JSON | 0.755 / 0.768 / 0.851 / 0.742 / 0.798 | 0.768 |

连续模式首条含启动 0.933 秒，单独统计。独立启动九宫格仍有 4/5 超过 1 秒。以上为单个已打开模型的样本，不代表大型模型或其他配置。以下为早期记录。

## 质量、体积与未知值（2027-01-01）

完整导出（不带 `--measure-only`）读取 SolidWorks 物性，并在 `mass_properties` 中报告读取状态。成功时使用系统单位米、千克计算，再换算成卡片单位；零件通过 `IMassProperty2.IncludeHiddenBodiesOrComponents=false` 只统计可见体。

```json
"mass_properties": {
  "status": "ok",
  "api": "IMassProperty2",
  "scope": "visible_bodies",
  "include_hidden": false,
  "mass_g": 0.965816,
  "volume_mm3": 965.816433,
  "density_g_cm3": 1.0,
  "surface_area_mm2": 2017.94136,
  "center_of_mass_mm": [7.089798, 10.425658, -0.926054],
  "reason": ""
}
```

- 上例是 225/225 可见体的实机样本，`mass_properties` 阶段约 9.5 ms。质量取决于模型的材料和密度设置；API 数值可读不等于材料已被有意设置。
- `mass_g`、`volume_mm3` 为兼容字段，与 `mass_properties` 内数值一致。对象缺失、读取失败或单位/范围无法确认时为 `null` 并带原因，仍可成功导出已经严格确认的包络尺寸；不要把 `null` 转成零。API 成功返回的真实 `0.0` 保留为零。
- `--measure-only` 为保持纯测量快速路径而不请求物性，状态为 `not_requested`。只有缺少 `IMassProperty2` 的旧版 SolidWorks 才回退 `IMassProperty`，此时 `scope=document_default` 并给出范围警告，隐藏对象可能计入，官方 uTools 卡片会显示“未确认”。
- 官方 [uTools 入口](utools_solidworks.cjs) 只接受严格包络、八视图完整且物性状态、范围为 `visible_bodies` 的结果；卡片中的 0 g 或 0 mm³ 是已读取的零值，`null`、失败或旧接口范围不明显示“未确认”。



## 快速预览与标准导出（2027-01-01 实测更新）

已打开模型时运行 ` .\.venv\Scripts\python.exe .\sw_extract_info.py --fast `。快速模式保留可见体精确极值、特征分析、九宫格和 result.json。每个视角优先用 960×540 BMP，失败回退到标准 PNG。构图可能改变，跳过调试图片、调试 JSON 和仅供调试的逐体名称及近似框（极值失败仍读近似框）。通过 capture_mode、bmp_views、missing_views 和 snapshot.geometry_source 核对输出。无参数调用仍为标准导出，保留调试文件。

在同一已打开的 225/225 可见零件上，从启动 Python 子进程至退出，最后五次快速模式为 2.869、2.778、2.696、2.707、2.693 秒，均无截图回退或缺图。标准模式单次 5.405 秒。两种模式尺寸均为 22.72 × 20.72 × 10.27 mm。未验证部分隐藏、大型装配体或首次生成 COM 缓存的耗时。该早期样本的物性零值来自已修复的 COM 调用错误，新版结果见上节。

两种模式都复用可见体枚举，使用 CommandInProgress，按精确包围盒投影上限筛选斜向极值候选，取消固定等待，临时关闭视图动画并恢复视图与所改偏好。运行期间请避免手动切换文档或调整视角。



在 SolidWorks 中打开模型，在项目根目录运行正式入口。

```powershell
.\.venv\Scripts\python.exe .\sw_extract_info.py
```

脚本通过 COM 读取当前模型，计算尺寸和特征包络，生成多视角图片。请将 `sw_snapshot.py` 与主脚本一起保留。原运行命令不变。

## 导出位置与状态

默认在 SolidWorks 返回的已存在文档旁创建 `SW_Output/<模型名>/<时间>_<可见状态>_<编号>/`。导入的 STEP 尚未另存时，SolidWorks 会把当前文档路径报告为不存在的 `*.step.SLDPRT`；脚本会在 SolidWorks 当前工作目录中核对该导入名对应的实际 STP/STEP，确认存在后仍输出到该 STP/STEP 所在的目录。源目录较深时，脚本会优先保留原布局，放不下时逐步缩短模型目录和生成文件名并附加稳定哈希，以保证结果仍写在源文件旁。每次导出独立保存成品 PNG、`result.json` 和含原图、面板、诊断记录的 `debug/`。旧的 `output_images` 和 `output_debug` 不再接收新结果。

导入后如果只有临时文档或另存的零件路径，可显式指定当前模型对应的原始 STEP，备注也可单独使用。

```powershell
.\.venv\Scripts\python.exe .\sw_extract_info.py --source "D:\项目\Camera V1.2.stp" --note "隐藏镜头，检查主体"
```

`--source` 只指定来源和输出位置，不打开或切换模型。请确保与当前活动模型对应。脚本检查扩展名和文件存在性，不根据窗口标题推断来源。来源不明或目录不可用时，依次尝试脚本目录和系统临时目录下的 `SW_Output`。临时目录可能被系统清理。

标准输出仍为 JSON。按 `output_dir` 查找本次目录，`output_fallback` 记录路径回退原因，`snapshot.path_source` 记录来源识别方式，`snapshot` 还记录配置、显示状态、隐藏清单、文档修改状态和读取异常。`timings.phases_ms` 使用单调时钟记录连接、读取、包络、各视角、绘制与落盘耗时；它们只用于性能分析，不参与业务判断。零件按实体体和曲面体统计，装配体按组件实例统计，压缩组件单列。全部可见仅描述当前清单，不能证明源模型未改动。快照不保存模型几何。

缺图时检查 `partial` 和 `missing_views`。目录中的 `in_progress` 表示尚未完成或被中断，`error` 表示失败。脚本不主动展开装配体，但仍切换视角，完整视图恢复安排在第四阶段。

项目当前状态、实机性能数据、已知问题和恢复优化时的入口见 [交接记录](HANDOFF.md)。

## 历史资料

[2027-01-01 归档](0.Archived/2027-01-01/) 中的两个同名输出目录保存整理前的结果。旧记录中的绝对路径仍指向原位置。按原文件名在归档中查找历史结果。

历史模型截图、调试几何和本机运行输出只保留在本地。线上仓库跟踪脚本、说明、测试及归档源码；归档清单中列出的生成结果仍可通过本地归档查找。

- [历史脚本](0.Archived/2027-01-01/versions/) 中无扩展名的 v9 与归档时的正式入口内容相同，内部版本标记仍为 V8。
- [原说明](0.Archived/2027-01-01/README.md)、[文档](0.Archived/2027-01-01/docs/)、[备份](0.Archived/2027-01-01/backups/) 和 [C++ 项目](0.Archived/2027-01-01/cpp/) 保留原内容。
- [归档清单](0.Archived/2027-01-01/inventory.csv) 中的 Archived 路径相对于清单所在目录。
- [uTools 模块入口](utools_solidworks.cjs) 通过常驻 Python 流式进程提取并复制卡片。完成后调用 `utools.shellOpenPath`，用系统默认图片查看器打开成品图；若旧版没有该接口、打开失败或返回错误信息，则回退到 `shellShowItemInFolder` 定位文件，仍失败时卡片路径保留可手动打开。`javascript_reference/` 保留本地旧参考，不纳入公开提交。

## 离线测试

从项目根目录执行。当前套件复用归档中的几何测试，用独立快照路径断言替换旧固定目录断言。

```powershell
.\.venv\Scripts\python.exe -B -m unittest discover -s tests -q
```

Node 可用时运行 `node tests/test_utools.cjs` 验证卡片对已知值、真实零值、未知值和缺图的处理。
