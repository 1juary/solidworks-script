# SolidWorks 模型信息与包络提取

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

## 离线测试

从项目根目录执行。当前套件复用归档中的几何测试，用独立快照路径断言替换旧固定目录断言。

```powershell
.\.venv\Scripts\python.exe -B -m unittest discover -s tests -q
```
