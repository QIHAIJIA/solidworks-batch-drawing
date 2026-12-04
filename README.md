# 转工程图 · SolidWorks 批量零件工程图生成器

把一堆零件（`.SLDPRT` / `.step`）丢进文件夹，双击一下，自动生成**带 GB 图框、四个标准视图、尺寸与孔标注**的工程图（.SLDDRW），并同时导出可直接发厂家的 PDF。

面向的场景：碳板 / CNC / 钣金外协加工——图纸要给厂家看得懂，而不是只给几个光秃秃的视图。

![示例 1](docs/sample_1.png)

![示例 2](docs/sample_2.png)

> 上面两张是本工具实际跑出来的图纸（未经手工修改）：四个视图、模型尺寸、`4 x M4-6H 完全贯穿` 这类孔标注、标题栏名称与比例都是自动填的。

---

## 特性

| | |
| --- | --- |
| 批量 | 一次放几十个零件，排队跑完，失败不中断 |
| 格式 | `.SLDPRT` 直接出图；`.step/.stp/.igs` 先自动转成 SLDPRT 再出图 |
| 视图 | 前 / 上 / 右 / 等轴测四个视图，自动缩放并吸附到标准比例（1:1、1:2、1:3、1:5、1:10…） |
| 标注 | 导入模型尺寸 + 孔标注：通孔 ⌀、沉孔、螺纹孔 `M3-6H`、深度、圆角、角度 |
| 排版 | 越出图框 / 压标题栏 / 互相重叠的标注自动挪位、错开 |
| 标题栏 | 「图样名称」自动填零件名（过长折两行）、「比例」按视图实际比例填、材料与质量由模型属性带出 |
| 输出 | 同名 `.SLDDRW` + `.pdf`（A4 横向、字体内嵌、文字可搜索） |
| 无界面 | 全程驱动 SolidWorks COM，不需要人盯着点鼠标 |

## 快速开始

**依赖**

- Windows 10/11
- SolidWorks（实测 2026 SP3.2；理论上 2020 及以后版本可用，未逐一验证）
- Python 3.9+（脚本用 pywin32 驱动 SolidWorks；bat 会自动尝试安装 pywin32）

**三步**

1. 把零件复制进 `输入` 文件夹（可以混放 SLDPRT 和 STEP）；
2. 双击 `一键转工程图.bat`（会自己启动 SolidWorks，跑完窗口停住，按任意键关闭）；
3. 到 `输出` 文件夹取 `.SLDDRW` 和 `.pdf`，`转换日志.txt` 里有每个零件的处理结果。

实测速度约 1~3 分钟一个零件（导入标注 + 排版 + 导 PDF），24 个零件约半小时。

## 目录结构

```
转工程图\
├─ 一键转工程图.bat        ← 双击这个
├─ 转工程图.py             ← 主程序
├─ 使用说明.md             ← 中文详细说明
├─ 模板\
│   └─ gb_frame_predef.drwdot   ← A4 横向 GB 图框 + 4 个预定义视图
├─ 输入\                  ← 放零件
└─ 输出\                  ← 结果（PDF / SLDDRW / 日志 / STEP转零件）
```

## 工作原理（为什么这么绕）

这部分是踩坑换来的，改代码前建议先看：

1. **模板必须含「预定义视图」**。SolidWorks Task Scheduler 的「生成工程图」任务如果拿到一个没有预定义视图的空白模板，批处理进程 `sldworks.exe /B /Create_Drawings` 会**每件都崩溃**（事件日志里是 `VBEUI.DLL_unloaded`，`c0000005`），而且不写任何日志。这条坑很适合作为「为什么自己写脚本」的理由。
2. **预定义视图没有 API 能创建**。`IDrawingDoc` 只有 `InsertModelInPredefinedView`（往已有预定义视图里灌模型）。所以 `模板\gb_frame_predef.drwdot` 是手工做好并保存的，**不要删掉里面那 4 个预定义视图**。
3. **两阶段出图**。在「新建、还没存盘」的工程图上调用 `InsertModelAnnotations4` 是**空操作**（只有中心线）。必须先 `NewDocument → InsertModelInPredefinedView → 排版 → SaveAs2` 存盘关掉，再 `OpenDoc6` 重新打开，这时导入模型尺寸/孔标注才真正生效。
4. **标注位掩码**：`InsertModelAnnotations4(0, 8|32768|65536|131072|1048576, True, ...)` = 模型尺寸 + 标记尺寸 + 异形孔轮廓 + 异形孔定位 + 孔标注。
5. **排版**：自动尺寸继承模型草图原位，会跑到图框外/标题栏上。脚本按「图框内缩 5 mm」夹回，压标题栏的抬到标题栏上沿，同视图内成对重叠的上下错开。
6. **标题栏**：`INote.SetText()` 直接改，不需要 `EditTemplate`；比例由 `IView.ScaleDecimal` 反算成 `1:2` 形式写入。

## 已知限制

1. **STEP 件没有尺寸**。STEP/IGES 不带特征与草图，SolidWorks 无法回溯尺寸，只出四视图 + 图框 + PDF。想要带尺寸请给原始 SLDPRT。
2. **螺纹孔标注依赖「异形孔向导」**。用异形孔向导做的孔能标出 `4 x M3-6H 完全贯穿`；用拉伸切除做的圆孔只能标 `⌀3.10 完全贯穿`，螺纹规格要人工补。
3. **排版是自动的，不是人排的**。复杂零件仍需打开图纸手动顺一遍标注（拖一下即可）。
4. **折弯钣金**不出展开图 / 折弯线，需要的话在 SolidWorks 里手工加「平板型式」视图。
5. 只支持 Windows（依赖 SolidWorks COM）；文件名避免 `# % &` 等特殊字符。
6. 版面坐标（`FRAME` / `SLOTS` / `TITLE_BLOCK` / `TITLE_NAME_XY`）是按自带的 A4 模板量的，换幅面要一起改。

## 换图框 / 换幅面

模板是 `模板\gb_frame_predef.drwdot`。要换成 A3 或你们自己的图框：

1. 在 SolidWorks 里打开该 `.drwdot`，右键图纸 → 属性 → 图纸格式，换图框；
2. **务必保留 4 个预定义视图**（特征树里的「工程图视图1~4」），没有它们出图会失败或没有视图；
3. 另存为 `.drwdot` 覆盖同名文件；
4. 如果幅面变了，同步修改 `转工程图.py` 顶部的 `FRAME` / `SLOTS` / `TITLE_BLOCK` / `TITLE_NAME_XY`。

## 命令行

```bat
python 转工程图.py --input 输入文件夹 --output 输出文件夹
                   [--no-pdf]            只出 SLDDRW
                   [--only 关键字]        只处理文件名含该关键字的零件
                   [--template 模板路径]  换一个 .drwdot 模板
```

退出码：`0` 全部成功 / `1` 输入为空 / `3` 有零件失败 / `4` 已有进程在跑。

## FAQ

**Q：找不到 SolidWorks？**
脚本按「环境变量 `SLDWORKS_EXE` → 注册表 → 常见安装路径」自动找 `sldworks.exe`；找不到就先手动打开 SolidWorks 再运行。

**Q：提示「已经有一个转换进程在运行」？**
上一次窗口还没结束，等它跑完；确认没在跑就删掉 `输出\转换中.lock` 再试。

**Q：旧图纸没被覆盖？**
旧图纸正开在 SolidWorks 里会被锁住，先关闭。

**Q：为什么不用 SolidWorks 自带的 Task Scheduler？**
见上面「工作原理」第 1 条：没有预定义视图的模板会让批处理崩溃，而且官方任务不产生可读日志。另外 Task Scheduler 出的图只有视图、没有任何尺寸。

## 测试环境

Windows 11 + SolidWorks 2026 SP3.2（34.3.2.0003）+ Python 3.13 + pywin32。

## English

Batch drawing generator for SolidWorks: drop parts (`.SLDPRT` / STEP) into a folder, run `一键转工程图.bat`, and get one `.SLDDRW` + `.pdf` per part, each with a GB A4 frame, four standard views, model dimensions, hole callouts (through holes, counterbores, tapped holes), auto-arranged annotations, and a title block filled with part name, scale, material and mass.

Requirements: Windows, SolidWorks (tested on 2026 SP3.2), Python 3.9+ with pywin32. Windows-only, COM-driven. STEP inputs get views but no dimensions (neutral formats carry no features). Templates must contain predefined views — see "工作原理" above.

## License

MIT. 见 [LICENSE](LICENSE)。

SolidWorks / SOLIDWORKS 是 Dassault Systèmes SolidWorks Corporation 的商标；本项目与该公司无关，仅为自动化脚本。
