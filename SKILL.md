---
name: foundation-pit-bid-boq
description: 根据基坑支护方案图（DWG/DXF）与土方开挖专项施工方案（DOCX）编制基坑支护工程招标清单。当用户提供基坑支护图纸和施工方案并要求出招标清单、工程量清单、挂网喷浆清单、边坡支护报价清单，或要求核对图纸与方案的工程量差异时使用。产出含分部分项工程量清单、措施项目清单、工程量计算书、编制说明的 XLSX，工程量由图纸几何实算并可逐项追溯。
agent_created: true
---

# Foundation Pit Bid BOQ（基坑支护招标清单编制）

## Overview

把基坑支护方案图（DWG/DXF）和专项施工方案（DOCX）转成一份可直接招标的工程量清单：分部分项、措施项目、工程量计算书、编制说明四个工作表。核心原则是**按图纸几何实算，不照抄施工方案材料表的数量**，并且所有工程量由计算书公式驱动清单，可逐项追溯。

## Quick start（先看这里）

**一条命令跑完，不要逐个脚本跑，更不要通读 scripts/。**

**禁止的开场动作**：不要先核对运行环境、不要先列目录、不要先确认文件在不在、不要先通读 SKILL 全文或脚本。第一个动作就是执行下面这条命令。报错了再按 Step 0 排错。

> **执行环境**：本技能运行在 Windows 上，命令一律用 PowerShell 工具执行。
> Windows 没有可用的 bash，**不要用 bash 工具跑下面的命令**，否则会直接失败。
> 路径分隔符用反斜杠或正斜杠都行，Python 都能识别。

```powershell
python scripts\pipeline.py --dwg 图纸.dwg --docx 方案.docx --out out --project "项目名"
```

只有 DXF 就给 `--dxf`，没有方案就省掉 `--docx`。它在一次调用里做完：转格式 → 解析图纸 → 提取方案 → 自动组配置 → 出四表清单 → 自动校验。

产出都在 `out\` 下，**只需要读 `out\summary.md` 这一份**：

- `summary.md` — 一页纸：图纸读到了什么量、自动填了什么、还缺什么
- `config.draft.json` — 已填好周长/深度/坡率的配置
- `<项目名>_基坑支护招标清单.xlsx` — 四表清单
- `report.json` / `plan.txt` — 需要深挖时的原始解析结果

之后再按 summary 里「仍需人工确认」那几项逐条定稿，改 `config.draft.json` 后单独重跑 `build_boq.py` 就行。

> 为什么不让你逐个跑脚本：8 个脚本共 40 KB，通读一遍就吃掉大半上下文，一轮十来分钟还容易卡死。要看某个脚本干什么，用 `--help`。

### 不要做（已实测的时间黑洞）

- **不要用 Excel / WPS 打开生成的 xlsx 去看、去截图、去改格式。** 本机启动一次 Excel 冷启 15–30 秒，实测一轮下来被开关了 16 次，光这一项吃掉 4 分钟。要校验就用 `python scripts\verify_boq.py --xlsx <文件>`，0.3 秒出 PASS/FAIL。
- **不要主动把清单转成 PDF。** 用户明确要了再转，且转之前先问一句。
- **不要出表后逐表人工核对。** 只读 `out\summary.md`，有疑问看它列的「仍需人工确认」。
- **不要重复执行同一个脚本。** 一次不成功就把报错原文贴出来，不要换个参数反复试。

## When to use

- 用户提供基坑支护 DWG/DXF 图纸 + 土方开挖或支护专项施工方案 DOCX，要求出招标清单/工程量清单。
- 用户要求核对图纸与施工方案的工程量差异。
- 用户要求把护坡综合项拆成坡面修整、钢板网铺设、喷射混凝土等分项并写全项目特征。

## Workflow

### Step 0 — 环境自检

`pipeline.py` 会自动处理大部分环境问题。只有需要手工分步、或者排查依赖时，才单独跑：

```powershell
python scripts/check_env.py
```

一条命令列出 openpyxl、ezdxf、matplotlib、python-docx、ODA 的状态，以及缺什么、该敲哪条命令补。缺 ezdxf 不影响出清单（自动降级到内置 `dxf_lite`）；缺 openpyxl 则一定出不了 XLSX。

### Step 1 — 识别源文件

确认图纸真实格式（DWG 文件头 `AC1032` = AutoCAD 2018，`AC1027` = 2013）。不要相信扩展名，DWG 改名成 PDF 的情况很常见。

### Step 2 — DWG 转 DXF

运行 `scripts/dwg_to_dxf.py`。**关键坑**：ODA File Converter 在设有 `http_proxy`/`https_proxy` 的环境下会静默退出、不报错也不产文件。脚本已清除代理环境变量，不要直接用 shell 调用 ODA。

```powershell
python scripts/dwg_to_dxf.py <input.dwg或目录> <输出目录>
```

没有 ODA 时，脚本里转不了 DWG（**ezdxf 只能读 DXF，读不了 DWG**，别在这上面绕）。

**本机没有 ODA 就到此为止，停下来问用户。** 以下动作全部禁止，做了只会白耗时间：

- 禁止切换到另一台机器 / 另一个环境去转（文件过不去，环境也不共享）
- 禁止寻找替代转换工具链、禁止试 CAD 快速看图之类的看图软件导出
- 禁止用图像识别去“读”DWG 里的尺寸
- 禁止反复重试转换

正确做法只有一句，直接对用户说：

> 这台机器没有 DWG 转换器。请在 CAD 里把图纸另存为 DXF 再发我，或者装一个 ODA File Converter。

用户给了 DXF 之后，从 Step 3 继续，其余流程不变。

### Step 3 — 解析图纸

运行 `scripts/analyze_dxf.py` 提取全部文字标注、图层实体统计、线段/多段线长度与尺寸标注。按图面 y/x 坐标排序输出，便于对照剖面图和大样图读参数。

装了 ezdxf 就用 ezdxf；没装会自动切到内置 `dxf_lite`（纯标准库），输出结构完全一致，区别只有两点：块引用不展开、多段线里的圆弧按弦长计。基坑轮廓多由直线段构成，这两点通常不影响结果。GBK 编码的老图纸也能自动识别。

```powershell
python scripts/analyze_dxf.py <input.dxf>                    # 人类可读输出
python scripts/analyze_dxf.py <input.dxf> --json report.json  # 结构化输出（需指定文件名）
```

需要看图时用 `scripts/render_dxf.py` 把 DXF 分区域渲染成 PNG，再用图像识别读尺寸。

### Step 4 — 读取施工方案

用 `scripts/extract_docx.py` 导出纯文本，重点读：工程概况（开挖尺寸/深度）、施工工艺章节（挂网喷浆的坡面修整/网片铺设/泄水孔/喷射混凝土/养护）、材料计划表、监测章节。

```powershell
python scripts/extract_docx.py <plan.docx> --output plan.txt
```

### Step 5 — 交叉核对（必做）

逐项对比图纸标注与方案材料表。**施工方案材料表中的面积经常是直接抄开挖面积，不是坡面面积，不能作为清单工程量**。差异必须写进编制说明。检查清单见 `references/qa_checklist.md`。

### Step 6 — 计算工程量

按图纸坐标实尺量取周长，按 `坡面面积 = (上口周长 + 下口周长) / 2 × 开挖深度 × √(1+坡率²)` 计算。坡率 1:0.75 时斜长系数为 1.25。所有中间量写进「工程量计算书」，用公式串联，不要让清单硬编码数字。

### Step 7 — 编制清单

以 `assets/config.example.json` 为模板写配置文件，运行 `scripts/build_boq.py` 生成 XLSX。

```powershell
python scripts/build_boq.py --config config.json --output 招标清单.xlsx
```

配置中清单项的 `qty` 字段写 `'工程量计算书'!F<行号>` 形式的公式，计算书的 `result` 字段写 Excel 公式。生成后用工作簿重算脚本刷新公式缓存并扫描错误。

### Step 8 — 项目特征描述

按 `references/feature_templates.md` 写全特征，每条包含：部位、材料规格（网孔尺寸写 60mm×100mm 而非 6×10）、工艺参数、计量口径、计价边界。**计价边界必须写明哪些内容单列另计**，否则投标人会重复报价或漏报。护坡综合项如需拆分，拆为坡面修整 / 钢板网铺设 / 喷射混凝土（含养护）三项，三项工程量相同并明确注明"同一坡面，不得重复计量"；养护不单独列项（无法独立验收计量，易产生不平衡报价）。

### Step 9 — 校验

先运行 `scripts/verify_boq.py <清单.xlsx>` 做自动检查（公式引用列、工程量联动、合价行号、合计区间、合并单元格错位），再按 `references/qa_checklist.md` 逐条人工过一遍。

```powershell
python scripts/verify_boq.py 招标清单.xlsx
```

生成 XLSX 后必须重算公式缓存（WorkBuddy 环境用 sheet 重算工具，命令行环境用 LibreOffice headless 转换一次），否则 `data_only=True` 读到的工程量是 None。

## Resources

### scripts/
- `pipeline.py` — **一键入口**：图 + 方案 → 清单 + 摘要，一次调用跑完
- `check_env.py` — 环境自检：依赖、ODA、缺失项与修复命令（排错时用）
- `dwg_to_dxf.py` — 清除代理后调用 ODA 转换 DWG→DXF
- `analyze_dxf.py` — 解析 DXF 文字标注、图层、几何量（ezdxf 优先，缺失自动降级）
- `dxf_lite.py` — 零依赖 DXF 解析器，analyze_dxf 的内置兜底
- `extract_docx.py` — 提取 DOCX 全文为纯文本（零第三方依赖）
- `build_boq.py` — 配置驱动的招标清单 XLSX 生成器
- `render_dxf.py` — DXF 分区域渲染成 PNG（需 ezdxf + matplotlib）
- `verify_boq.py` — 清单公式与结构自动校验

### references/
- `workflow.md` — 详细工作流、参数取值与计算公式
- `qa_checklist.md` — 质量检查清单（含本次实战踩坑记录）
- `feature_templates.md` — 项目特征描述模板与计价边界写法

### assets/
- `config.example.json` — 清单配置模板

## Notes

- 清单单位、编码遵循 GB50854-2013；补充项用「补001」递增编码。
- 输出文件保留投标人填报综合单价/合价的空列，不预填价格。
- 不把图纸和施工方案原文放进技能包（项目资料，开源时只发布方法论与脚本）。
