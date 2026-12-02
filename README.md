# 一键基坑支护清单

> **基坑支护图 + 方案 = 一键出基坑支护清单**
>
> 仓库名 `foundation-pit-bid-boq` · 面向工程造价 / 商务管理

把"照图算量"这件事从手工活变成可复用流程：解析图纸标注与几何 → 读取施工方案工艺参数 → 交叉核对差异 → 按图纸实尺计算工程量 → 生成带公式联动的四表招标清单。

## 为什么做这个

照图算量是造价人的基本功，不是照图猜量。

施工方案里的材料表是为组织施工服务的，不是为招标清单服务的。它多半是拍出来的：套别的项目、按经验估，拿开挖面积直接当挂网面积用——前者是水平投影，后者是坡面斜长，坡率 1:0.75 就差出 1.25 倍。这个数进了清单，结算时就是扯皮的口子，而且扯不清。

所以我做这个技能时只认图纸：工程量从图元坐标实算，坡面面积按上下口周长、开挖深度和坡率推斜长，每一条都能回溯到计算书里的一行公式。清单上的数字不是我填的，是算出来的。

## 功能

- DWG → DXF 转换（自动规避 ODA 被代理环境变量噎住的静默失败）
- DXF 文字标注、图层、多段线长度、尺寸标注解析
- DOCX 施工方案全文提取（零第三方依赖）
- **逐坑识别支护形式**：土钉墙 / 桩锚 / 钢板桩 / 放坡挂网喷浆 / 自然放坡，各出各的子目
- 四表清单生成：分部分项 / 措施项目 / 工程量计算书 / 编制说明
- 工程量由计算书公式驱动，可逐项复核
- 项目特征描述模板与计价边界写法，防止重复报价和不平衡报价

## 安装

### WorkBuddy 技能目录

```powershell
git clone https://gitee.com/mogu821/foundation-pit-bid-boq.git ~/.workbuddy/skills/foundation-pit-bid-boq
```

或直接下载 Release 中的 `foundation-pit-bid-boq.zip`，解压到：

- Windows: `%USERPROFILE%\.workbuddy\skills\foundation-pit-bid-boq`
- macOS/Linux: `~/.workbuddy/skills/foundation-pit-bid-boq`

重启 WorkBuddy 后，技能即可被自动识别。触发词示例：

> 根据图纸和施工方案，给我出一个基坑支护招标清单

## 装上就能跑

**方式一，双击**：把图纸和施工方案放进技能目录，双击 `run.cmd`。结果在 `out\`，先看 `out\summary.md`。

**方式二，一条命令**：

```powershell
python scripts\pipeline.py --auto --out out
```

`--auto` 自己挑当前目录里的图纸和方案，不用填任何路径。指定文件才需要 `--dxf 图纸.dxf --docx 方案.docx --out out --project "项目名"`。

实测：一张基坑平面图 + 一份专项方案，**1.7 秒**出四表清单并通过校验。

输出目录只有三个文件值得看：

- `out\summary.md` — 读到了什么量、自动填了什么、还缺什么
- `out\<项目名>_基坑支护招标清单.xlsx` — 四表清单
- `out\config.draft.json` — 改完重跑 `build_boq.py` 即可定稿

中间产物全部收在 `out\_raw\`，正常不需要打开。

### 依赖

先跑一次自检，它会告诉你当前机器缺什么、该敲哪条命令：

```powershell
python scripts/check_env.py
```

- **必需**：`openpyxl`（写 XLSX）
- **可选**：`ezdxf`（解析 DXF；不装会自动降级到内置 `dxf_lite`，纯标准库，结果一致）
- **可选**：`matplotlib`（把图纸渲染成 PNG 看图用）
- **可选**：`python-docx`（不装也能用 `extract_docx.py` 零依赖提取）

```powershell
pip install openpyxl -i https://pypi.tuna.tsinghua.edu.cn/simple
```

DWG 转 DXF 需要 [ODA File Converter](https://www.opendesign.com/guestfiles/oda_file_converter)（免费，需注册下载）。没有 ODA 时脚本转不了 DWG——ezdxf 读不了 DWG，只能让 CAD 另存为 DXF。

## 快速开始

```powershell
# 0. 环境自检（缺什么、装什么，一条命令看清）
python scripts/check_env.py

# 1. DWG 转 DXF（已有 DXF 可跳过）
python scripts/dwg_to_dxf.py drawing.dwg ./dxf

# 2. 解析图纸，查看标注和几何
python scripts/analyze_dxf.py ./dxf/drawing.dxf --json report.json

# 3. 提取施工方案
python scripts/extract_docx.py plan.docx --output plan.txt

# 4. 按 assets/config.example.json 写配置，生成清单
python scripts/build_boq.py --config config.json --output 基坑支护招标清单.xlsx

# 5. 自动校验公式与结构（可选但推荐）
python scripts/verify_boq.py 基坑支护招标清单.xlsx --config out/config.draft.json

# 6. 需要看图读尺寸时渲染 DXF（可选）
python scripts/render_dxf.py ./dxf/drawing.dxf --output-dir ./png \
    --region section:365000,520000,238000,263000
```

生成的 XLSX 需用表格软件打开一次以刷新公式缓存（或用 WorkBuddy 的 sheet 重算工具），
否则用 `openpyxl(data_only=True)` 读到的工程量是 None。

## 目录结构

```
foundation-pit-bid-boq/
├── SKILL.md                       # 技能元数据与工作流
├── scripts/
│   ├── check_env.py               # 环境自检（依赖 / ODA / 修复命令）
│   ├── dwg_to_dxf.py              # ODA 转换（清代理）
│   ├── analyze_dxf.py             # DXF 解析（ezdxf 优先，可降级）
│   ├── dxf_lite.py                # 零依赖 DXF 解析器
│   ├── extract_docx.py            # DOCX 全文提取（零依赖）
│   ├── build_boq.py               # 配置驱动清单生成器
│   ├── render_dxf.py              # DXF 分区域渲染 PNG
│   └── verify_boq.py              # 清单公式与结构自动校验
├── references/
│   ├── workflow.md                # 详细工作流与计算公式
│   ├── qa_checklist.md            # 质量检查清单（含实战踩坑）
│   └── feature_templates.md       # 项目特征描述模板
└── assets/
    └── config.example.json        # 清单配置模板
```

## 输出示例

清单包含四个工作表：

| 工作表 | 内容 |
|---|---|
| 分部分项工程量清单 | 项目编码、名称、特征、单位、工程量、报价列 |
| 措施项目清单 | 安全文明、冬雨季、夜间、机械进出场等 |
| 工程量计算书 | 输入参数、计算式、结果，驱动清单工程量 |
| 编制说明 | 依据、计量口径、差异说明、承包范围、报价要求 |

## 设计约定

- **能离线跑**：DXF 解析带零依赖兜底，没装 ezdxf 也能出清单，不拿环境当借口。
- **形式逐坑判**：同一项目几个坑深度、坡率、做法常常不同，逐坑判形式、逐坑算量，不拿一套模板套到底。
- **图纸优先**：方案材料表与图纸不符时，以图纸为准并在编制说明中列明差异。
- **公式联动**：清单工程量引用计算书单元格，不硬编码。
- **特征写全**：材料规格写到毫毫米级（如网孔 60mm×100mm、丝径 1.2mm），不写易误读的简写。
- **边界写死**：护坡项与单列钉孔项双向写明计价边界，堵住重复报价。
- **不预填价格**：综合单价列留给投标人填报。

## 适用场景

基坑挂网喷浆护坡、土钉墙、桩锚（灌注桩+锚索）、钢板桩、自然放坡，配套排水沟与集水坑、临边防护与上下通道、基坑监测的招标清单编制。同一项目里不同坑做法不同时，按坑分别列项、编码连续。

清单条数不是固定的：两坑都放坡挂网出 16 条，都土钉墙出 16 条，都桩锚出 18 条，都钢板桩出 13 条，都自然放坡出 11 条，一土钉墙一挂网出 17 条。条数随形式和坑数走，不对就说明形式判错了。

项目编码按 **GB/T 50854-2024《房屋建筑与装饰工程工程量计算标准》**（2025-09-01 起实施，已替代废止的 GB 50854-2013）附录 B 设置：土钉 010202008、喷射混凝土 010202009、锚杆（锚索）010202007、型钢桩及钢板桩 010202006、钢筋混凝土腰梁及冠梁 010202012、钢腰梁 010202014、钢支撑 010202015、泥浆护壁成孔灌注桩 010302001。标准附录未单列的配套项（修坡、挂网、泄水孔、排水沟、集水坑、挡水坎、栏杆、爬梯、监测）按补充项目「补xxx」列项。

## 许可证

MIT License，详见 [LICENSE](LICENSE)。

## 免责声明

本技能输出的工程量基于图纸坐标的程序化量取和公开的计算规则，仅供招标编制参考。实际招标前应经造价人员复核，并结合现场条件、地质勘察报告和当地计价规定调整。作者不承担因直接使用清单产生的经济和法律责任。
