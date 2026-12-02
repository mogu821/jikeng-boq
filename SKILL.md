---
name: foundation-pit-bid-boq
description: 一键基坑支护清单——基坑支护图 + 方案 = 一键出基坑支护清单。根据基坑支护方案图（DWG/DXF）与土方开挖专项施工方案（DOCX）编制基坑支护工程招标清单。当用户提供基坑支护图纸和施工方案并要求出招标清单、工程量清单、挂网喷浆清单、边坡支护报价清单，或要求核对图纸与方案的工程量差异时使用。产出含分部分项工程量清单、措施项目清单、工程量计算书、编制说明的 XLSX，工程量由图纸几何实算并可逐项追溯。
agent_created: true
---

# 基坑支护招标清单

图纸 + 施工方案 → 可直接招标的四表清单。工程量从图元坐标实算，逐项可回溯到计算书。

## 一条命令

```powershell
python scripts\pipeline.py --auto --out out
```

`--auto` 自己找当前目录的图纸和方案。要指定就 `--dxf 图.dxf --docx 方案.docx --out out --project "项目名"`。

**跑完摘要会直接打印在终端里**，不用再读任何文件。

## 铁律

**工具调用预算：正常 1 次，最多 2 次。超过就是走错了。**

1. **第一个动作就是执行上面那条命令。** 不要先核对环境、不要列目录、不要读脚本、不要通读本文档。
2. **结果已经打印在终端里。** 不要 Read `summary.md`，不要打开 xlsx，不要读 `_raw\`。直接把终端输出整理给用户。
3. **校验用脚本不用 Excel。** `python scripts\verify_boq.py <清单.xlsx>`，0.3 秒。本机开一次 Excel 要 15–30 秒。
4. **不要转 PDF。** 用户要了再转。
5. **失败就停。** 贴报错原文，不要换参数反复试。
6. **DWG 交给脚本自己转。** 脚本会依次探测 ODA → dwg2dxf → AutoCAD accoreconsole，有就自动转，不用你管。三个都没有时才会报「没有转换引擎」，那时才让用户另存 DXF——并且禁止切机器、禁止找替代工具、禁止用识图读 DWG。
7. 命令一律用 PowerShell，Windows 上没有 bash。

## 产出

- `<项目名>_基坑支护招标清单.xlsx` — 分部分项 / 措施项目 / 工程量计算书 / 编制说明
- `config.draft.json` — 改完重跑 `build_boq.py` 定稿
- `summary.md` — 与终端输出相同，留档用

## 需要细节时再读

只在排查异常、改脚本、或用户追问计算口径时读：`references\workflow.md`（流程与公式）、`references\feature_templates.md`（项目特征写法）、`references\qa_checklist.md`（质检清单）。
