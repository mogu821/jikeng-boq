---
name: foundation-pit-bid-boq
description: 根据基坑支护方案图（DWG/DXF）与土方开挖专项施工方案（DOCX）编制基坑支护工程招标清单。当用户提供基坑支护图纸和施工方案并要求出招标清单、工程量清单、挂网喷浆清单、边坡支护报价清单，或要求核对图纸与方案的工程量差异时使用。产出含分部分项工程量清单、措施项目清单、工程量计算书、编制说明的 XLSX，工程量由图纸几何实算并可逐项追溯。
agent_created: true
---

# 基坑支护招标清单

图纸 + 施工方案 → 可直接招标的四表清单。工程量从图元坐标实算，逐项可回溯到计算书。

## 一条命令

```powershell
python scripts\pipeline.py --auto --out out
```

`--auto` 自己找当前目录里的图纸和方案，不用填路径。要指定就用 `--dxf 图.dxf --docx 方案.docx --out out --project "项目名"`。

跑完**只读 `out\summary.md` 一个文件**。

## 铁律

1. **第一个动作就是执行上面那条命令。** 不要先核对环境、不要列目录、不要读脚本、不要通读本文档。
2. **只读 `out\summary.md`。** 不要打开 xlsx，不要逐表核对，不要读 `out\_raw\`。
3. **校验用脚本不用 Excel。** `python scripts\verify_boq.py <清单.xlsx>`，0.3 秒出 PASS/FAIL。本机开一次 Excel 要 15–30 秒，实测被开关 16 次时吃掉 4 分钟。
4. **不要转 PDF。** 用户要了再转。
5. **失败就停。** 把报错原文贴给用户，不要换参数反复试同一个脚本。
6. **只有 DWG 且本机没有 ODA：到此为止。** 就一句话——「这台机器没有 DWG 转换器，请把图纸另存为 DXF 再发我」。禁止切换机器、禁止找替代工具、禁止用识图读 DWG。
7. 命令一律用 PowerShell，Windows 上没有 bash。

## 产出

- `out\summary.md` — 读到哪些量、自动填了什么、还缺什么
- `<项目名>_基坑支护招标清单.xlsx` — 分部分项 / 措施项目 / 工程量计算书 / 编制说明
- `out\config.draft.json` — 改完重跑 `build_boq.py` 即可定稿
- `out\_raw\` — 中间产物，不用看

## 需要细节时再读

只在排查异常、改脚本、或用户追问计算口径时才读：`references\workflow.md`（流程与公式）、`references\feature_templates.md`（项目特征写法）、`references\qa_checklist.md`（质检清单）。
