# Opto-Mechanical High-Quality FMEA Workbench (`optomech-fmea-workbench`)

一套面向**光机结构、激光模组与精密视觉传感器**的 **AIAG & VDA 第五版 FMEA 全生命周期工程工作台与 AI Agent 技能包**（已全面脱敏、零专有模板依赖、纯 Python 3.10+ 便携运行）。

> 核心目标：以物理实证（3D 配合间隙、`-40°C` 脆性 `S1`、热光离焦、胶层收缩、宽角鬼影、激光安全）驱动高质量 FMEA 编写，打通 **`DFMEA → 五维噪声 P-图 → DVP&R → 样件 PFMEA（严重度 S 原值继承）→ 控制计划 → 补充 FMEA-MSR → 红蓝对抗 SQE 终审`** 全链路。

---

## 仓库结构

```text
optomech-fmea-workbench/
├── GEMINI.md                          # 工作区高质量 FMEA 六条内容宪章与五步开工流
├── pyproject.toml                     # Python >=3.10 依赖声明（openpyxl）
├── skill/                             # 可直接挂载至 Agent 的 optomech-dfmea 技能包
│   ├── SKILL.md                       # 主作业 SOP 与全套脚本速查索引
│   ├── references/
│   │   ├── aiag_vda_audit_and_pof.md  # IATF 16949 六大反模式、五维 P-图、ISO 10110 与 Telcordia GR-468 锚点
│   │   └── excel_template_hygiene.md  # 第五版原生 Excel AP 公式与 openpyxl 六大防损规范
│   ├── resources/
│   │   ├── foundation_dfmea_library.json        # 5 大光机标准模块（28 条参数化母版链 + 8 组解析模板）
│   │   ├── fmea_msr_mechatronics_library.json   # 8 条光-机-热-电-软补充 FMEA-MSR 监视响应链
│   │   └── optomech_pof_materials.json          # 光机金属/光学玻璃/无硅光学胶 PoF 参考物性库
│   └── scripts/                       # 11 个全量可执行工程脚本（均内置 --self-test）
├── examples/                          # 纯开源自动生成的全脱敏通用示例（DEMO-LLP-V1）
│   ├── DEMO-LLP-V1_DFMEA_5thEd.xlsx
│   ├── DEMO-LLP-V1_Downstream_PDiagram_DVPR_PFMEA_CP.xlsx
│   ├── DEMO-LLP-V1_FMEA_MSR.xlsx
│   ├── DEMO-LLP-V1_RedTeam_Audit_Report.md
│   └── DEMO-LLP-V1_step_report.json
└── tests/
    └── test_sanitization_and_suite.py # 零容忍敏感词扫描（含 XLSX 内部 XML）+ 全套脚本回归验收
```

---

## 快速开始（Quickstart）

```bash
pip install openpyxl
python tests/test_sanitization_and_suite.py
```

### 常用单脚本命令

| 阶段 | 工具脚本 | 核心作用 |
| :--- | :--- | :--- |
| **母版裁剪** | `skill/scripts/scaffold_from_base.py --list-modules` | 按模块裁剪生成 `≥70%~85%` 光机基础 DFMEA 骨架 |
| **开源出表** | `skill/scripts/build_generic_dfmea_xlsx.py` | 生成标准 28 列第五版 DFMEA 四页签 Excel（含原生 AP 公式） |
| **PoF 验算** | `skill/scripts/pof_optomech_calc.py self-test` | `-40°C` 玻璃 `S1`、胶层拉偏、氧化膜厚 WC/RSS、热弯曲四合一估算 |
| **2D 对账** | `skill/scripts/reconcile_2d_drawing.py --self-test` | 解析 2D `ISO 10110 / GB/T 1182` 公差并与 3D STEP 冲突对账 |
| **DRBFM 差分** | `skill/scripts/drbfm_step_diff.py --self-test examples/DEMO-LLP-V1_step_report.json` | 双版本 STEP 几何变化点识别与丰田 `GD³` 三问矩阵 |
| **四表联动** | `skill/scripts/cascade_dvpr_pfmea.py` | 自动派生 `五维噪声 P-图 / DVP&R / 样件 PFMEA (S原值继承) / 控制计划` |
| **机电软 MSR** | `skill/scripts/build_fmea_msr.py --self-test` | 生成 AIAG-VDA 补充 `FMEA-MSR` 工作簿（Table C3.4 1000 格校验） |
| **证据闭环** | `skill/scripts/close_evidence_receipt.py --self-test` | 校验真实磁盘报告 `SHA-256` 存证推进措施状态至 `完成` |
| **8D 反哺** | `skill/scripts/feedback_8d_to_base.py --self-test` | 8D 报告逆向诊断 `NEW_FM / O低估 / D低估` 生成母版补丁提案 |
| **质量门禁** | `skill/scripts/validate_dfmea_5th.py --self-test --scorecard` | 1000 格 AP 矩阵 + IATF 16949 语义防呆 + 100 分制成熟度评分卡 |
| **红蓝对抗** | `skill/scripts/redteam_iatf_audit.py --self-test` | 10 维第三方 SQE 挑刺审核 + 4 类漏洞注入对抗自检 |

---

## 挂载为 Agent 技能

将 `skill/` 目录整体复制为你的 Agent 技能目录（例如 `~/.gemini/config/skills/optomech-dfmea/` 或项目内 `.agents/skills/optomech-dfmea/`），即可在任意新项目中自动激活。
