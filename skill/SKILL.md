---
name: optomech-dfmea
description: >-
  光机与精密机电产品第五版 DFMEA / DFMA（DFM+DFA）编制与合规终审 SOP：覆盖从 STEP 三维模型实测配合间隙提取失效链、
  AIAG-VDA 第五版 S/O/D/AP 矩阵与质量隐患点 [QH] 闭环、八大光机 DFMA 典型设计隐患模式、跨职能蜂群（光学/结构/工艺/质控）
  零冲突协同契约，以及公司 Excel 模板原生公式联动与 openpyxl 防损校验。当任务涉及编写、审查或优化 DFMEA、FMEA、
  DFMA（可制造性/可装配性风险分析）时激活。
---

# 光机第五版 DFMEA / DFMA 编制与终审规范（`optomech-dfmea` v4.0）

> 本技能沉淀光机与精密组件第五版 DFMEA + DFMA + FMEA-MSR 全闭环实战方法论（v4.0，覆盖 `T0.1~T4.3` 全部 16 项能力与 10 套自动化脚本生态）。通用光机单位、敏感自由度、GB/T 公差链与脆性 `S1` 判据直接遵循 `optomech-creo-gbt-design` 技能，三维模型解析优先调用 `step-document-reader` 技能（若当前环境未安装，可回退使用 `cad-precheck-clean` 或技能内置 `scripts/` 解析工具），此处不重复基础表。

## 1. 标准五步作业流

### 步骤 1：从三维 STEP 实测提取物理配合真相（严禁脱离几何凭空编造）
1. 优先调用 `step-document-reader` 解析源 STEP（若当前环境未安装 `step-document-reader`，可回退使用 `cad-precheck-clean` 或技能内置 `scripts/` 解析工具；输出至 `outputs/<project>_step_parse`，**严禁改动源目录文件**）。
2. 提取装配父子树与全部零件世界坐标包围盒（注意：导出 `.glb` 节点坐标单位为 **米 `m`**，须 `× 1000` 换算为 **`mm`**），定位主光轴、空气间距（如 `BFL`、镜间腔、扩束腔、窗口内缩量）及相邻零件最小距离。
3. **重点排查 6 类 CAD 几何高危硬伤**（直接转化为 `AP=H` 核心条目）：
   - **零标称间隙光学孔**：玻璃外圆与金属内孔同尺寸（如 `φ6.00 vs φ6.00 mm`）且无避胶槽 → 低温 `-40°C` 冷浸 `ΔCTE` 挤压致第一主拉应力 `S1` 超限开裂。
   - **锁紧件局部干涉**：压环中心孔小于或逼近管帽焊环/玻封台阶（如 `φ3.50 vs φ3.55 mm`）。
   - **纯圆安装孔缺防呆止转**：如 `TO-56` 激光器座孔为纯圆孔无定位缺口凸台、双凸近似对称透镜无单侧防装反台面。
   - **内直角无退刀清根**：车削/铣削盲孔底无清根槽，刀尖圆角顶斜光学基准面。
   - **主动调芯厚胶隙单侧点胶**：单边 `>100 μm` 调芯间隙仅设单侧点胶孔（固化收缩+毛细力拉偏光轴）或深金属套筒遮挡 UV 光致阴影区假固化。
   - **极限电装/密封尾腔**：引脚末端轴向净空过小（如 `<3 mm`）叠加旋转拧入封盖易拧断玻封引脚；外圆间隙无 O 圈槽或侧壁工艺通孔缺封堵沉台。
4. **防幻觉标记**：STEP 未内嵌的材料牌号、激光波长、安全等级、工作/存储温区、胶水牌号及 2D 公差，在表内引用时**必须标注 `[需图纸/规格书复核]`**。

### 步骤 2：母版库裁剪复用（Foundation FMEA）、五维噪声 P-图与三级结构树编排
1. **优先从母版库裁剪起步（严禁每次从零重写）**：先查看并调用 [光机母版 DFMEA 库](resources/foundation_dfmea_library.json) 与 [母版裁剪脚手架](scripts/scaffold_from_base.py)（含 `MOD-SYS` 系统无热化与激光安全、`MOD-LD` TO 激光器热沉与尾腔电装、`MOD-BARREL` 准直整形镜托与双固化调芯、`MOD-WIN` 大跨度气密窗口、`MOD-HSG` 阳极氧化滑配与顾客对手件半运动学底座 5 大模块共 28 条参数化母版链 + 8 组解析模板，同步预置 `PFMEA` 严重度继承与 `DVP&R` 试验锚点），注入 STEP 实测参数一键生成 `≥70%~85%` 基础条目后，再补充本项目特有几何差异项：
   ```powershell
   python -I -B -X utf8 "skill\scripts\scaffold_from_base.py" --list-modules
   python -I -B -X utf8 "skill\scripts\scaffold_from_base.py" --modules MOD-SYS,MOD-LD,MOD-BARREL,MOD-WIN,MOD-HSG --set project_code=<代号> --set owner_optics=<姓名> --set owner_structure=<姓名> --set owner_process=<姓名> --out "outputs/<project>_base_scaffold.json"
   ```
2. **五维噪声因子 P-图覆盖**：核查制造波动 `N1`、时间老化/蠕变/挥发 `N2`、客户工况 `N3`、极限环境 `N4`、邻接系统交互 `N5` 五类噪声是否全部转化为具体 `FC`（详见 [审核避坑、光电 PoF 与四表联动手册](references/aiag_vda_audit_and_pof.md)）；若属改版项目（如 `v2 → v3`），启用 **DRBFM 变化点波及矩阵** 重点深挖改动界面。
2. **结构分析三列（列 A/B/C）**：按 `1.上一级元素（整机/总成/光路子系统）` → `2.聚焦元素（组件/核心零件/配合接口）` → `3.下一级元素（几何公差/材质ΔCTE/膜系/胶道/防呆特征）` 展开，确保 STEP 全部实体零件 + 子系统 + **顾客对手件接口（检查清单第 10 项，如整机安装支架与相机 Scheimpflug 焦平面）** 100% 覆盖。
3. **行序编排**：按“光子传播 + 热流传导 + 机械承载”物理流排序（系统光路级 → 光源/压环/封盖 → 准直/整形镜与镜托 → 核心热沉筒 → 出光窗口镜 → 主外壳与顾客整机接口），将光学、结构、工艺条目自然聚合在同一物理组件下。
4. **IATF 16949 语义防呆铁律**：
   - 功能描述须采用**“动词 + 工程对象 + 定量指标 + 工况边界”**，禁写“固定可靠/工作正常”等空话；
   - `FE` 必须体现对上一级/终端整机/法规的后果，**严禁简单复述 `FM`**；
   - `FC` 必须落脚在**设计特征缺陷**（几何防呆缺失、公差带未扣膜厚、胶水规范未限挥发、`ISO 10110` 光学图面未标 `0/ 1/ 2/ 3/ 5/` 公差），严禁写成“作业员漏点胶/装反”的 PFMEA 句式；
   - **`预防措施` 与 `探测措施` 严禁混写**：仿真、抽检、试验（对标 `Telcordia GR-468-CORE` / `IEC 60825-1`）只能放入 `探测措施`（并一对一映射至 `DVP&R`），绝不可冒充 `预防措施`；向下游传递 `PFMEA` 时**严重度 `S` 必须原值继承**。

### 步骤 3：八大光机 DFMA 必查失效链与定量解析校核
针对关键高风险项，调用受控参考物性库 [optomech_pof_materials.json](resources/optomech_pof_materials.json) 与参数化验算工具 [pof_optomech_calc.py](scripts/pof_optomech_calc.py)（支持 `brittle-s1` / `adhesive-shift` / `anodize-fit` / `thermal-bow` 一键计算），按“输入 → 关键假设`[含需复核]` → 公式/过程 → 结论与裕度”给出透明量级校核；改版项目可先用 [drbfm_step_diff.py](scripts/drbfm_step_diff.py) 对比双版本 STEP 解析报告生成丰田 `DRBFM` 变化点矩阵：
1. **热光无热化与离焦敏感度**：核算金属镜筒膨胀 + 光源波长温漂色散 + 玻璃 `dn/dT` 三分量叠加离焦 `Despace (μm)` 及工作距离线宽/光斑展宽率。
2. **高敏感光学自由度公差链**：如准直光束相对鲍威尔屋脊横向偏心 `Decenter (μm)`、柱面镜俯仰 `Tilt (mrad / ″)` 诱发 `Smile` 线弯曲，对比纯被动机械定心（WC/RSS）与在线主动对准残余公差链。
3. **低温 `-40°C` 冷浸脆性玻璃 `S1` 校核**：核算 `ΔL = L·Δα·|ΔT|`（尤其大长宽比窗口镜），验证扩槽预留低模量柔性胶层剪切应变 `γ` 并将最大第一主拉应力压降至 `SF = σ_allow / S1_max ≥ 1.5`（严禁用 Von Mises）。
4. **主动调芯厚胶层收缩拉偏与双固化**：对比单侧点胶 vs 周向 3/4 等分对称定量点胶 + 低收缩（`≤1.5%`）`UV+热` 双固化胶的固化后微位移（Post-cure Shift）与角漂移。
5. **短波激光光腔防挥发污染（Outgassing）**：光腔内部胶粘剂与导热界面材料（TIM）强制无硅低挥发规范（ASTM E595 `TML ≤ 1.0%, CVCM ≤ 0.10%`）+ 封盖前烘烤除气。
6. **表面处理双刃剑公差链**：阳极氧化/发黑同时影响辐射散热/消光与孔轴配合；计入单边膜厚（`5~25 μm`，约 50% 向外净增）用 WC + RSS 校核导热滑配（如成品控 `H7/g6`），防止过盈咬死刮屑。
7. **界面接触热阻（TCC）与非对称热弯曲**：管控热沉贴合面粗糙度/跳动与无硅 TIM 比压；采用“一圆销孔 + 一长圆滑移槽”半运动学安装释放异种金属对手件双金属热弯曲 `Tilt (mrad / ″)`。
8. **激光辐射安全与宽角鬼影**：最坏公差组合（如 `-3σ` 窄入射光斑）下按 `GB 7247.1 / IEC 60825-1` 标准孔径校核局部热点 AEL 裕度（`S=10`），侧壁调校通孔设沉台 + `OD ≥ 4` 遮光防尘盲塞；大扇角窗口镀宽入射角增透膜并设消光微齿。

### 步骤 4：第五版 S/O/D/AP 评级与措施闭环红线
1. **质量隐患点 `[QH]`（企业内部指导书 2.1 条）**：凡初始 `S > 8` 或 `S ∈ [5, 8] 且 O ∈ [4, 10]` 的条目，`筛选类型` 列必须包含 `[QH]`（安全法规项同步标 `[S]`，关键/重要/经验教训标 `[CC]`/`[SC]`/`[LL]`）。
2. **强制闭环范围**：所有初始 `AP = H`、`S > 8` 及 `AP = M` 的质量隐患点，必须成对制定**预防措施（几何防错/公差补偿/BOM禁令，降 `O`）**与**探测措施（设计冻结前 STOP/S1/Zemax 仿真 + 首件极限摸底，降 `D`）**。
3. **严重度客观不变（3.9.1 条）**：未改变物理架构消除危害源时，优化后必须保持 **`opt_S == S`**，严禁凭空调低严重度凑 `AP=L`。
4. **基线 `AP = L` 留空规则（3.19 条）**：保留合理数量的成熟受控基线项（初始 `AP=L`），其预防/探测措施填 `"无"`，**`责任人` 至 `优化后 AP` 栏严格留空**，并在 `备注` 写明评审无需进一步措施的理由。
5. **个人姓名责任制**：有措施行的 `责任人` 列**只能填具体工程师个人姓名**，严禁填部门、岗位或“团队”。初始编制尚未完成实物闭环时，`状态` 填 `"决定"`（或 `"开放"`），`完成日期` 留空，`证据` 列注明待归档报告/ECN 名称。

### 步骤 5：Excel 模板公式联动、防损写出与 `project-sync` 交付校验
1. 详细模板样式、原生第五版 AP 公式及 `openpyxl` 六大避坑细则见 [Excel 模板与公式防损指南](references/excel_template_hygiene.md)。
2. 生成 JSON 分册或最终 `.xlsx` 后，必须运行 [第五版 DFMEA 自动化校验器](scripts/validate_dfmea_5th.py)（`--scorecard` 输出 100 分制 IATF 16949 成熟度评分卡并在空数据、`Error > 0` 或得分 `< 90` 时返回非零退出码；仅展示不阻断请用 `--scorecard-advisory`）完成 1000 组 AP 矩阵、8 项工程红线、语义反模式及工作簿视图卫生核验，确认 `0 Error` 且成熟度得分 `≥ 90` 后再交付；随后按需运行 [四表联动派生引擎](scripts/cascade_dvpr_pfmea.py) 一键生成《五维噪声 P-图 / DVP&R / 样件 PFMEA（严重度 S 原值继承）/ 控制计划》下游联动包（非演示项目**必须**通过 `--cascade-map <项目映射.json>` 提供含 `noises` 与 DVP&R/PFMEA/CP 字段的显式映射；仅内置 `DEMO-LLP-V1` 演示数据可省略）：
   ```powershell
   python -I -B -X utf8 "skill\scripts\validate_dfmea_5th.py" --xlsx "<DFMEA交付件.xlsx>" --scorecard
   python -I -B -X utf8 "skill\scripts\cascade_dvpr_pfmea.py" --dfmea-xlsx "<DFMEA交付件.xlsx>" --cascade-map "<项目映射.json>" --out "<下游四表联动包.xlsx>" --archive "outputs/<project>\<下游四表联动包.xlsx>"
   ```
3. 若存在 `[需图纸/规格书复核]` 参数或处于 `"决定"` 待批状态的 ECN，按 `project-sync` 技能在 `.project/pending_updates.json` 登记 `G03（待复验）` 与 `G06（待批准）` 跟踪项。

---

## 2. 跨职能蜂群（`/swarm`）协同编排范式（仅在用户授权蜂群时启用）

当用户要求用蜂群编写 DFMEA 时，按以下 4 角色零冲突拓扑组织：
1. **主控先行固化单一事实源**：主控先完成 STEP 解析与模板探查，将全部零件精确世界坐标、配合间隙、第五版评分准则及 28 列 JSON schema 写入 `swarm_shared_spec.md`（`≤200` 行），供所有 Worker 单次 `read_file` 读取，杜绝重复解析与口径分裂。
2. **三专业作者物理隔离落盘**：按客户指定的个人责任人拆分独立 JSON 分册——光学专家（`optics-*`）、结构热固专家（`struct-*`）、工艺装调专家（`process-*`），在各自 brief 中明确条目边界防止跨分册重复。
3. **独立质控终审官（`qa-auditor`）静默守候**：`qa-auditor` 首轮先就绪校验脚本后静默休眠（不 `@` 打扰正在编写的专家）；三位专家各自落盘并自检通过后 `@qa-auditor`，最后齐备时触发全量 8 项红线联检、10 维红蓝对抗挑刺（`redteam_iatf_audit.py`）并产出 `DFMEA检查清单` 10 项核验结论，最终 `@coordinator` 汇总写出唯一 `.xlsx`。

---

## 3. v4.0 全闭环 10 脚本与 3 受控资源库速查索引（`T0.1~T4.3`）

> 全部脚本位于 `skill\scripts\`，均满足纯 Python 3.10+、`project_sync.py_info == 0` 且不原地覆盖源工程文件；受控库位于 `resources/`（[母版 DFMEA 库](resources/foundation_dfmea_library.json)、[受控物性白名单库](resources/optomech_pof_materials.json)、[机电软 FMEA-MSR 扩展库](resources/fmea_msr_mechatronics_library.json)）。

| # | 脚本文件 | 对应任务 | 核心职责与闭环位置 | 常用自检 / 调用入口（`python -I -B -X utf8 scripts/<脚本>`） |
|---|---|---|---|---|
| 1 | [validate_dfmea_5th.py](scripts/validate_dfmea_5th.py) | `T0.2` / `T0.3` | 第五版 1000 格 AP 矩阵逐格核验、8 项红线、IATF 16949 语义防呆与 100 分制门禁评分卡 | `--self-test` / `--xlsx "<DFMEA.xlsx>" --owners "A,B,C" --scorecard`（仅展示用 `--scorecard-advisory`） |
| 2 | [reconcile_2d_drawing.py](scripts/reconcile_2d_drawing.py) | `T1.1` | 3D STEP + 2D 图纸/规格书公差自动对账（`ISO 10110 0/~5/`、`GB/T 1182/1800`、`[需复核]` 消解与冲突预警） | `--self-test`（独立安装时须传 `--dfmea-xlsx` 与 `--step-report`） / `--dfmea-xlsx "<DFMEA.xlsx>" --step-report "<report.json>" --spec-text "<spec.txt>"` |
| 3 | [drbfm_step_diff.py](scripts/drbfm_step_diff.py) | `T1.4` | 丰田 `DRBFM` 双版本 STEP 几何差分（体积/面数/特征直径变化点与 GD3 审查清单） | `--self-test "<report.json>"` / `--old-report "<old.json>" --new-report "<new.json>"` |
| 4 | [cascade_dvpr_pfmea.py](scripts/cascade_dvpr_pfmea.py) | `T1.3` / `T2.1` / `T2.3` / `T2.4` | 四表一键级联生成（五维噪声 P-图、`Telcordia/IEC` DVP&R、严重度 `S` 原值继承 PFMEA、特殊特性与控制计划） | `--dfmea-xlsx "<DFMEA.xlsx>" [--cascade-map "<map.json>"] --out "<下游四表联动包.xlsx>" --archive "<归档副本.xlsx>"` |
| 5 | [close_evidence_receipt.py](scripts/close_evidence_receipt.py) | `T2.2` | CAE 仿真与首件摸底报告回执闭环（SHA-256 存证、`决定→完成`、`opt_S` 不变、动态重算 `D/AP` 并同步 `.project/pending_updates.json`） | `--self-test`（独立安装时须传 `--dfmea-xlsx` 与 `--evidence-file`） / `--dfmea-xlsx "<DFMEA.xlsx>" --row-id "<ID>" --evidence-file "<报告>" --evidence-doc "<编号>" --close-date "<YYYY-MM-DD>" --new-o <O> --new-d <D> --out "<新副本.xlsx>"` |
| 6 | [pof_optomech_calc.py](scripts/pof_optomech_calc.py) | `T1.2` / `T3.1` | 失效物理四合一参数化验算（低温 `-40°C` 脆性 `S1`、胶层收缩偏心、阳极氧化 WC/RSS 配合、双金属热弯曲） | `self-test` / `{brittle-s1,adhesive-shift,anodize-fit,thermal-bow}` |
| 7 | [build_fmea_msr.py](scripts/build_fmea_msr.py) | `T3.2` | 光-机-热-电-软一体化 `FMEA-MSR`（AIAG-VDA Table C3.4 `S×F×M` 1000 格原生公式 + `FTTI`/安全状态看板） | `--self-test` / `--out "<FMEA-MSR.xlsx>" --archive "<归档副本.xlsx>"` |
| 8 | [scaffold_from_base.py](scripts/scaffold_from_base.py) | `T4.1` | 五大光机标准模块母版 DFMEA 裁剪脚手架（一键注入项目参数复用 `≥70%~85%` 条目并双场景验证） | `--verify-library` / `--modules MOD-SYS,MOD-LD,... [--out "<scaffold.json>"]` |
| 9 | [feedback_8d_to_base.py](scripts/feedback_8d_to_base.py) | `T4.2` | 试产不良与售后 `8D` 客诉逆向校准母版库（自动诊断 `O/D` 低估或漏项并生成受控 `[LL]` 升级提案，零原地修改母版库） | `--self-test` / `--input-8d "<8d.json>" --out-json "<proposals.json>" --out-md "<proposals.md>"` |
| 10 | [redteam_iatf_audit.py](scripts/redteam_iatf_audit.py) | `T4.3` | 10 维红蓝对抗式第三方 IATF 16949 / 客户 SQE 挑刺审核引擎（含 4 类漏洞对抗注入与草稿/冻结双轨门禁） | `--self-test` / `--dfmea-xlsx "<DFMEA.xlsx>" --cascade-xlsx "<下游联动包.xlsx>" --out-md "<audit.md>"` |
