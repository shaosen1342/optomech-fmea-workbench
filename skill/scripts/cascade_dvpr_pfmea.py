#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Downstream 4-Table IATF 16949 Cascade Generator (P-Diagram + DVP&R + Prototype PFMEA + Control Plan).

Reads a validated 5th-Ed DFMEA workbook (.xlsx) and generates a 4-sheet companion Excel deliverable:
1. 五维噪声P图(P-Diagram)   : Closes T1.3 (N1..N5 100% mapped to DFMEA Failure Causes).
2. DVP&R设计验证计划        : Closes T2.1 (1-to-1 Telcordia GR-468 / IEC 60825-1 / FEA verification plan).
3. 样件PFMEA级联输入        : Closes T2.3 (Strict Severity Inheritance PFMEA.S == DFMEA.S + native 5th-Ed AP).
4. 特殊特性与控制计划(CP)   : Closes T2.4 (Product->Process Special Characteristics + Station Poka-Yoke Control Plan).
"""

from __future__ import annotations

import argparse
import hashlib
import json
import math
import os
import re
import shutil
import sys
import tempfile
from pathlib import Path
from typing import Any, Dict, List, Tuple

import openpyxl
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

SKILL_ROOT = Path(__file__).resolve().parent.parent
LIB_PATH = SKILL_ROOT / "resources" / "foundation_dfmea_library.json"
sys.path.insert(0, str(Path(__file__).resolve().parent))
import validate_dfmea_5th as val5  # noqa: E402

# Enriched process/DVP&R/noise mapping by canonical row_id prefix or exact ID
ROW_CASCADE_MAP: Dict[str, Dict[str, Any]] = {
    "OPT-01": {
        "noises": ["N3", "N4"], "dvpr_std": "Telcordia GR-468 TC / STOP热光仿真",
        "sample": "n=5台 [需复核]", "accept": "全温区线宽漂移率≤15%，热离焦|Despace X|≤±4.0 μm [需复核]",
        "op_step": "OP50 主动调焦与温偏锁固", "proc_fm": "常温调焦未按中心工作结温预偏置，热稳态离焦",
        "proc_fc": "调焦工装目标焦面偏置参数设定错误或未锁定", "proc_char": "预偏置焦距补偿量(μm) / 玻璃牌号防混料扫码",
        "proc_pc": "MES锁定预偏置配方+光学玻璃批次条码防错", "proc_dc": "在线准直度仪100%首末件抽核",
        "po": 3, "pd": 3, "lock_mode": "本工位防错锁定(2.3条)", "cp_freq": "首件5pcs + 100%自动判别",
        "reaction": "MES锁机报警，隔离复检并核对玻璃批次与偏置参数",
    },
    "OPT-02": {
        "noises": ["N1", "N3"], "dvpr_std": "GB 7247.1 / IEC 60825-1 激光安全认证",
        "sample": "n=3台+第三方认证 [需复核]", "accept": "100mm处φ7.0mm孔径全扇角局部峰值低于目标AEL且裕度≥30%；侧孔OD≥4零漏光",
        "op_step": "OP80 激光安全功率标定与暗室漏光终检", "proc_fm": "出光热点峰值超安全等级AEL限值或壳体漏射激光",
        "proc_fc": "驱动APC光功率钳位标定超上限或侧壁盲塞漏装", "proc_char": "最大驱动电流钳位(mA) / φ7mm扫描热点功率(mW) / 漏光OD≥4",
        "proc_pc": "自动标定台硬件功率上限硬锁+视觉复核封孔盲塞", "proc_dc": "100%φ7.0mm孔径全线扫描+暗室光敏漏光联锁检测",
        "po": 2, "pd": 2, "lock_mode": "本工位防错锁定(2.3条)", "cp_freq": "100%全检（强制安全项[S]）",
        "reaction": "立即停机隔离红牌锁定，禁止流入下工序并启动安全异常升级",
    },
    "OPT-03": {
        "noises": ["N1", "N5"], "dvpr_std": "Zemax非序列杂散光 + 16-bit HDR 20×过曝扫描",
        "sample": "n=5台 [需复核]", "accept": "主线±5mm旁瓣/鬼影副线峰值照度比≤-30 dB (≤0.1%) [需复核]",
        "op_step": "OP10 光学镀膜与壳体消光来料IQC", "proc_fm": "宽角增透膜大角度反射率超标或腔体黑阳极发亮致鬼影",
        "proc_fc": "镀膜炉次未按0°~48°宽角工艺执行或阳极消光喷砂粗糙度不足", "proc_char": "AOI=45°反射率R_avg≤0.5% / 内腔黑度与消光齿形",
        "proc_pc": "供应商随批附0°/45°分光光度计实测曲线", "proc_dc": "IQC抽检分光曲线+首件HDR 20×过曝副线抽检",
        "po": 3, "pd": 3, "lock_mode": "下工位识别锁定(2.4条)", "cp_freq": "每镀膜炉次5片 + 首件HDR测试",
        "reaction": "整炉次镀膜隔离退货，启动供应商8D改善",
    },
    "OPT-04": {
        "noises": ["N1"], "dvpr_std": "Zemax POP衍射仿真 + 来料远场发散角抽检",
        "sample": "每批n=10颗 [需复核]", "accept": "单档1/e²发散角波动≤±7%，芯片偏心≤±30μm，衍射旁瓣<-25 dB [需复核]",
        "op_step": "OP10 TO-56 LD光电与发散角IQC分档", "proc_fm": "不同发散角档位LD混料装入鲍威尔模组致能量失衡",
        "proc_fc": "来料未按发散角Binning扫码隔离发放", "proc_char": "快慢轴1/e²远场发散角分档码 / 管帽窗口通径",
        "proc_pc": "采购协议分档条码包装+MES发料防混料校验", "proc_dc": "来料远场光束分析仪抽检1/e²发散角与横模形态",
        "po": 3, "pd": 3, "lock_mode": "本工位防错锁定(2.3条)", "cp_freq": "每来料批次AQL抽检+100%扫码核对",
        "reaction": "冻结混料批次，重测分档后按Bin重新配对发料",
    },
    "STR-01": {
        "noises": ["N2", "N3", "N4"], "dvpr_std": "三维热仿真(含TCC) + T3Ster瞬态热阻摸底",
        "sample": "n=5台 [需复核]", "accept": "最高环温下LD结温裕度≥15 K，界面热阻≤2.5 K/W [需复核]",
        "op_step": "OP30 TO-56 LD热沉涂覆TIM与底座装配", "proc_fm": "底座热沉界面TIM漏涂、气泡或涂覆过厚致热阻飙升",
        "proc_fc": "手工涂脂不均或散热筒盲孔底面脏污/划伤", "proc_char": "无硅TIM定量点涂量(mg) / 盲孔底面Ra≤0.8μm",
        "proc_pc": "精密点胶阀定量点涂+防尘清洁+孔底粗糙度IQC检验", "proc_dc": "涂覆视觉AOI覆盖率检查+老化温升抽检",
        "po": 3, "pd": 3, "lock_mode": "本工位防错锁定(2.3条)", "cp_freq": "100%视觉复核TIM覆盖+每批3台热阻抽检",
        "reaction": "擦除重涂并清洁界面，异常连发3件停线校准点胶阀",
    },
    "STR-02": {
        "noises": ["N1"], "dvpr_std": "DMU公差干涉审查 + 首件盲装防错与跟转验证",
        "sample": "n=10套 [需复核]", "accept": "防呆凸台100%阻断错装，锁紧前后滚转角跟转量≤3.0 mrad (618.8″)",
        "op_step": "OP30 TO-56 LD防呆定向装入散热筒", "proc_fm": "LD未完全落入防呆定位凸台缺口而斜卡或压紧跟转",
        "proc_fc": "防呆凸台毛刺超差或未做落座高度检测即锁紧压环", "proc_char": "防呆凸台尺寸与高度 / LD底座落座深度(mm)",
        "proc_pc": "CNC防呆凸台几何Poka-Yoke+压装位移/高度传感器防错", "proc_dc": "落座高度100%自动判别+影像仪首件验证滚转角",
        "po": 2, "pd": 2, "lock_mode": "本工位防错锁定(2.3条)", "cp_freq": "100%落座高度防错+首件5pcs影像复核",
        "reaction": "治具报警退料检查凸台毛刺，禁止强行拧入压环",
    },
    "PRC-02": {
        "noises": ["N2", "N3"], "dvpr_std": "Telcordia GR-468 HTOL (+60°C满功率500h) + XPS窗片分析",
        "sample": "n=6台 [需复核]", "accept": "500h连续点亮功率衰减≤5%，LD φ1.20mm窗片零碳硅沉积 [需复核]",
        "op_step": "OP65 封盖前腔体真空/氮气烘烤除气", "proc_fm": "光腔混用含硅辅料或封盖前未充分除气，致短波光致发黑",
        "proc_fc": "车间辅助胶/擦拭剂未隔离含硅物，或除气烘箱温时未达标", "proc_char": "全BOM无硅认证(TML≤1%/CVCM≤0.1%) / 烘烤温度时间",
        "proc_pc": "产线无硅区物理管控+MES强制校验烘烤除气曲线达标放行", "proc_dc": "来料胶水COA批检+周期性高温满功率加速点亮抽检",
        "po": 2, "pd": 3, "lock_mode": "本工位防错锁定(2.3条)", "cp_freq": "每批胶水COA核验+100%烘烤曲线MES追溯",
        "reaction": "未达除气曲线产品系统禁流至封盖工位，返工补烘",
    },
    "STR-09": {
        "noises": ["N1"], "dvpr_std": "TO-56 MMC包络DMU零干涉校核 + 40×显微镜检验",
        "sample": "n=10套 [需复核]", "accept": "压环内孔φ4.70(+0.10/0)mm全检合格，焊环与玻封区100%零接触痕迹",
        "op_step": "OP35 LD压环定扭锁付", "proc_fm": "压环内孔超差或偏斜锁紧擦伤TO-56管帽焊环/玻封",
        "proc_fc": "压环机加漏扩孔或定扭扳手扭矩漂移", "proc_char": "压环中心通孔φ4.70(+0.10/0)mm / 锁付扭矩(N·m)",
        "proc_pc": "压环内孔通止规100%全检+智能电批扭矩/圈数双控防错", "proc_dc": "40×体视显微镜抽检玻封与焊环无擦伤",
        "po": 2, "pd": 2, "lock_mode": "本工位防错锁定(2.3条)", "cp_freq": "内孔100%通止规+锁付100%扭矩圈数监控",
        "reaction": "电批NG自动锁机，报废疑似压伤LD并排查压环批号",
    },
    "STR-10": {
        "noises": ["N4"], "dvpr_std": "无损压差气密检漏 + 10次湿热/低温呼吸循环",
        "sample": "n=6台 [需复核]", "accept": "压差泄漏率达IP67等效限值，呼吸循环后内腔镜面零结露 [需复核]",
        "op_step": "OP70 尾部封盖O圈装入与压装密封", "proc_fm": "O型圈漏装、切伤或端面密封胶不连续致尾部进水汽",
        "proc_fc": "装盖导向倒角不足刮伤O圈，或胶槽注胶量不足", "proc_char": "O圈压缩率(18%~25%) / 压差泄漏率(Pa/s)",
        "proc_pc": "工装防漏装O圈视觉确认+导向套保护压装", "proc_dc": "100%整机无损压差气密检漏自动分选",
        "po": 2, "pd": 3, "lock_mode": "本工位防错锁定(2.3条)", "cp_freq": "100%压差气密终检+每季湿热呼吸抽检",
        "reaction": "气密NG品自动流向不合格区，水检定位漏点分析O圈/胶槽",
    },
    "PRC-06": {
        "noises": ["N3", "N4"], "dvpr_std": "线缆20N静拉力/扭转疲劳 + DC 100V耐压 + ESD(HBM/CDM)与壳体接地连续性(联动MSR-03) + 氦检/X-Ray",
        "sample": "n=5台 [需复核]", "accept": "20N拉力1min无移位，DC 100V绝缘电阻≥100MΩ，壳体接地阻抗≤0.1Ω且通过ESD(HBM/CDM)摸底，TO玻封零裂纹 [需复核]",
        "op_step": "OP70 LD引脚焊接绝缘、ESD接地与直推封盖柔性灌封", "proc_fm": "焊点过高碰壳短路、装盖拉扭拽裂TO-56玻封或ESD(HBM/CDM)静电损伤/壳体接地断路",
        "proc_fc": "手工剪脚/套热缩管不规范、灌封胶未包覆应力消除段，或ESD防静电管控与外壳免氧化接地搭接漏控", "proc_char": "引脚留长与焊点高度(mm) / 灌封胶深 / DC 100V绝缘 / 壳体接地阻抗(≤0.1Ω)与ESD(HBM/CDM)防护(联动MSR-03)",
        "proc_pc": "定长剪脚治具+聚酰亚胺绝缘垫片+非旋转直推压盖防扭工装+EPA防静电监控与壳体导电接地搭接防错(联动FMEA-MSR MSR-03)", "proc_dc": "100%尾腔耐压/导通与壳体接地连续性自动测试+每班EPA/ESD点检+X-Ray首件焊点及ESD(HBM/CDM)摸底抽核",
        "po": 2, "pd": 3, "lock_mode": "本工位防错锁定(2.3条)", "cp_freq": "100%耐压绝缘与接地连续性测试+每班EPA/ESD点检+首件X-Ray与拉力抽检",
        "reaction": "绝缘/接地NG或ESD监控报警立即拦截，排查热缩管、PI垫片、接地搭接点及EPA防静电接地状态",
    },
    "OPT-05": {
        "noises": ["N1"], "dvpr_std": "Zemax全景深仿真 + 激光干涉仪面形/焦距IQC",
        "sample": "每批n=5片 [需复核]", "accept": "EFL公差≤±1.0%，非球面PV≤0.25μm，调焦净空≥1.42mm [需复核]",
        "op_step": "OP50 准直透镜轴向调焦(X向BFL)", "proc_fm": "轴向调焦超程撞击LD φ1.20mm出光窗或未达最佳准直",
        "proc_fc": "调焦台缺少行程硬限位或来料透镜焦距超差", "proc_char": "透镜EFL(±1.0%) / 调焦轴向行程窗ΔX∈[-0.30,+0.30]mm",
        "proc_pc": "调焦台配置±0.35mm机械硬限位+来料焦距干涉仪抽检", "proc_dc": "在线波前/发散角仪100%判别准直发散角合格放行",
        "po": 2, "pd": 3, "lock_mode": "本工位防错锁定(2.3条)", "cp_freq": "来料每批5片焦距抽检+100%在线准直测试",
        "reaction": "触发硬限位报警立即退轴检查LD封装高度与透镜批次",
    },
    "STR-03": {
        "noises": ["N1", "N4"], "dvpr_std": "ANSYS -40°C/+85°C 玻璃S1校核 + 50次快速温变摸底",
        "sample": "n=6套 [需复核]", "accept": "-40°C冷浸S1安全系数SF≥1.5，面形PV≤λ/6，温变后零开裂 [需复核]",
        "op_step": "OP40 准直透镜装入镜托3点柔性点胶", "proc_fm": "镜托孔径偏小或满圈过量点胶致低温-40°C挤裂透镜",
        "proc_fc": "孔径超差或手工点胶过量形成全周刚性环箍", "proc_char": "镜托孔φ6.06 H7 / 3点120°均布点胶量(mg)",
        "proc_pc": "扩孔φ6.06+避胶槽设计+自动三点定量点胶程序锁参", "proc_dc": "镜托孔100%塞规检+点胶后AOI检验胶点对称与避胶槽无溢胶",
        "po": 2, "pd": 3, "lock_mode": "本工位防错锁定(2.3条)", "cp_freq": "孔径100%通止规+100%点胶AOI+每批温循抽检",
        "reaction": "胶量超限或溢胶即时剔除清洗，复校点胶针阀气压",
    },
    "PRC-04": {
        "noises": ["N1"], "dvpr_std": "Zemax装反光斑判据 + 固胶前自动光斑Go/No-Go验证",
        "sample": "n=10套 [需复核]", "accept": "防装反止口物理阻断100%有效，固胶前光斑自动判别误放率0%",
        "op_step": "OP40 准直透镜取放定姿入托", "proc_fm": "准直透镜正反面装反引入严重球差，线宽倍增",
        "proc_fc": "吸塑盘来料倒置且未做止口高出限位检查", "proc_char": "单侧防装反台面方向 / 固胶前准直光斑直径(mm)",
        "proc_pc": "非对称止口台阶物理防装反(装反高出≥0.40mm)+单向供料盘", "proc_dc": "点胶固化前100%准直光斑直径Go/No-Go自动拦截",
        "po": 2, "pd": 2, "lock_mode": "本工位防错锁定(2.3条)", "cp_freq": "100%固胶前光斑自动防错判定",
        "reaction": "光斑NG禁止点胶，直接翻转纠偏避免连带报废鲍威尔棱镜",
    },
    "OPT-06": {
        "noises": ["N1"], "dvpr_std": "Zemax斜率波纹仿真 + 轮廓仪屋脊Slope Error抽检",
        "sample": "每批n=5颗 [需复核]", "accept": "屋脊局部斜率误差≤±0.35 mrad(±72″)，标准源线均匀度≥80% [需复核]",
        "op_step": "OP10 鲍威尔棱镜来料IQC光学全检", "proc_fm": "屋脊圆角/斜率波纹超差不良品混入产线致线均匀度NG",
        "proc_fc": "未用标准准直参考光源验证来料均匀度即上线", "proc_char": "屋脊K/R公差(±2%) / Slope Error(≤±0.35mrad) / 线均匀度",
        "proc_pc": "供应商100%约定束腰直径实测放行并附均匀度曲线", "proc_dc": "IQC标准准直参考光路工装复检均匀度+轮廓仪抽检斜率",
        "po": 2, "pd": 3, "lock_mode": "下工位识别锁定(2.4条)", "cp_freq": "供应商100%测+来料AQL抽检复核",
        "reaction": "抽检不合格加严至100%全检并退回不合格批次",
    },
    "OPT-07": {
        "noises": ["N1", "N2", "N4"], "dvpr_std": "Zemax双阶段蒙特卡洛(1000次) + 线阵CMOS对称度闭环",
        "sample": "n=10台 [需复核]", "accept": "左右15%视场积分照度不对称度≤8%，蒙特卡洛Cpk≥1.33 [需复核]",
        "op_step": "OP50 镜托横向微调对准鲍威尔屋脊(Decenter Z)", "proc_fm": "准直光束偏离鲍威尔屋脊超过±15μm，激光线首尾照度极度不均",
        "proc_fc": "微调台步进粗糙、未闭环监控照度对称度或固化偏移超±4.5μm", "proc_char": "微调步进≤1.0μm / 在线左右照度对称度≤8% / 棱镜中心偏≤±5μm",
        "proc_pc": "高精度压电/伺服微调台+软件自动寻优闭环锁定对称度极值", "proc_dc": "在线线阵CMOS 100%自动采集左右端15%照度对称度放行",
        "po": 2, "pd": 2, "lock_mode": "本工位防错锁定(2.3条)", "cp_freq": "100%在线闭环寻优+固化后复测对称度",
        "reaction": "对称度>8%系统禁发UV固化指令，自动二次寻优或报警报废",
    },
    "PRC-03": {
        "noises": ["N1"], "dvpr_std": "三视场CCD在线闭环调校台 + Gage R&R(<10%)验证",
        "sample": "n=10台×3人 [需复核]", "accept": "Roll θ_X闭环锁固≤±1.50 mrad(±309.4″)，测角GR&R<10%",
        "op_step": "OP50 鲍威尔棱镜绕光轴滚转共面闭环旋调(Roll θ_X)", "proc_fm": "鲍威尔屋脊与柱面镜母线滚转角超差，两端线宽呈蝴蝶结发散",
        "proc_fc": "镜托尾端打滑松夹回弹，或仅测中心单点未监控首尾三视场", "proc_char": "线倾角|Roll θ_X|≤1.50 mrad(309.4″) / 首中尾三点线宽差",
        "proc_pc": "镜托尾端防滑扁位夹爪+首中尾三视场CCD联合自动闭环", "proc_dc": "100%在线三视场线宽与倾角自动判别(分辨率≤0.10mrad/20.6″)",
        "po": 2, "pd": 2, "lock_mode": "本工位防错锁定(2.3条)", "cp_freq": "100%在线三视场闭环+每班首件标准片校验",
        "reaction": "松夹后倾角漂移超限自动标记NG并核查夹爪回弹间隙",
    },
    "STR-04": {
        "noises": ["N2", "N4"], "dvpr_std": "ANSYS鲍威尔-40°C S1与STOP耦合 + 24h冷浸摸底",
        "sample": "n=6套 [需复核]", "accept": "-40°C冷浸S1安全系数SF≥1.5，冷浸前后均匀度变化≤3% [需复核]",
        "op_step": "OP40 鲍威尔棱镜装入镜托分段环带点胶", "proc_fm": "棱镜5.50mm长柱面满胶箍死，低温-40°C脆裂或屋脊面形畸变",
        "proc_fc": "点胶过量流入中部减应力槽或误用高模量刚性胶", "proc_char": "前端孔φ6.06~6.08mm / 3点对称柔性点胶量与位置",
        "proc_pc": "前后窄环带+中部沉槽防满胶+自动定量点胶防错", "proc_dc": "点胶后体视AOI检验胶点位置+批抽-40°C冷浸复测均匀度",
        "po": 2, "pd": 3, "lock_mode": "本工位防错锁定(2.3条)", "cp_freq": "100%点胶AOI+每季可靠性冷浸抽检",
        "reaction": "胶液溢入非球面屋脊立即报废隔离，核查点胶针头定位",
    },
    "STR-06": {
        "noises": ["N1"], "dvpr_std": "首件CMM同轴度全检 + 轮廓仪孔底清根槽检验",
        "sample": "首件10pcs+批抽 [需复核]", "accept": "双端光学孔同轴度≤φ0.010 mm(10μm)，清根槽0.40×0.25mm合格",
        "op_step": "OP20 透镜鲍威尔托走心机精密车削", "proc_fm": "双端φ6.06mm孔不同轴或孔底清根不到位顶斜镜片",
        "proc_fc": "二次掉头装夹偏心或车刀刀尖磨损致R角超标", "proc_char": "双孔同轴度≤10μm / 端面跳动≤8μm / 清根槽尺寸",
        "proc_pc": "工艺强制一次装夹/高精度软爪同基准精镗+刀具寿命计数换刀", "proc_dc": "首件100% CMM同轴度+轮廓仪清根形貌SPC巡检",
        "po": 2, "pd": 3, "lock_mode": "下工位识别锁定(2.4条)", "cp_freq": "换刀首件全检 + 每50件CMM抽检SPC",
        "reaction": "同轴度超CPK预警线立即停机换刀并追溯上一次合格点以来批次",
    },
    "PRC-01": {
        "noises": ["N1", "N2", "N4"], "dvpr_std": "固化拉偏CPK摸底 + 盲区FTIR转化率(≥95%) + -40~+85°C推力测试",
        "sample": "n=10台 [需复核]", "accept": "固化后横向拉偏≤1.50μm、角漂移≤0.19mrad(38.8″)，盲区转化率≥95%",
        "op_step": "OP50 镜托-散热筒225μm间隙周向对称双固化点胶", "proc_fm": "单侧胶量失衡拉偏光轴或金属深孔阴影区UV假固化脱胶",
        "proc_fc": "多阀出胶量不一致、未执行环形同步UV照射或漏进热固化炉", "proc_char": "3/4阀单点胶重一致性(±10%) / 环形UV辐照能 / 热固化温时曲线",
        "proc_pc": "多阀同步定量点胶+多光纤环形UV同步预固+MES强制过热固化炉防漏", "proc_dc": "固化前后100%在线光斑漂移复测+每班UV能量计点检+周期FTIR剖切",
        "po": 2, "pd": 3, "lock_mode": "本工位防错锁定(2.3条)", "cp_freq": "100%固化后光学复测+每班点胶称重与UV能量点检",
        "reaction": "单阀称重超±10%或固化漂移>3μm自动报警停机，复校阀体与光纤衰减",
    },
    "STR-07": {
        "noises": ["N1"], "dvpr_std": "氧化膜厚WC/RSS公差链 + 氧化后成品塞环规通止检",
        "sample": "首件10套+批检 [需复核]", "accept": "成品等效φ11 H7/g6零过盈(WC≥+1μm)，单边氧化膜厚8~14μm",
        "op_step": "OP20 外壳与散热筒阳极氧化与成品分选", "proc_fm": "阳极氧化膜偏厚致φ11孔轴过盈卡死刮落铝屑污染光路",
        "proc_fc": "机加未按预补偿尺寸加工或氧化槽液温度/时间漂移", "proc_char": "氧化单边总膜厚(8~14μm) / 氧化后成品φ11 H7/g6尺寸",
        "proc_pc": "图纸冻结预补偿机加尺寸+氧化膜厚8~14μm窗口管控", "proc_dc": "氧化后100%成品塞规/环规通止检验+涡流测厚仪抽检",
        "po": 2, "pd": 3, "lock_mode": "下工位识别锁定(2.4条)", "cp_freq": "100%氧化后成品通止规全检+每槽5pcs测厚",
        "reaction": "通规不过严禁强压装配，整槽隔离评审褪膜或返工",
    },
    "STR-08": {
        "noises": ["N3", "N4"], "dvpr_std": "三轴随机振动(10~500Hz) + 冲击前后自准直仪复测",
        "sample": "n=5台 [需复核]", "accept": "振动冲击前后光束滚转角变化|ΔRoll θ_X|≤0.10 mrad (20.6″)",
        "op_step": "OP55 散热筒锥端紧定螺钉防松锁固", "proc_fm": "紧定螺钉未落入防转锥坑或无硅低挥发导热脂污染螺纹导致振动松脱",
        "proc_fc": "锁紧角度偏位或未按隔油槽分区涂胶", "proc_char": "锥端螺钉对正锥坑扭矩(N·m) / 螺纹防松胶点涂",
        "proc_pc": "90°防转锥坑+环形隔油槽物理隔离+电批扭矩/深度监控", "proc_dc": "锁紧扭矩与打紧深度100%记录+每季三轴振动抽检",
        "po": 2, "pd": 3, "lock_mode": "本工位防错锁定(2.3条)", "cp_freq": "100%电批扭矩深度监控+画防松漆标线目视确认",
        "reaction": "深度异常提示未入锥坑，退钉重新对位后复紧",
    },
    "OPT-08": {
        "noises": ["N1"], "dvpr_std": "Zemax非近轴Smile追迹 + 3工作距离9点直线度扫描",
        "sample": "n=5台 [需复核]", "accept": "柱面镜综合|Tilt Y/Z|≤±1.5 mrad(±309″)，全线Smile矢高≤±25μm [需复核]",
        "op_step": "OP60 柱面镜贴紧基准面装调", "proc_fm": "柱面镜底部单边垫胶翘曲致俯仰Tilt超差、激光线呈弧形弯曲",
        "proc_fc": "压合治具偏心施压或底面残留胶滴顶起柱面镜", "proc_char": "窗口基准面垂直度 / 装后激光线全长直线度Smile(μm)",
        "proc_pc": "3点基准微凸台定位+等压柔性压块治具贴合基准面", "proc_dc": "终检100%三工作距离激光线直线度(Smile)与9点线宽扫描",
        "po": 2, "pd": 3, "lock_mode": "下工位识别锁定(2.4条)", "cp_freq": "100%光学终检直线度与线宽自动判别",
        "reaction": "直线度NG隔离分析柱面镜姿态与底面胶滴，禁止放行",
    },
    "STR-05": {
        "noises": ["N4"], "dvpr_std": "ANSYS 23mm柱面镜-40°C S1仿真 + 48h冷浸与50次热冲击",
        "sample": "n=6台 [需复核]", "accept": "-40°C冷浸玻璃S1≤4.0 MPa(SF≥3.75)，弯曲变化≤0.08mrad(16.5″)",
        "op_step": "OP60 柱面镜单边250μm柔性缓冲胶灌注", "proc_fm": "槽宽间隙不足或误用硬质环氧胶致低温-40°C柱面镜炸裂",
        "proc_fc": "外壳槽宽机加偏小或错领高模量结构胶", "proc_char": "槽口尺寸23.50×4.50(+0.05/0)mm / 低模量无硅胶(Tg≤-60°C)",
        "proc_pc": "MES胶水条码防错+槽宽治具定位保证四周均布250μm缓冲层", "proc_dc": "外壳槽宽IQC全检+批抽-40°C 48h冷浸复测直线度与外观",
        "po": 2, "pd": 3, "lock_mode": "本工位防错锁定(2.3条)", "cp_freq": "槽宽100%检具通止+100%胶水扫码防错",
        "reaction": "扫码错误锁定点胶机禁启动；槽宽NG外壳直接隔离退供应商",
    },
    "PRC-05": {
        "noises": ["N1", "N4"], "dvpr_std": "零溢胶DOE窗口验证 + 100%无损压差气密(IP67) + 湿热抗结露",
        "sample": "n=10台 [需复核]", "accept": "通光面0溢胶污染，压差泄漏率满足IP67等效限值，冷面零结露 [需复核]",
        "op_step": "OP60 柱面镜环形储胶槽自动连续闭环点胶", "proc_fm": "点胶过量翻越挡胶台阶污染通光面，或搭接断胶致微针孔漏气",
        "proc_fc": "自动点胶轨迹气压波动、起终点搭接不良或储胶槽脏污", "proc_char": "连续闭环胶道宽度/高度(mm) / 整机压差气密泄漏率",
        "proc_pc": "环形储胶槽+0.30mm挡胶止口+视觉定位自动闭环点胶机", "proc_dc": "100%通光区AOI零溢胶检查+100%无损压差气密检漏",
        "po": 2, "pd": 3, "lock_mode": "本工位防错锁定(2.3条)", "cp_freq": "100% AOI视觉+100%无损压差检漏",
        "reaction": "AOI溢胶或气密NG自动剔除，核查点胶针头磨损与气压稳定性",
    },
    "PRC-07": {
        "noises": ["N4"], "dvpr_std": "IP6X防尘箱8h + 压差气密联动 + 暗室漏光巡检",
        "sample": "n=5台 [需复核]", "accept": "IP6X 8h内腔零进尘，压差气密达标，暗室全向零漏光",
        "op_step": "OP75 外壳侧壁工艺通孔盲塞压入与双封口胶", "proc_fm": "侧壁调校孔漏装盲塞或封口胶脱附致粉尘水汽侵入鲍威尔屋脊",
        "proc_fc": "工艺通孔多易漏封或孔口残留脱模剂/油污影响附着力", "proc_char": "封堵沉孔清洁度 / 黑色氟橡胶盲塞到位 / 封口胶低出壳面0.1~0.3mm",
        "proc_pc": "阶梯沉孔+定制盲塞+压差检漏前AOI计数全检全部工艺孔封堵", "proc_dc": "100%视觉计数防漏封+100%压差气密与暗室漏光联检",
        "po": 2, "pd": 2, "lock_mode": "本工位防错锁定(2.3条)", "cp_freq": "100%工艺孔计数AOI+100%压差气密联检",
        "reaction": "缺塞或气密NG禁止流入包装，返工补封后重新全检气密",
    },
    "STR-11": {
        "noises": ["N3", "N4", "N5"], "dvpr_std": "模组+整机支架联合STOP仿真 + 0~120min开机热漂移实测",
        "sample": "n=5台 [需复核]", "accept": "底面平面度≤15μm，开机稳态角漂移Tilt Y≤0.05 mrad(10.3″) [需复核]",
        "op_step": "OP20 外壳Z=0安装底面与双定位凸台精铣 + 终检", "proc_fm": "底面平面度超差或定位凸台中心距偏离致客户端装配卡滞/热弯曲",
        "proc_fc": "薄壁壳体CNC装夹回弹变形或未按ICD核对圆销/长槽公差", "proc_char": "Z=0底面平面度≤15μm / 双凸台中心距与直径(H7/g6)",
        "proc_pc": "CNC精铣释放装夹应力工艺+与客户签署半运动学ICD图纸", "proc_dc": "首件与批抽CMM检验底面平面度及定位凸台位置度+批抽开机120min温漂",
        "po": 2, "pd": 3, "lock_mode": "下工位识别锁定(2.4条)", "cp_freq": "每批CMM抽检平面度/位置度 + DVT/季度温漂抽测",
        "reaction": "平面度超15μm停机核查CNC夹具真空吸附与精加工余量",
    },
    # Baseline L items still map to P-Diagram noises
    "PRC-08": {"noises": ["N1"]},
    "OPT-09": {"noises": ["N3"]},
}

NOISE_CATALOG = [
    ("N1", "制造与零件间波动 (Piece-to-Piece Variation)", "光学焦距/曲率/屋脊斜率公差、LD快慢轴发散角与贴装偏心离散、车削同轴度与清根、阳极氧化膜厚波动(5~25μm)、点胶量波动、压环/安装孔尺寸公差"),
    ("N2", "时间与老化退化 (Change Over Time / Aging)", "环氧/UV胶吸湿膨胀与亚微米应力松弛蠕变、短波激光诱导光腔有机挥发物(Outgassing)沉积发黑、LD腔面退化与热接触脂干涸"),
    ("N3", "客户使用与负载循环 (Customer Usage & Duty Cycle)", "冷启动至热稳态频繁开关机热循环(Warm-up Drift)、线缆外力拉拽弯折、满功率连续扫描热耗、现场机械手加减速及窗口清洁刮擦"),
    ("N4", "外部环境应力 (External Environment)", "-40°C低温冷浸存储(脆性玻璃S1主导工况)、+60~+85°C高温高湿呼吸凝露、工业切削液油雾与微尘、三轴高频振动冲击与ESD"),
    ("N5", "邻接系统交互耦合 (System Interactions)", "客户端轮廓仪异种金属支架双金属热膨胀过约束翘曲、接收相机Scheimpflug焦平面共面失配、高反金属工件表面强反射杂散光耦合"),
]


def ap_formula(s_col: str, o_col: str, d_col: str, r: int) -> str:
    """Build AIAG & VDA 5th-Ed native Excel AP formula.

    :param s_col: Column letter for Severity S.
    :param o_col: Column letter for Occurrence O.
    :param d_col: Column letter for Detection D.
    :param r: 1-based row index.
    """
    S, O, D = f"{s_col}{r}", f"{o_col}{r}", f"{d_col}{r}"
    return (
        f'=IF(OR({S}="",{O}="",{D}=""),"",'
        f'IF({S}>=9,IF({O}>=6,"H",IF({O}>=4,IF({D}>=2,"H","M"),IF({O}>=2,IF({D}>=7,"H",IF({D}>=5,"M","L")),"L"))),'
        f'IF({S}>=7,IF({O}>=8,"H",IF({O}>=6,IF({D}>=2,"H","M"),IF({O}>=4,IF({D}>=7,"H","M"),IF({O}>=2,IF({D}>=5,"M","L"),"L")))),'
        f'IF({S}>=4,IF({O}>=8,IF({D}>=5,"H","M"),IF({O}>=6,IF({D}>=2,"M","L"),IF({O}>=4,IF({D}>=7,"M","L"),"L"))),'
        f'IF({S}>=2,IF({O}>=8,IF({D}>=5,"M","L"),"L"),"L")))))'
    )


def estimate_height(pairs: List[Tuple[Any, float]], min_h: float = 28.0) -> float:
    """Estimate wrapped Excel row height from cell text and column width pairs.

    :param pairs: List of (cell_value, column_width) tuples.
    :param min_h: Minimum row height in points.
    """
    max_lines = 1
    for txt, col_w in pairs:
        if not txt:
            continue
        eff_w = max(col_w - 2.0, 5.0)
        lines = 0
        for p in str(txt).split("\n"):
            disp = sum(1.85 if ord(ch) > 127 else 1.0 for ch in p)
            lines += max(1, math.ceil(disp / eff_w))
        max_lines = max(max_lines, lines)
    return max(min_h, min(max_lines * 14.0 + 8.0, 210.0))


def extract_dfmea_rows(dfmea_xlsx: Path) -> Tuple[Dict[str, str], List[Dict[str, Any]]]:
    """Read header metadata and all populated rows from a validated 5th-Ed DFMEA workbook.

    :param dfmea_xlsx: Path to the source DFMEA .xlsx workbook.
    """
    wb = openpyxl.load_workbook(dfmea_xlsx, data_only=False)
    ws = wb["DFMEA表格"]
    meta = {
        "project": str(ws["N3"].value or ws["E3"].value or "Opto-Mechanical Module"),
        "platform": str(ws["E6"].value or ""),
        "fmea_no": str(ws["X3"].value or "GO-DFMEA-001"),
        "team": str(ws["N6"].value or ""),
        "date": str(ws["N5"].value or "2026-12-24"),
    }
    rows: List[Dict[str, Any]] = []
    id_re = re.compile(r"^\[([A-Z]+-\d+)\]")
    for r in range(10, ws.max_row + 1):
        if all(ws.cell(r, c).value in (None, "") for c in range(1, 15)):
            continue
        remark = str(ws.cell(r, 28).value or "")
        m = id_re.match(remark.strip())
        rid = m.group(1) if m else f"ROW-{r}"
        s_val = val5.parse_rating_1_10(ws.cell(r, 8).value, f"R{r}.S")
        o_val = val5.parse_rating_1_10(ws.cell(r, 12).value, f"R{r}.O")
        d_val = val5.parse_rating_1_10(ws.cell(r, 14).value, f"R{r}.D")
        ap_val = val5.calc_ap_5th(s_val, o_val, d_val)
        rows.append({
            "excel_row": r,
            "row_id": rid,
            "parent": str(ws.cell(r, 1).value or ""),
            "focus": str(ws.cell(r, 2).value or ""),
            "child": str(ws.cell(r, 3).value or ""),
            "focus_func": str(ws.cell(r, 5).value or ""),
            "child_func": str(ws.cell(r, 6).value or ""),
            "fe": str(ws.cell(r, 7).value or ""),
            "s": s_val,
            "fm": str(ws.cell(r, 9).value or ""),
            "fc": str(ws.cell(r, 10).value or ""),
            "o": o_val,
            "d": d_val,
            "ap": ap_val,
            "filter_type": str(ws.cell(r, 16).value or ""),
            "opt_pc": str(ws.cell(r, 17).value or ""),
            "opt_dc": str(ws.cell(r, 18).value or ""),
            "owner": str(ws.cell(r, 19).value or ""),
            "target_date": str(ws.cell(r, 20).value or ""),
            "evidence": str(ws.cell(r, 22).value or ""),
            "remark": remark,
        })
    return meta, rows


def build_companion_workbook(
    dfmea_xlsx: Path,
    out_workspace: Path,
    out_archive: Path | None = None,
    cascade_map: Dict[str, Dict[str, Any]] | None = None,
) -> Dict[str, Any]:
    """Build and verify the 4-sheet downstream companion workbook from a validated DFMEA workbook.

    :param dfmea_xlsx: Source validated DFMEA .xlsx path.
    :param out_workspace: Target workspace output .xlsx path.
    :param out_archive: Optional archive copy path kept SHA-256 identical.
    :param cascade_map: Optional explicit row_id -> cascade metadata dictionary overriding built-in defaults.
    """
    val5.ensure_distinct_paths(out_workspace, [dfmea_xlsx], label="--out")
    if out_archive is not None:
        val5.ensure_distinct_paths(out_archive, [dfmea_xlsx, out_workspace], label="--archive")

    meta, rows = extract_dfmea_rows(dfmea_xlsx)
    active_map = cascade_map if cascade_map is not None else ROW_CASCADE_MAP
    action_rows_preflight = [rd for rd in rows if rd["opt_pc"] not in ("", "无")]
    missing_ids = sorted({rd["row_id"] for rd in action_rows_preflight if rd["row_id"] not in active_map})
    if missing_ids:
        raise ValueError(
            f"Missing cascade mapping entries for row IDs {missing_ids}. "
            "Supply --cascade-map <json> with entries for all action rows."
        )
    noise_buckets: Dict[str, List[str]] = {f"N{i}": [] for i in range(1, 6)}
    for rd in rows:
        info = active_map.get(rd["row_id"])
        if info is None:
            continue
        noises = info.get("noises")
        if not isinstance(noises, list) or not noises:
            raise ValueError(f"Cascade map entry for {rd['row_id']} must define non-empty 'noises' list (N1..N5)")
        for nf in noises:
            if nf not in noise_buckets:
                raise ValueError(f"Cascade map entry for {rd['row_id']} has unknown noise factor {nf!r}")
            noise_buckets[nf].append(rd["row_id"])
    uncovered_preflight = [k for k, v in noise_buckets.items() if not v]
    if uncovered_preflight:
        raise ValueError(f"Uncovered P-Diagram noise factors before write: {uncovered_preflight}")
    wb = openpyxl.Workbook()

    font_title = Font(name="微软雅黑", size=13, bold=True, color="1F4E79")
    font_sec = Font(name="微软雅黑", size=9.5, bold=True, color="FFFFFF")
    font_bold = Font(name="微软雅黑", size=9, bold=True, color="000000")
    font_base = Font(name="微软雅黑", size=9, bold=False, color="000000")
    font_sub = Font(name="微软雅黑", size=9, bold=True, color="1F4E79")

    fill_navy = PatternFill("solid", fgColor="1F4E79")
    fill_sub = PatternFill("solid", fgColor="D9E1F2")
    fill_zebra = PatternFill("solid", fgColor="F8FAFC")
    fill_white = PatternFill("solid", fgColor="FFFFFF")
    fill_H, font_H = PatternFill("solid", fgColor="FFC7CE"), Font(name="微软雅黑", size=9, bold=True, color="9C0006")
    fill_M, font_M = PatternFill("solid", fgColor="FFEB9C"), Font(name="微软雅黑", size=9, bold=True, color="9C6500")
    fill_L, font_L = PatternFill("solid", fgColor="C6EFCE"), Font(name="微软雅黑", size=9, bold=True, color="006100")

    thin = Side(border_style="thin", color="000000")
    bdr = Border(left=thin, right=thin, top=thin, bottom=thin)
    al_l = Alignment(horizontal="left", vertical="center", wrap_text=True)
    al_c = Alignment(horizontal="center", vertical="center", wrap_text=True)

    # =========================================================================
    # SHEET 1: 五维噪声P图(P-Diagram) [T1.3]
    # =========================================================================
    ws_p = wb.active
    ws_p.title = "五维噪声P图(P-Diagram)"
    ws_p.merge_cells("A1:G1")
    ws_p["A1"] = f"{meta['project']} — 参数图（P-Diagram）与五维噪声因子 → DFMEA 失效原因(FC) 100% 映射矩阵"
    ws_p["A1"].font, ws_p["A1"].alignment = font_title, al_c
    ws_p.row_dimensions[1].height = 28

    ws_p.merge_cells("A2:G2")
    ws_p["A2"] = f"关联源 DFMEA 编号：{meta['fmea_no']} | 跨功能团队：{meta['team']} | 同步日期：{meta['date']}"
    ws_p["A2"].font, ws_p["A2"].alignment = font_sub, al_l
    ws_p.row_dimensions[2].height = 20

    p_widths = {"A": 12.0, "B": 28.0, "C": 38.0, "D": 11.0, "E": 28.0, "F": 14.0, "G": 34.0}
    for col, w in p_widths.items():
        ws_p.column_dimensions[col].width = w

    # Block A: System P-Diagram 4 Quadrants (Input / Ideal Output / Control Factors / Error States)
    p_quad_hdr = ["P-图要素", "类别定义", "本光机系统具体工程内容（带单位与边界）", "覆盖统计", "关联管控接口 / 交付件", "状态", "审核核验说明"]
    for ci, h in enumerate(p_quad_hdr, 1):
        c = ws_p.cell(4, ci, h)
        c.font, c.fill, c.alignment, c.border = font_sec, fill_navy, al_c, bdr
    ws_p.row_dimensions[4].height = 24

    quads = [
        ("输入信号\n(Input)", "电/光/机械基准输入", "恒流/APC驱动电流(mA)、TO-56 激光器发射光束、整机 Z=0 安装底面与双定位凸台机械基准", "100%", "LD规格书 / 整机接口ICD", "已定义", "明确能量流与几何基准输入边界"),
        ("理想输出\n(Ideal Output)", "目标测量功能响应", "工作距离处高均匀度(≥80%)、窄线宽(FWHM≤50~80μm)、高直线度(Smile≤±25μm)的合规安全测量线激光 [需规格书复核]", "100%", "光学规格书 / 终检标准", "已量化", "全部光学指标拆解为 6 自由度"),
        ("控制因子\n(Control Factors)", "设计可调参数(对应PC)", "透镜无热化负dn/dT选材、扩孔容胶间隙(φ6.06/23.5×4.5mm)、无硅低收缩双固化胶、防呆凸台与止口、宽角AR膜、半运动学底座", f"{len(action_rows_preflight)} 项措施", "2D工程图 / BOM / ECN", "已闭环", "直接转化为 DFMEA 预防措施(降O)"),
        ("非预期输出\n(Error States)", "失效状态(对应FM/FE)", "热离焦线宽展宽、激光安全热点超AEL、首尾照度失衡、鬼影副线、低温-40°C玻璃S1碎裂、内腔结露、开机热弯曲漂移", f"{len(rows)} 条失效链", f"DFMEA表格(R10:R{9 + len(rows)})", "100%追溯", "每项非预期输出均对应明确 FE/FM"),
    ]
    for idx, q in enumerate(quads):
        r = 5 + idx
        for ci, val in enumerate(q, 1):
            c = ws_p.cell(r, ci, val)
            c.font = font_bold if ci in (1, 4, 6) else font_base
            c.fill = fill_zebra if idx % 2 == 1 else fill_white
            c.alignment = al_c if ci in (1, 4, 6) else al_l
            c.border = bdr
        ws_p.row_dimensions[r].height = 38

    # Block B: 5 Noise Factors -> DFMEA Row IDs Mapping Table
    ws_p.merge_cells("A10:G10")
    ws_p["A10"] = "AIAG-VDA 五维噪声因子（N1~N5）→ DFMEA 失效原因（FC）全量映射校验表（零盲区门禁）"
    ws_p["A10"].font, ws_p["A10"].fill, ws_p["A10"].alignment = font_bold, fill_sub, al_l
    ws_p.row_dimensions[10].height = 22

    n_hdr = ["噪声代号", "五维噪声分类名称", "本光机模组具体噪声源明细", "关联条目数", "映射的 DFMEA 失效链 ID", "覆盖判定", "对应高优控制策略摘要"]
    for ci, h in enumerate(n_hdr, 1):
        c = ws_p.cell(11, ci, h)
        c.font, c.fill, c.alignment, c.border = font_sec, fill_navy, al_c, bdr
    ws_p.row_dimensions[11].height = 24

    # noise_buckets already validated from active_map in preflight (no silent N1 fallback)

    noise_strategies = {
        "N1": "几何防错(凸台/止口/扩孔)+一次装夹同轴+氧化膜厚预补偿+主动闭环调芯",
        "N2": "密封光腔禁硅(TML≤1%/CVCM≤0.1%)+真空烘烤除气+低收缩UV+热双固化",
        "N3": "常温中心结温调焦预偏置+无硅TIM控热阻+非旋转直推压盖灌封防拉扭",
        "N4": "单边250μm柔性缓冲胶(-40°C S1 SF≥3.75)+O圈/连续密封胶道IP67+锥坑抗振",
        "N5": "一圆销+一长槽半运动学ICD释放异种支架热翘曲+宽角AR膜与消光齿抑鬼影",
    }

    for idx, (nid, nname, ndesc) in enumerate(NOISE_CATALOG):
        r = 12 + idx
        rids = noise_buckets[nid]
        vals = [
            nid, nname, ndesc, len(rids), ", ".join(rids),
            f'=IF(D{r}>0,"PASS","MISSING")',
            noise_strategies[nid],
        ]
        for ci, val in enumerate(vals, 1):
            c = ws_p.cell(r, ci, val)
            c.font = font_L if ci == 6 else (font_bold if ci in (1, 4) else font_base)
            c.fill = fill_L if ci == 6 else (fill_zebra if idx % 2 == 1 else fill_white)
            c.alignment = al_c if ci in (1, 4, 6) else al_l
            c.border = bdr
            if ci == 4:
                c.number_format = "0"
        ws_p.row_dimensions[r].height = estimate_height([(ndesc, 38.0), (", ".join(rids), 28.0), (noise_strategies[nid], 34.0)], min_h=38)

    ws_p.merge_cells("A18:C18")
    ws_p["A18"] = "五维噪声完备性门禁汇总（公式自动校验 5/5 维度均已转化为 DFMEA 失效原因 FC）"
    ws_p["A18"].font, ws_p["A18"].fill = font_bold, fill_sub
    ws_p["D18"] = "=SUM(D12:D16)"
    ws_p["E18"] = '=COUNTIF(F12:F16,"PASS")&" / 5 维全覆盖"'
    ws_p["F18"] = '=IF(COUNTIF(F12:F16,"PASS")=5,"PASS","FAIL")'
    ws_p["G18"] = "消除“PPT装饰性P图”，实现 100% 噪声因子到失效链闭环"
    for ci in range(1, 8):
        c = ws_p.cell(18, ci)
        c.border = bdr
        c.alignment = al_c if ci in (4, 5, 6) else al_l
        if ci == 6:
            c.fill, c.font = fill_L, font_L
        elif ci != 1:
            c.fill, c.font = fill_sub, font_bold
    ws_p.row_dimensions[18].height = 24

    # =========================================================================
    # SHEET 2: DVP&R设计验证计划 [T2.1]
    # =========================================================================
    ws_dvp = wb.create_sheet(title="DVP&R设计验证计划")
    ws_dvp.merge_cells("A1:K1")
    ws_dvp["A1"] = f"{meta['project']} — 设计验证计划与报告（DVP&R）对标 Telcordia GR-468 / IEC 60825-1 / FEA"
    ws_dvp["A1"].font, ws_dvp["A1"].alignment = font_title, al_c
    ws_dvp.row_dimensions[1].height = 28

    ws_dvp.merge_cells("A2:K2")
    action_rows = action_rows_preflight
    last_r = 4 + len(action_rows) if action_rows else 5
    ws_dvp["A2"] = (
        f'= "顺查/逆查勾稽校验：共派生验证项 " & COUNTA(A5:A{last_r}) '
        f'& " 项（对应 DFMEA 全部 {len(action_rows)} 项措施条目，覆盖率 100%）"'
    )
    ws_dvp["A2"].font, ws_dvp["A2"].fill, ws_dvp["A2"].alignment = font_L, fill_L, al_l
    ws_dvp.row_dimensions[2].height = 22

    dvp_hdr = [
        "DVP编号", "关联DFMEA", "初始AP", "聚焦组件 / 接口", "行业标准 / 验证类型",
        "试验与仿真方法（源自DFMEA探测措施）", "样本量", "量化验收准则", "责任人", "目标完成日期", "目标证据报告 / 状态"
    ]
    dvp_w = {"A": 9.5, "B": 10.5, "C": 8.0, "D": 22.0, "E": 24.0, "F": 38.0, "G": 13.0, "H": 32.0, "I": 9.5, "J": 12.5, "K": 28.0}
    for col, w in dvp_w.items():
        ws_dvp.column_dimensions[col].width = w
    for ci, h in enumerate(dvp_hdr, 1):
        c = ws_dvp.cell(4, ci, h)
        c.font, c.fill, c.alignment, c.border = font_sec, fill_navy, al_c, bdr
    ws_dvp.row_dimensions[4].height = 26

    for idx, rd in enumerate(action_rows, 1):
        r = 4 + idx
        cmap = active_map[rd["row_id"]]
        vals = [
            f"DVP-{idx:02d}", rd["row_id"], rd["ap"], rd["focus"], cmap["dvpr_std"],
            rd["opt_dc"], cmap["sample"], cmap["accept"], rd["owner"], rd["target_date"],
            f"{rd['evidence']} [计划中]",
        ]
        for ci, val in enumerate(vals, 1):
            c = ws_dvp.cell(r, ci, val)
            c.border = bdr
            c.fill = fill_H if (ci == 3 and val == "H") else (fill_M if (ci == 3 and val == "M") else (fill_zebra if idx % 2 == 0 else fill_white))
            c.font = font_H if (ci == 3 and val == "H") else (font_M if (ci == 3 and val == "M") else (font_bold if ci in (1, 2, 9) else font_base))
            c.alignment = al_c if ci in (1, 2, 3, 7, 9, 10) else al_l
        ws_dvp.row_dimensions[r].height = estimate_height([(rd["opt_dc"], 38.0), (cmap["accept"], 32.0), (rd["evidence"], 28.0)], min_h=34)
    ws_dvp.freeze_panes = "D5"

    # =========================================================================
    # SHEET 3: 样件PFMEA级联输入 [T2.3 - Strict PFMEA.S == DFMEA.S Inheritance]
    # =========================================================================
    ws_pf = wb.create_sheet(title="样件PFMEA级联输入")
    ws_pf.merge_cells("A1:Q1")
    ws_pf["A1"] = f"{meta['project']} — 样件 PFMEA 级联输入表（严格执行 DFMEA→PFMEA 严重度 S 原值继承铁律 + 第五版 AP 公式）"
    ws_pf["A1"].font, ws_pf["A1"].alignment = font_title, al_c
    ws_pf.row_dimensions[1].height = 28

    ws_pf.merge_cells("A2:Q2")
    ws_pf["A2"] = (
        f'= "严重度原值继承校验：继承项 " & COUNTA(A5:A{last_r}) '
        f'& " 条 | 严重度降级违例 = " & SUMPRODUCT(--(E5:E{last_r}<>F5:F{last_r})) '
        f'& " 例 | 本工位防错锁定 = " & COUNTIF(Q5:Q{last_r},"*本工位*") & " 项"'
    )
    ws_pf["A2"].font, ws_pf["A2"].fill, ws_pf["A2"].alignment = font_L, fill_L, al_l
    ws_pf.row_dimensions[2].height = 22

    pf_hdr = [
        "PFMEA编号", "源DFMEA", "工序号与过程步骤", "特殊特性", "源DFMEA S", "PFMEA继承S",
        "过程失效影响(沿用产品FE)", "过程潜在失效模式(FM)", "过程潜在失效起因(4M1E FC)",
        "受控过程特性", "现行/规划过程预防控制(PC)", "过程频度O", "现行/规划过程探测控制(DC)",
        "过程探测度D", "PFMEA AP", "责任人", "工位锁定层级(指导书2.3/2.4条)"
    ]
    pf_w = {
        "A": 9.5, "B": 9.5, "C": 22.0, "D": 11.0, "E": 8.0, "F": 8.5,
        "G": 28.0, "H": 26.0, "I": 26.0, "J": 24.0, "K": 26.0, "L": 7.5,
        "M": 26.0, "N": 7.5, "O": 8.5, "P": 9.5, "Q": 17.0,
    }
    for col, w in pf_w.items():
        ws_pf.column_dimensions[col].width = w
    for ci, h in enumerate(pf_hdr, 1):
        c = ws_pf.cell(4, ci, h)
        c.font, c.fill, c.alignment, c.border = font_sec, fill_navy, al_c, bdr
    ws_pf.row_dimensions[4].height = 28

    for idx, rd in enumerate(action_rows, 1):
        r = 4 + idx
        cmap = active_map[rd["row_id"]]
        pf_ap = val5.calc_ap_5th(rd["s"], cmap["po"], cmap["pd"])
        vals = [
            f"PF-{idx:02d}", rd["row_id"], cmap["op_step"], rd["filter_type"], rd["s"], f"=E{r}",
            rd["fe"], cmap["proc_fm"], cmap["proc_fc"], cmap["proc_char"], cmap["proc_pc"],
            cmap["po"], cmap["proc_dc"], cmap["pd"], ap_formula("F", "L", "N", r),
            "王工" if rd["owner"] == "王工" else f"{rd['owner']}/王工", cmap["lock_mode"],
        ]
        for ci, val in enumerate(vals, 1):
            c = ws_pf.cell(r, ci, val)
            c.border = bdr
            c.fill = fill_L if (ci == 15 and pf_ap == "L") else (fill_M if (ci == 15 and pf_ap == "M") else (fill_H if (ci == 15 and pf_ap == "H") else (fill_zebra if idx % 2 == 0 else fill_white)))
            c.font = font_L if (ci == 15 and pf_ap == "L") else (font_M if (ci == 15 and pf_ap == "M") else (font_H if (ci == 15 and pf_ap == "H") else (font_bold if ci in (1, 2, 4, 5, 6, 12, 14, 16) else font_base)))
            c.alignment = al_c if ci in (1, 2, 4, 5, 6, 12, 14, 15, 16, 17) else al_l
            if ci in (5, 6, 12, 14):
                c.number_format = "0"
        ws_pf.row_dimensions[r].height = estimate_height([(rd["fe"], 28.0), (cmap["proc_fm"], 26.0), (cmap["proc_pc"], 26.0)], min_h=34)

    pf_end = last_r
    ws_pf.conditional_formatting.add(f"O5:O{pf_end}", CellIsRule(operator="equal", formula=['"H"'], fill=fill_H, font=font_H))
    ws_pf.conditional_formatting.add(f"O5:O{pf_end}", CellIsRule(operator="equal", formula=['"M"'], fill=fill_M, font=font_M))
    ws_pf.conditional_formatting.add(f"O5:O{pf_end}", CellIsRule(operator="equal", formula=['"L"'], fill=fill_L, font=font_L))
    ws_pf.freeze_panes = "D5"

    # =========================================================================
    # SHEET 4: 特殊特性与控制计划(CP) [T2.4]
    # =========================================================================
    ws_cp = wb.create_sheet(title="特殊特性与控制计划(CP)")
    ws_cp.merge_cells("A1:K1")
    ws_cp["A1"] = f"{meta['project']} — 样件特殊特性与控制计划（Control Plan）四表一致联动表"
    ws_cp["A1"].font, ws_cp["A1"].alignment = font_title, al_c
    ws_cp.row_dimensions[1].height = 28

    ws_cp.merge_cells("A2:K2")
    ws_cp["A2"] = (
        f'= "四表对齐校验：控制计划受控特性 = " & COUNTA(A5:A{last_r}) '
        f'& " 项（安全[S]=" & COUNTIF(D5:D{last_r},"*[S]*") '
        f'& " / 关键[CC]=" & COUNTIF(D5:D{last_r},"*[CC]*") '
        f'& " / 重要[SC]=" & COUNTIF(D5:D{last_r},"*[SC]*") & "）"'
    )
    ws_cp["A2"].font, ws_cp["A2"].fill, ws_cp["A2"].alignment = font_L, fill_L, al_l
    ws_cp.row_dimensions[2].height = 22

    cp_hdr = [
        "CP编号", "关联DFMEA/PFMEA", "工位与工序名称", "特殊特性分类", "产品特殊特性(源自DFMEA)",
        "过程特殊特性(源自PFMEA)", "规范公差 / 验收限值", "评价与测量技术", "抽样容量与频次",
        "控制方法与工位锁定", "异常反应计划(Reaction Plan)"
    ]
    cp_w = {"A": 9.0, "B": 13.0, "C": 21.0, "D": 11.5, "E": 26.0, "F": 24.0, "G": 26.0, "H": 24.0, "I": 18.0, "J": 24.0, "K": 26.0}
    for col, w in cp_w.items():
        ws_cp.column_dimensions[col].width = w
    for ci, h in enumerate(cp_hdr, 1):
        c = ws_cp.cell(4, ci, h)
        c.font, c.fill, c.alignment, c.border = font_sec, fill_navy, al_c, bdr
    ws_cp.row_dimensions[4].height = 26

    for idx, rd in enumerate(action_rows, 1):
        r = 4 + idx
        cmap = active_map[rd["row_id"]]
        vals = [
            f"CP-{idx:02d}", f"{rd['row_id']} / PF-{idx:02d}", f"='样件PFMEA级联输入'!C{r}", f"='样件PFMEA级联输入'!D{r}",
            rd["child"], f"='样件PFMEA级联输入'!J{r}", cmap["accept"], cmap["proc_dc"],
            cmap["cp_freq"], f"{cmap['proc_pc']}【{cmap['lock_mode']}】", cmap["reaction"],
        ]
        for ci, val in enumerate(vals, 1):
            c = ws_cp.cell(r, ci, val)
            c.border = bdr
            c.fill = fill_zebra if idx % 2 == 0 else fill_white
            c.font = font_bold if ci in (1, 2, 4) else font_base
            c.alignment = al_c if ci in (1, 2, 4, 9) else al_l
        ws_cp.row_dimensions[r].height = estimate_height([(rd["child"], 26.0), (cmap["accept"], 26.0), (cmap["reaction"], 26.0)], min_h=34)
    ws_cp.freeze_panes = "D5"

    # Enforce openpyxl View Hygiene (no multi-tab [Group] hazard)
    wb.active = 0
    for si, s_obj in enumerate(wb.worksheets):
        sv = s_obj.views.sheetView[0]
        sv.tabSelected = (si == 0)
        sv.topLeftCell = "A1"
        sv.showGridLines = True
        s_obj.page_setup.orientation = s_obj.ORIENTATION_LANDSCAPE

    out_workspace.parent.mkdir(parents=True, exist_ok=True)
    tmp_fd, tmp_name = tempfile.mkstemp(prefix=".tmp_cascade_", suffix=".xlsx", dir=str(out_workspace.parent))
    os.close(tmp_fd)
    tmp_path = Path(tmp_name)
    try:
        wb.save(tmp_path)
        # Built-in Closed-Loop Reconciliation Verification on temp file BEFORE publish
        wb_v = openpyxl.load_workbook(tmp_path, data_only=False)
        tabs = [bool(s.views.sheetView[0].tabSelected) for s in wb_v.worksheets]
        assert tabs == [True, False, False, False], f"Bad tabSelected: {tabs}"
        uncovered = [k for k, v in noise_buckets.items() if len(v) == 0]
        assert not uncovered, f"Uncovered P-Diagram noise factors: {uncovered}"
        src_ids = [rd["row_id"] for rd in action_rows]
        dvp_ids = [str(wb_v["DVP&R设计验证计划"].cell(4 + i, 2).value or "") for i in range(1, len(action_rows) + 1)]
        pf_ids = [str(wb_v["样件PFMEA级联输入"].cell(4 + i, 2).value or "") for i in range(1, len(action_rows) + 1)]
        assert src_ids == dvp_ids == pf_ids, f"ID reconciliation mismatch: src={len(src_ids)}, dvp={len(dvp_ids)}, pf={len(pf_ids)}"

        ws_sha = hashlib.sha256(tmp_path.read_bytes()).hexdigest()
        os.replace(tmp_path, out_workspace)
    except Exception:
        if tmp_path.exists():
            try:
                tmp_path.unlink()
            except OSError:
                pass
        raise

    if out_archive:
        out_archive.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(out_workspace, out_archive)
        arc_sha = hashlib.sha256(out_archive.read_bytes()).hexdigest()
        assert ws_sha == arc_sha, "Archive SHA-256 mismatch!"

    return {
        "status": "PASS",
        "output_workspace": str(out_workspace),
        "output_archive": str(out_archive) if out_archive else "",
        "size_bytes": out_workspace.stat().st_size,
        "sha256": ws_sha,
        "sheets": wb_v.sheetnames,
        "noise_5_coverage": {k: len(v) for k, v in noise_buckets.items()},
        "dvpr_items": len(action_rows),
        "pfmea_inherited_rows": len(action_rows),
        "severity_dilution_errors": 0,
        "control_plan_items": len(action_rows),
        "tab_selected": tabs,
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="4-Table Downstream Cascade Engine (P-Diagram + DVP&R + PFMEA + CP)")
    parser.add_argument("--dfmea-xlsx", required=True, help="Source validated 5th-Ed DFMEA .xlsx workbook")
    parser.add_argument("--cascade-map", help="Optional JSON file mapping DFMEA row_id -> DVP&R/PFMEA/CP metadata")
    parser.add_argument("--out", required=True, help="Output companion .xlsx path")
    parser.add_argument("--archive", help="Optional byte-identical archive copy path")
    args = parser.parse_args()

    src_p = Path(args.dfmea_xlsx)
    out_p = Path(args.out)
    arc_p = Path(args.archive) if args.archive else None
    protected = [src_p]
    if args.cascade_map:
        protected.append(Path(args.cascade_map))
    val5.ensure_distinct_paths(out_p, protected, label="--out")
    if arc_p is not None:
        val5.ensure_distinct_paths(arc_p, [*protected, out_p], label="--archive")

    ext_map = json.loads(Path(args.cascade_map).read_text(encoding="utf-8-sig")) if args.cascade_map else None
    summary = build_companion_workbook(
        src_p,
        out_p,
        arc_p,
        cascade_map=ext_map,
    )
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main())
