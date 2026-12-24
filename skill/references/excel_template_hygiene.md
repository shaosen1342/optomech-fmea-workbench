# 第五版 DFMEA Excel 模板填充与 `openpyxl` 防损指南

## 1. 第五版附录一 AP 原生 Excel 公式（兼容 2007–365 及 WPS）

在 `DFMEA表格` 数据行（通常第 `10` 行起）中，初始 `DFMEA AP`（`O` 列，引用 `H/L/N`）与优化后 `AP`（`AA` 列，引用 `X/Y/Z`）优先写入原生 Excel 公式，禁止写死静态字母。对空输入返回 `""`，天然兼容指导书 3.19 条“初始 `AP=L` 无措施行优化等级留空”的要求：

```python
def ap_excel_formula(s_col: str, o_col: str, d_col: str, r: int) -> str:
    """Build native AIAG & VDA 5th-Ed Action Priority (AP) Excel formula.

    :param s_col: Column letter for Severity S (1-10).
    :param o_col: Column letter for Occurrence O (1-10).
    :param d_col: Column letter for Detection D (1-10).
    :param r: 1-based worksheet row index.
    """
    S, O, D = f"{s_col}{r}", f"{o_col}{r}", f"{d_col}{r}"
    return (
        f'=IF(OR({S}="",{O}="",{D}=""),"",'
        f'IF({S}>=9,IF({O}>=6,"H",IF({O}>=4,IF({D}>=2,"H","M"),IF({O}>=2,IF({D}>=7,"H",IF({D}>=5,"M","L")),"L"))),'
        f'IF({S}>=7,IF({O}>=8,"H",IF({O}>=6,IF({D}>=2,"H","M"),IF({O}>=4,IF({D}>=7,"H","M"),IF({O}>=2,IF({D}>=5,"M","L"),"L")))),'
        f'IF({S}>=4,IF({O}>=8,IF({D}>=5,"H","M"),IF({O}>=6,IF({D}>=2,"M","L"),IF({O}>=4,IF({D}>=7,"M","L"),"L"))),'
        f'IF({S}>=2,IF({O}>=8,IF({D}>=5,"M","L"),"L"),"L")))))'
    )
```

## 2. 经实战验证的 `openpyxl` 六大避坑清单

1. **防 `"1-10"` 日期格式污染**：
   - 原版模板第 9 行示例格常因输入 `"1-10"` 被 Excel 自动设为日期格式 `mm-dd-yy`（如 `H9, N9, S9, X9:AA9`）。
   - 写入数据行（`Row >= 10`）时，**必须显式重置数字格式**：整数评分列（`H, L, N, X, Y, Z`）设为 `cell.number_format = "0"`，其余文本/公式列设为 `"General"` 或 `"@"`，否则分值 `8` 会显示成 `1900-01-08`。
2. **防多页签 `tabSelected=True` 触发 Excel `[工作组]` 误改灾难**：
   - 许多企业模板保存时同时选中了 `DFMEA表格` 与 `DFMEA检查清单` 两个页签（两者 `sheetView.tabSelected` 均为 `True`），用户在 Excel 中打开后会处于 `[工作组]` 状态，编辑任一单元格会同步覆盖另一页签！
   - 保存前必须显式归一化视图属性：
     ```python
     wb.active = 0
     for idx, ws_item in enumerate(wb.worksheets):
         sv = ws_item.views.sheetView[0]
         sv.tabSelected = (idx == 0)
         sv.topLeftCell = "A1"
         sv.showGridLines = True
     ```
3. **防 `topLeftCell` 非 `A1` 导致冻结窗格行数偏移**：
   - 若原模板 `sheetView.topLeftCell` 停在 `"A7"`，设置 `ws.freeze_panes = "D10"` 时部分解析器会将可见冻结区误算到第 15 行并隐藏表头（Rows 1–6）。重置 `sv.topLeftCell = "A1"` 后再设 `ws.freeze_panes = "D10"` 可确保精确冻结前 9 行表头与前 3 列结构列。
4. **防连续两次 `wb.save()` 造成双端归档 `SHA-256` 漂移**：
   - 对同一 `Workbook` 实例连续调用两次 `wb.save(path1)` 与 `wb.save(path2)` 时，`openpyxl` 会在第二次序列化新建工作表时额外写入 `outlineLevelCol="0"` 属性，导致工作区与归档副本出现字节差异。
   - **正确做法**：只调用一次 `wb.save(out_workspace)`，随后用 `shutil.copy2(out_workspace, out_archive)` 同步归档并断言两者 `SHA-256` 完全相等。
5. **`COUNTIF` 统计含方括号标签（如 `[S]`、`[CC]`、`[QH]`）的通配符写法**：
   - Excel `COUNTIF` 通配符仅识别 `?`、`*`、`~`，方括号 `[` 与 `]` 在 Excel `COUNTIF` 中就是普通字面字符！匹配含 `[S]` 的单元格必须写 `"*[S]*"`，**严禁加反斜杠写成 `"*\\[S\\]*"`**（反斜杠会被当作字面字符导致统计结果恒为 `0`）。
6. **四页签闭环交付结构（不破坏原模板前两页布局）**：
   - 页签 1 `DFMEA表格`：100% 保留原模板表头行（Rows 1–9）合并单元格与 28 列顺序，配置 `H/M/L` 红黄绿条件格式与动态行高估算。
   - 页签 2 `DFMEA检查清单`：逐项填齐 10 项审查结论（`√`）、问题点与证据描述、个人会签姓名与验证结论（显式回应第 4 项框图、第 6 项特殊特性、第 7 项高优风险序列、第 10 项顾客对手件）。
   - 页签 3 `结构框图与STEP解析`：附 STEP 实测世界坐标/B-Rep 直径/间隙表、5 类物理接口交互矩阵（机械 `M` / 热 `T` / 光 `O` / 胶接密封 `B` / 电气 `E`）及内嵌七视图 `views_contact_sheet.png`（闭环检查清单第 4/5 项）。
   - 页签 4 `特殊特性与解析校核`：顶部设 `COUNTIF/COUNTIFS` 动态风险统计看板，中部设与主表公式联动的特殊特性传递台账（闭环第 6/7 项），底部附透明定量解析校核卡片。
