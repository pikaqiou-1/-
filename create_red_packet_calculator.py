#!/usr/bin/env python3
"""生成“压岁钱计算器.xlsx”（纯标准库，无需第三方依赖）。"""
from __future__ import annotations

from pathlib import Path
from xml.sax.saxutils import escape
from zipfile import ZipFile, ZIP_DEFLATED

OUT = Path("压岁钱计算器.xlsx")


def col_name(n: int) -> str:
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def c_ref(r: int, c: int) -> str:
    return f"{col_name(c)}{r}"


def inline_str_cell(ref: str, value: str, style: int | None = None) -> str:
    s_attr = f' s="{style}"' if style is not None else ""
    return f'<c r="{ref}" t="inlineStr"{s_attr}><is><t>{escape(value)}</t></is></c>'


def num_cell(ref: str, value: str | int | float, style: int | None = None) -> str:
    s_attr = f' s="{style}"' if style is not None else ""
    return f'<c r="{ref}"{s_attr}><v>{value}</v></c>'


def formula_cell(ref: str, formula: str, style: int | None = None) -> str:
    s_attr = f' s="{style}"' if style is not None else ""
    return f'<c r="{ref}"{s_attr}><f>{escape(formula)}</f></c>'


def sheet_xml(name: str, rows: list[list[str]], cols: list[tuple[int, float]], extra: str = "") -> str:
    col_xml = "".join([f'<col min="{i}" max="{i}" width="{w}" customWidth="1"/>' for i, w in cols])
    row_xml = []
    for i, cells in enumerate(rows, start=1):
        row_xml.append(f'<row r="{i}">{"".join(cells)}</row>')
    return f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheetPr/>
  <dimension ref="A1:{c_ref(max(1, len(rows)), max(1, max((len(r) for r in rows), default=1)))}"/>
  <sheetViews><sheetView workbookViewId="0"/></sheetViews>
  <sheetFormatPr defaultRowHeight="15"/>
  <cols>{col_xml}</cols>
  <sheetData>{''.join(row_xml)}</sheetData>
  {extra}
  <pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>
</worksheet>'''


def build_input_sheet() -> str:
    headers = ["姓名", "关系", "年龄", "人数", "叠加倍数", "基础金额", "每人金额", "小计", "备注"]
    rows: list[list[str]] = []
    rows.append([inline_str_cell(c_ref(1, i + 1), h, 1) for i, h in enumerate(headers)])
    for r in range(2, 202):
        row = []
        for c in [1, 2, 3, 4, 5, 9]:
            row.append(inline_str_cell(c_ref(r, c), "", 2))
        row.append(formula_cell(c_ref(r, 6), f'IF($A{r}="",0,IF(设置!$B$2="按关系",XLOOKUP($B{r},关系规则!$A$2:$A$200,关系规则!$B$2:$B$200,0),XLOOKUP($C{r},年龄规则!$A$2:$A$200,年龄规则!$D$2:$D$200,0,1)))'))
        row.append(formula_cell(c_ref(r, 7), f'IF($A{r}="",0,MROUND(MIN($F{r}*$E{r},设置!$B$4),设置!$B$5))'))
        row.append(formula_cell(c_ref(r, 8), f'IF($A{r}="",0,$G{r}*$D{r})'))
        rows.append(row)

    extra = '''
<dataValidations count="2">
  <dataValidation type="list" allowBlank="1" sqref="B2:B201"><formula1>关系规则!$A$2:$A$200</formula1></dataValidation>
  <dataValidation type="list" allowBlank="1" sqref="E2:E201"><formula1>"0.8,1,1.2,1.5,2"</formula1></dataValidation>
</dataValidations>
<sheetProtection sheet="1"/>
'''
    return sheet_xml("输入", rows, [(i, w) for i, w in enumerate([14, 14, 10, 8, 10, 12, 12, 12, 20], start=1)], extra)


def build_rel_sheet() -> str:
    data = [("关系", "基础金额"), ("爷爷奶奶", 300), ("外公外婆", 300), ("叔伯姑姨", 200), ("舅舅阿姨", 200), ("兄弟姐妹", 100), ("朋友", 80)]
    rows = []
    for r, (a, b) in enumerate(data, start=1):
        rows.append([inline_str_cell(c_ref(r, 1), a, 1 if r == 1 else None), num_cell(c_ref(r, 2), b, 1 if r == 1 else None) if isinstance(b, int) else inline_str_cell(c_ref(r, 2), b, 1)])
    return sheet_xml("关系规则", rows, [(1, 14), (2, 12)], '<sheetProtection sheet="1"/>')


def build_age_sheet() -> str:
    data = [
        ("最小年龄", "最大年龄", "区间标签", "基础金额"),
        (0, 3, "0-3岁", 200),
        (4, 6, "4-6岁", 300),
        (7, 12, "7-12岁", 500),
        (13, 17, "13-17岁", 800),
        (18, 200, "18岁以上", 1000),
    ]
    rows = []
    for r, row_data in enumerate(data, start=1):
        row = []
        for c, v in enumerate(row_data, start=1):
            st = 1 if r == 1 else None
            if isinstance(v, int):
                row.append(num_cell(c_ref(r, c), v, st))
            else:
                row.append(inline_str_cell(c_ref(r, c), v, st))
        rows.append(row)
    return sheet_xml("年龄规则", rows, [(1, 10), (2, 10), (3, 12), (4, 12)], '<sheetProtection sheet="1"/>')


def build_settings_sheet() -> str:
    data = [
        ("参数", "值"),
        ("规则模式", "按关系"),
        ("总预算", 5000),
        ("金额封顶(单人)", 1000),
        ("四舍五入粒度", 10),
        ("", ""),
        ("红包面额", "100,50,20,10,5,1"),
    ]
    rows = []
    for r, (a, b) in enumerate(data, start=1):
        row = [inline_str_cell(c_ref(r, 1), a, 1 if r == 1 else None)]
        if isinstance(b, int):
            row.append(num_cell(c_ref(r, 2), b, 2 if r in [2, 3, 4, 5, 7] else None))
        else:
            row.append(inline_str_cell(c_ref(r, 2), b, 2 if r in [2, 3, 4, 5, 7] else (1 if r == 1 else None)))
        rows.append(row)
    extra = '''
<dataValidations count="2">
  <dataValidation type="list" allowBlank="0" sqref="B2"><formula1>"按关系,按年龄"</formula1></dataValidation>
  <dataValidation type="list" allowBlank="0" sqref="B5"><formula1>"1,10,50,100"</formula1></dataValidation>
</dataValidations>
<sheetProtection sheet="1"/>
'''
    return sheet_xml("设置", rows, [(1, 20), (2, 20)], extra)


def build_summary_sheet() -> str:
    rows = [
        [inline_str_cell("A1", "指标", 1), inline_str_cell("B1", "数值", 1), inline_str_cell("D1", "面额", 1), inline_str_cell("E1", "张数", 1), inline_str_cell("F1", "剩余", 1)],
        [inline_str_cell("A2", "总预算"), formula_cell("B2", "设置!B3")],
        [inline_str_cell("A3", "红包总额"), formula_cell("B3", "SUM(输入!H2:H201)"), num_cell("D3", 100), formula_cell("E3", "INT($B$3/D3)"), formula_cell("F3", "MOD($B$3,D3)")],
        [inline_str_cell("A4", "剩余预算"), formula_cell("B4", "B2-B3"), num_cell("D4", 50), formula_cell("E4", "INT(F3/D4)"), formula_cell("F4", "MOD(F3,D4)")],
        [inline_str_cell("A5", "红包总张数"), formula_cell("B5", "SUM(E3:E8)"), num_cell("D5", 20), formula_cell("E5", "INT(F4/D5)"), formula_cell("F5", "MOD(F4,D5)")],
        [num_cell("D6", 10), formula_cell("E6", "INT(F5/D6)"), formula_cell("F6", "MOD(F5,D6)")],
        [inline_str_cell("A7", "按关系统计"), num_cell("D7", 5), formula_cell("E7", "INT(F6/D7)"), formula_cell("F7", "MOD(F6,D7)")],
        [inline_str_cell("A8", "关系", 1), inline_str_cell("B8", "金额合计", 1), num_cell("D8", 1), formula_cell("E8", "INT(F7/D8)"), formula_cell("F8", "MOD(F7,D8)")],
    ]
    for r in range(9, 15):
        src = r - 7
        rows.append([formula_cell(f"A{r}", f"关系规则!A{src}"), formula_cell(f"B{r}", f"SUMIFS(输入!$H$2:$H$201,输入!$B$2:$B$201,A{r})")])

    extra = '''
<conditionalFormatting sqref="B4"><cfRule type="cellIs" dxfId="0" priority="1" operator="lessThan"><formula>0</formula></cfRule></conditionalFormatting>
<sheetProtection sheet="1"/>
'''
    return sheet_xml("汇总", rows, [(1, 14), (2, 14), (3, 2), (4, 10), (5, 10), (6, 10)], extra)


def build_guide_sheet() -> str:
    lines = [
        ("步骤", "说明"),
        ("1", "在“设置”中选择规则模式（按关系/按年龄）、预算、封顶和舍入粒度。"),
        ("2", "在“输入”中填写姓名、关系、年龄、人数、叠加倍数，系统自动计算每人金额和小计。"),
        ("3", "在“汇总”查看红包总额、剩余预算、面额拆分和按关系统计；剩余预算为负会高亮。"),
        ("4", "如需修改公式，请取消工作表保护。"),
    ]
    rows = []
    for r, (a, b) in enumerate(lines, start=1):
        rows.append([inline_str_cell(c_ref(r, 1), a, 1 if r == 1 else None), inline_str_cell(c_ref(r, 2), b, 1 if r == 1 else None)])
    return sheet_xml("使用说明", rows, [(1, 10), (2, 90)])


def write_xlsx(path: Path) -> None:
    workbook_xml = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="输入" sheetId="1" r:id="rId1"/>
    <sheet name="关系规则" sheetId="2" r:id="rId2"/>
    <sheet name="年龄规则" sheetId="3" r:id="rId3"/>
    <sheet name="设置" sheetId="4" r:id="rId4"/>
    <sheet name="汇总" sheetId="5" r:id="rId5"/>
    <sheet name="使用说明" sheetId="6" r:id="rId6"/>
  </sheets>
</workbook>'''

    styles_xml = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>
  <fills count="3">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF1F4E78"/><bgColor indexed="64"/></patternFill></fill>
  </fills>
  <borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="3">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="0" fontId="0" fillId="2" borderId="0" xfId="0" applyFill="1"/>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyProtection="1"><protection locked="0"/></xf>
  </cellXfs>
  <cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
  <dxfs count="1"><dxf><fill><patternFill patternType="solid"><fgColor rgb="FFFFC7CE"/></patternFill></fill></dxf></dxfs>
</styleSheet>'''

    with ZipFile(path, "w", compression=ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet3.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet4.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet5.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet6.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>''')
        z.writestr("_rels/.rels", '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>''')
        z.writestr("xl/workbook.xml", workbook_xml)
        z.writestr("xl/_rels/workbook.xml.rels", '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet3.xml"/>
  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet4.xml"/>
  <Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet5.xml"/>
  <Relationship Id="rId6" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet6.xml"/>
  <Relationship Id="rId7" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>''')
        z.writestr("xl/styles.xml", styles_xml)
        z.writestr("xl/worksheets/sheet1.xml", build_input_sheet())
        z.writestr("xl/worksheets/sheet2.xml", build_rel_sheet())
        z.writestr("xl/worksheets/sheet3.xml", build_age_sheet())
        z.writestr("xl/worksheets/sheet4.xml", build_settings_sheet())
        z.writestr("xl/worksheets/sheet5.xml", build_summary_sheet())
        z.writestr("xl/worksheets/sheet6.xml", build_guide_sheet())


if __name__ == "__main__":
    write_xlsx(OUT)
    print(f"已生成: {OUT.resolve()}")
