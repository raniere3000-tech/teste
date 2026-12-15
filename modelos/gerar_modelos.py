"""Gera os modelos de preenchimento do painel Metas 2026 (um Excel e um Word por indicador).

Uso:  python modelos/gerar_modelos.py
Monta um modelo de Excel e um de Word com marcas {{...}} (o Word usa o cabeçalho e o
rodapé de modelos/base-relatorio.docx) e grava os dois, em base64, dentro de metas.html,
entre /*MODELOS-INICIO*/ e /*MODELOS-FIM*/. O painel troca as marcas pelos dados de
cada indicador e grava os arquivos nas subpastas; não depende de rede nem do site.

O painel lê o resultado do ano na célula Mensal!C24 da planilha. Não mude essa posição
sem mudar também CELULA_RESULTADO em metas.html.
"""
import json
import re
from copy import deepcopy
from pathlib import Path

import docx
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation

RAIZ = Path(__file__).resolve().parent.parent
SAIDA = RAIZ / "modelos"
VERSAO_MODELO = "3"

# paleta Águas do Rio
MARINHO, AZUL, AZUL_CLARO, TINT, ZEBRA, LINHA = "1A2740", "394D73", "49668C", "E7F0F6", "F7FAFC", "DBE4EC"
EDITAVEL, EDITAVEL_BORDA = "FFF8E1", "E0C070"

MESES = ["janeiro", "fevereiro", "março", "abril", "maio", "junho", "julho", "agosto",
         "setembro", "outubro", "novembro", "dezembro"]
SOMA = {"R$ MM", "economias", "iniciativas", "clientes", "imóveis", "objetivos cumpridos"}


def carregar():
    s = (RAIZ / "metas.html").read_text(encoding="utf-8")
    return json.loads(re.search(r"const DATA\s*=\s*(\{.*?\});\s*\n", s, re.S).group(1))


def agregacao(un):
    if un in SOMA:
        return "SUM", "soma dos meses (Jan a Dez)"
    if un.startswith("concluído"):
        return "MAX", "1 se concluído em algum mês"
    return "AVERAGE", "média dos meses preenchidos"


def fmt_num(un):
    return "#,##0" if un in {"economias", "clientes", "imóveis", "iniciativas", "objetivos cumpridos"} else "#,##0.00"


def nf(v):
    s = f"{v:,.2f}".rstrip("0").rstrip(".") if isinstance(v, float) and v != int(v) else f"{int(v):,}"
    return s.replace(",", "X").replace(".", ",").replace("X", ".")


# ---------------- Excel ----------------
# O painel troca as marcas {{...}} e os números-sentinela por indicador:
#   987654321 = alvo, 111111 = sentido (1 ou -1), 222222 = cálculo do ano (1 soma, 2 média, 3 máximo),
#   555555 = escala (1 nenhuma, 2 R$ MM: valor em reais vira milhões, 3 %: fração 0,778 vira 77,8,
#            4 reais: a planilha trabalha em R$ e valor digitado em milhões, abaixo de 1.000, vira reais),
#   G4 = versão deste modelo (o painel troca planilhas vazias de versão mais antiga),
#   333333 / 444444 = alvo e peso da linha-modelo da aba "Cargos e metas" (linha 2, copiada por cargo).
def gerar_xlsx(destino):
    wb = Workbook()
    ws = wb.active
    ws.title = "Mensal"
    fino = Side(style="thin", color=LINHA)
    borda = Border(left=fino, right=fino, top=fino, bottom=fino)
    edit_b = Side(style="dashed", color=EDITAVEL_BORDA)
    borda_edit = Border(left=edit_b, right=edit_b, top=edit_b, bottom=edit_b)
    cab = PatternFill("solid", fgColor=MARINHO)
    ed = PatternFill("solid", fgColor=EDITAVEL)
    branco = Font(name="Calibri", bold=True, color="FFFFFF")
    nfmt = "[>=1000]#,##0.00;[<=-1000]-#,##0.00;#,##0.00#"
    agg = "CHOOSE($G$2,SUM({r}),AVERAGE({r}),MAX({r}))"

    ws.merge_cells("A1:F1")
    ws["A1"] = "Planilha mensal · {{NOME}}"
    ws["A1"].font = Font(name="Calibri", bold=True, size=14, color="FFFFFF")
    ws["A1"].fill = cab
    ws["A1"].alignment = Alignment(vertical="center", wrap_text=True)
    ws.row_dimensions[1].height = 36
    ws.merge_cells("A2:F2")
    ws["A2"] = "Águas do Rio · Superintendência Interior · Plano de metas 2026 · preencha só as células amarelas"
    ws["A2"].font = Font(name="Calibri", italic=True, color=AZUL_CLARO)
    info = [("Indicador", "{{NOME}}"), ("Unidade", "{{UNTXT}}"), ("Meta anual (alvo)", 987654321),
            ("Sentido", "{{SENTIDO}}"), ("Resultado do ano", "{{AGGTXT}}")]
    for k, (a, b) in enumerate(info, start=4):
        ws.cell(k, 1, a).font = Font(name="Calibri", bold=True, color=MARINHO)
        c = ws.cell(k, 2, b)
        ws.merge_cells(start_row=k, start_column=2, end_row=k, end_column=6)
        c.alignment = Alignment(horizontal="left", wrap_text=True)
        if isinstance(b, int):
            c.number_format = nfmt
    ws["G1"], ws["G2"], ws["G3"], ws["G4"] = 111111, 222222, 555555, int(VERSAO_MODELO)
    ws.column_dimensions["G"].hidden = True
    ws.column_dimensions["H"].hidden = True
    conv = ('CHOOSE($G$3,{c},IF(ABS({c})>=1000,{c}/1000000,{c}),IF(AND({c}<>0,ABS({c})<=1.5,$B$6>=10),{c}*100,{c}),'
            'IF(AND({c}<>0,ABS({c})<1000),{c}*1000000,{c}))')

    for j, h in enumerate(["Mês", "Meta do mês", "Realizado", "Realizado na unidade da meta ({{UN}})", "% de atingimento", "Fonte / observação"], start=1):
        c = ws.cell(9, j, h)
        c.font, c.fill, c.border = branco, cab, borda
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[9].height = 44
    for i, m in enumerate(MESES):
        r = 10 + i
        ws.cell(r, 1, f"{m}/2026").border = borda
        ws.cell(r, 2, "=IF($G$2=1,$B$6/12,$B$6)")
        for col in (2, 3, 6):
            c = ws.cell(r, col)
            c.fill, c.border = ed, borda_edit
            if col != 6:
                c.number_format = nfmt
        c = ws.cell(r, 4, f'=IF(C{r}="","",' + conv.format(c=f"C{r}") + ")")
        c.number_format, c.border = nfmt, borda
        ws.cell(r, 8, f'=IF(B{r}="","",' + conv.format(c=f"B{r}") + ")")
        c = ws.cell(r, 5, f'=IF(OR(H{r}="",D{r}="",H{r}=0,D{r}=0),"",IF($G$1<0,H{r}/D{r},D{r}/H{r}))')
        c.number_format, c.border = "0.0%", borda
        if i % 2:
            for col in (1, 4, 5):
                ws.cell(r, col).fill = PatternFill("solid", fgColor=ZEBRA)
    tot = PatternFill("solid", fgColor=TINT)
    ws.cell(22, 1, "{{TOTLABEL}}")
    for col, L in ((2, "H"), (4, "D")):
        ws.cell(22, col, f'=IF(COUNT({L}10:{L}21)=0,"",' + agg.format(r=f"{L}10:{L}21") + ")").number_format = nfmt
    ws.cell(22, 5, '=IF(OR(B22="",D22="",B22=0,D22=0),"",IF($G$1<0,B22/D22,D22/B22))').number_format = "0.0%"
    for col in range(1, 7):
        c = ws.cell(22, col)
        c.fill, c.border = tot, borda
        c.font = Font(name="Calibri", bold=True, color=MARINHO)

    ws["A24"] = "RESULTADO DO ANO (vai para o painel)"
    ws.merge_cells("A24:B24")
    ws["A24"].font = Font(name="Calibri", bold=True, color="FFFFFF")
    ws["A24"].fill = cab
    ws["A24"].alignment = Alignment(vertical="center")
    ws["C24"] = '=IF(COUNT(D10:D21)=0,"",' + agg.format(r="D10:D21") + ")"
    ws["C24"].number_format = nfmt
    ws["C24"].font = Font(name="Calibri", bold=True, size=13, color=MARINHO)
    ws["C24"].fill, ws["C24"].border = ed, borda_edit
    ws["D24"] = '=IF(C24="","",IF(OR(C24=0,$B$6=0),"",IF($G$1<0,$B$6/C24,C24/$B$6)))'
    ws["D24"].number_format = "0.0%"
    ws["D24"].font = Font(name="Calibri", bold=True, color=MARINHO)
    ws.row_dimensions[24].height = 24
    ws.merge_cells("A25:F27")
    ws["A25"] = ("A meta do mês já vem preenchida ({{METAMES}}); troque se a meta do mês for outra. "
                 "A coluna D põe o realizado na unidade da meta ({{UN}}){{CONVTXT}}. "
                 "A célula C24 já calcula o resultado ({{AGGTXT}}). Se o resultado oficial do ano for outro "
                 "(por exemplo, total arrecadado ÷ total faturado), apague a fórmula e digite o valor em C24. "
                 "Salve o arquivo com o mesmo nome nesta pasta: o painel lê C24 ao clicar em \"Atualizar da pasta\".")
    ws["A25"].font = Font(name="Calibri", italic=True, size=9, color=AZUL_CLARO)
    ws["A25"].alignment = Alignment(wrap_text=True, vertical="top")
    ws.row_dimensions[25].height = 22
    dv = DataValidation(type="decimal", operator="between", formula1="-1000000000", formula2="1000000000",
                        showErrorMessage=True, errorTitle="Só números", error="Digite apenas o número, sem texto.")
    dv.add("B10:C21")
    dv.add("C24")
    ws.add_data_validation(dv)
    for col, w in zip("ABCDEF", (20, 16, 16, 20, 14, 40)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A10"
    ws.sheet_view.showGridLines = False
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True

    w2 = wb.create_sheet("Cargos e metas")
    for j, h in enumerate(["Cargo", "Pessoa", "Meta", "Descrição da meta", "Como", "Alvo", "Peso"], start=1):
        c = w2.cell(1, j, h)
        c.font, c.fill, c.border = branco, cab, borda
    for j, v in enumerate(["{{R_CARGO}}", "{{R_PESSOA}}", "{{R_C}}", "{{R_T}}", "{{R_COMO}}", 333333, 444444], start=1):
        c = w2.cell(2, j, v)
        c.border = borda
        c.alignment = Alignment(wrap_text=True, vertical="top")
    w2.cell(2, 6).number_format = nfmt
    w2.cell(2, 7).number_format = "0%"
    for col, w in zip("ABCDEFG", (30, 18, 7, 50, 50, 10, 8)):
        w2.column_dimensions[col].width = w
    w2.freeze_panes = "A2"
    wb.calculation.fullCalcOnLoad = True
    wb.properties.creator = "Painel Metas 2026"
    wb.save(destino)


# ---------------- Word ----------------
def sombrear(cell, cor):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), cor)
    tcPr.append(shd)


def bordas(tabela):
    tblPr = tabela._tbl.tblPr
    b = OxmlElement("w:tblBorders")
    for lado in ("top", "left", "bottom", "right", "insideH", "insideV"):
        e = OxmlElement(f"w:{lado}")
        e.set(qn("w:val"), "single")
        e.set(qn("w:sz"), "4")
        e.set(qn("w:color"), "BFCCD9")
        b.append(e)
    tblPr.append(b)


def tabela(doc, cabec, linhas, larguras, altura=None):
    t = doc.add_table(rows=1 + len(linhas), cols=len(cabec))
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    bordas(t)
    for j, h in enumerate(cabec):
        c = t.rows[0].cells[j]
        c.text = ""
        r = c.paragraphs[0].add_run(h)
        r.bold, r.font.size = True, Pt(10)
        r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        sombrear(c, MARINHO)
    for i, lin in enumerate(linhas, start=1):
        for j, v in enumerate(lin):
            c = t.rows[i].cells[j]
            c.text = ""
            r = c.paragraphs[0].add_run(str(v))
            r.font.size = Pt(10)
            if i % 2 == 0:
                sombrear(c, ZEBRA)
        if altura:
            t.rows[i].height = altura
    for row in t.rows:
        for j, w in enumerate(larguras):
            row.cells[j].width = w
    return t


def rotulo(doc, txt, valor=None, cinza=False):
    p = doc.add_paragraph()
    r = p.add_run(txt)
    r.bold = True
    r.font.color.rgb = RGBColor.from_string(MARINHO)
    if valor is not None:
        r2 = p.add_run(" " + valor)
        if cinza:
            r2.font.color.rgb = RGBColor(0x94, 0xA3, 0xB8)
            r2.italic = True
    return p


def gerar_docx(destino):
    # marcas: {{NOME}} {{META}} {{ALVOTXT}}; linha da tabela de cargos com {{R_...}} (copiada por cargo);
    # parágrafos {{COMO}} e {{AFERICAO}} (copiados por item).
    doc = docx.Document(SAIDA / "base-relatorio.docx")
    p = doc.add_paragraph("Rio de Janeiro, ____ de ______________ de 2026.")
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    doc.add_heading("RELATÓRIO DE EVIDÊNCIA DA PLR", level=1)
    rotulo(doc, "INDICADOR:", "{{NOME}}")
    rotulo(doc, "META:", "{{META}}")
    tabela(doc, ["Cargo", "Meta", "Descrição", "Alvo"], [["{{R_CARGO}}", "{{R_C}}", "{{R_T}}", "{{R_ALVO}}"]],
           [Cm(4.2), Cm(1.3), Cm(9.5), Cm(2)])
    rotulo(doc, "COMO:")
    doc.add_paragraph("{{COMO}}")
    doc.add_heading("Evidência", level=1)
    rotulo(doc, "Link / referência:", "cole aqui o link do Power BI, Tableau ou o nome do relatório", cinza=True)
    rotulo(doc, "Aferição:", "{{AFERICAO}}")
    doc.add_heading("Resultado mensal", level=1)
    doc.add_paragraph("Copie os valores da planilha mensal desta pasta (Preencher - planilha mensal.xlsx).")
    t = tabela(doc, ["Mês", "Meta do mês", "Realizado", "% de atingimento"],
               [[f"{m}/2026", "", "", ""] for m in MESES] + [["Total / acumulado", "", "", ""]],
               [Cm(4.5), Cm(4), Cm(4), Cm(4)])
    for c in t.rows[-1].cells:
        sombrear(c, TINT)
        for r in c.paragraphs[0].runs:
            r.bold = True
    doc.add_paragraph()
    tabela(doc, ["Meta (orçado)", "Realizado", "%"], [["{{ALVOTXT}}", "", ""]], [Cm(5.5), Cm(5.5), Cm(5.5)])
    doc.add_heading("Justificativa", level=1)
    doc.add_paragraph("Escreva, mês a mês, o que explica o resultado: ações feitas, o que ajudou e o que atrapalhou.")
    tabela(doc, ["Mês", "Justificativa"], [[f"{m}/2026", ""] for m in MESES], [Cm(3.2), Cm(13.8)], altura=Cm(1.2))
    doc.add_paragraph()
    rotulo(doc, "Justificativa do resultado do ano:")
    doc.add_paragraph("")
    doc.core_properties.title = "Relatório de evidência da PLR"
    doc.save(destino)


def main():
    import base64
    import tempfile
    tmp = Path(tempfile.mkdtemp())
    gerar_xlsx(tmp / "m.xlsx")
    gerar_docx(tmp / "m.docx")
    b = {k: base64.b64encode((tmp / f"m.{k}").read_bytes()).decode() for k in ("xlsx", "docx")}
    html = RAIZ / "metas.html"
    s = html.read_text(encoding="utf-8")
    novo = "/*MODELOS-INICIO*/const MODELOS_B64 = " + json.dumps(b) + ";/*MODELOS-FIM*/"
    s2, n = re.subn(r"/\*MODELOS-INICIO\*/.*?/\*MODELOS-FIM\*/", lambda m: novo, s, flags=re.S)
    if n != 1:
        raise SystemExit("marcadores /*MODELOS-INICIO*/ ... /*MODELOS-FIM*/ não encontrados em metas.html")
    html.write_text(s2, encoding="utf-8")
    print("modelos gravados em metas.html:", {k: len(v) for k, v in b.items()}, "caracteres base64")


if __name__ == "__main__":
    main()
