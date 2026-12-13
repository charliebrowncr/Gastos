"""Actualización diaria de facturas Canavida.

Uso: python3 scripts/actualizar_facturas.py <excel_anterior.xlsx> <nuevas.json> <fecha YYYY-MM-DD> <dir_salida>

- Reconstruye la hoja "Facturas por Mes" (agrupada por mes) agregando las facturas nuevas.
- Agrega las facturas pagadas a "Gastos Diarios" (columna H = "Auto Gmail").
- Genera el PDF "Canavida_Facturas_por_Mes_<fecha>.pdf" y el Excel "Canavida_Gastos_Facturas_<fecha>.xlsx".
"""
import json, sys, datetime as dt
from copy import copy
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

TC = 459
MESES = ["", "Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio", "Julio", "Agosto",
         "Septiembre", "Octubre", "Noviembre", "Diciembre"]
HDR = ['Fecha', 'Proveedor', 'Categoría', 'Descripción', 'Método de pago', 'Moneda',
       'Monto original', 'Monto (USD)', 'Nº consecutivo', 'Tipo', 'En Gastos Diarios', 'Archivo PDF']
EXCL = ("PreFactura", "Emitida por Canavida")
NEW_FILL = PatternFill("solid", fgColor="FFF2CC")


def leer_facturas(ws):
    recs = []
    for r in ws.iter_rows(min_row=4, values_only=True):
        if isinstance(r[0], dt.datetime):
            recs.append({"vals": list(r[:12]), "nuevo": False})
    return recs


def escribir_facturas(wb, recs, fecha):
    old = wb["Facturas por Mes"]
    idx = wb.sheetnames.index("Facturas por Mes")
    widths = {k: v.width for k, v in old.column_dimensions.items()}
    wb.remove(old)
    ws = wb.create_sheet("Facturas por Mes", idx)
    for k, w in widths.items():
        ws.column_dimensions[k].width = w
    ws["A1"] = "Facturas recibidas por correo (PDF) – organizadas por mes"
    ws["A1"].font = Font(bold=True, size=14)
    ws["A2"] = (f"Actualizado: {fecha:%d/%m/%Y} · Fuente: Gmail · Tipo de cambio usado para colones: ₡{TC} por $"
                " · Filas amarillas = nuevas hoy")
    recs.sort(key=lambda x: (x["vals"][0], str(x["vals"][1])))
    meses = sorted({(x["vals"][0].year, x["vals"][0].month) for x in recs})
    row = 4
    resumen = []
    for (y, m) in meses:
        items = [x for x in recs if (x["vals"][0].year, x["vals"][0].month) == (y, m)]
        for c in range(1, 13):
            ws.cell(row, c).fill = PatternFill("solid", fgColor="DDEBF7")
        ws.cell(row, 1, f"{MESES[m]} {y}").font = Font(bold=True, size=12)
        row += 1
        for c, h in enumerate(HDR, 1):
            cell = ws.cell(row, c, h)
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="1F4E78")
        row += 1
        first = row
        for x in items:
            for c, v in enumerate(x["vals"], 1):
                cell = ws.cell(row, c, v)
                if x["nuevo"]:
                    cell.fill = NEW_FILL
            ws.cell(row, 1).number_format = "dd/mm/yyyy"
            ws.cell(row, 7).number_format = "#,##0.00"
            ws.cell(row, 8).number_format = "#,##0.00"
            row += 1
        last = row - 1
        ws.cell(row, 7, "Total USD (sin pre-facturas):").font = Font(bold=True)
        ws.cell(row, 8, f'=SUMIFS(H{first}:H{last},J{first}:J{last},"<>PreFactura",J{first}:J{last},"<>Emitida por Canavida")')
        ws.cell(row, 8).font = Font(bold=True)
        ws.cell(row, 8).number_format = "$#,##0.00"
        tot = sum(float(x["vals"][7] or 0) for x in items if x["vals"][9] not in EXCL)
        resumen.append((f"{MESES[m]} {y}", len(items), tot, sum(1 for x in items if x["nuevo"])))
        row += 2
    ws.freeze_panes = "A4"
    return resumen


def agregar_gastos_diarios(wb, nuevos):
    g = wb["Gastos Diarios"]
    last = max(i for i in range(6, g.max_row + 1) if g.cell(i, 2).value)
    tpl = [g.cell(last, c) for c in range(1, 8)]
    r = last + 1
    for n in nuevos:
        if not n.get("gastos_diarios"):
            continue
        monto = n["monto_original"]
        f = f"={monto:.2f}/{TC}" if n["moneda"] == "CRC" else round(monto, 2)
        vals = [dt.datetime.fromisoformat(n["fecha"]), n["categoria"], n["descripcion"][:80],
                n["proveedor"], n["metodo"], f, n.get("gd_ref") or n["consecutivo"]]
        for c, v in enumerate(vals, 1):
            cell = g.cell(r, c, v)
            t = tpl[c - 1]
            cell.font, cell.border, cell.number_format, cell.alignment = copy(t.font), copy(t.border), t.number_format, copy(t.alignment)
        g.cell(r, 8, "Auto Gmail")
        r += 1


def generar_pdf(path, recs, resumen, fecha):
    from reportlab.lib.pagesizes import landscape, letter
    from reportlab.lib import colors
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
    ss = getSampleStyleSheet()
    sm = ParagraphStyle("sm", parent=ss["Normal"], fontSize=7, leading=8.5)
    doc = SimpleDocTemplate(path, pagesize=landscape(letter), leftMargin=24, rightMargin=24, topMargin=24, bottomMargin=24)
    el = [Paragraph("Canavida – Facturas recibidas por correo (PDF) organizadas por mes", ss["Title"]),
          Paragraph(f"Actualizado: {fecha:%d/%m/%Y} · Fuente: Gmail · TC {TC} CRC por US$ · Filas resaltadas = nuevas hoy", ss["Normal"]),
          Spacer(1, 8)]
    data = [["Mes", "Documentos", "Nuevos hoy", "Total USD"]] + [[m, n, k, f"{t:,.2f}"] for m, n, t, k in resumen]
    data.append(["TOTAL", sum(x[1] for x in resumen), sum(x[3] for x in resumen), f"{sum(x[2] for x in resumen):,.2f}"])
    t = Table(data, colWidths=[160, 80, 80, 100])
    t.setStyle(TableStyle([("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1F4E78")), ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                           ("FONTNAME", (0, -1), (-1, -1), "Helvetica-Bold"), ("ALIGN", (1, 0), (-1, -1), "RIGHT"),
                           ("GRID", (0, 0), (-1, -1), 0.3, colors.grey)]))
    el += [t, Spacer(1, 14)]
    for (mes, n, tot, _) in resumen:
        el.append(Paragraph(mes, ss["Heading2"]))
        rows = [["Fecha", "Proveedor", "Categoría", "Descripción", "Método", "Mon.", "Monto orig.", "USD", "Nº consecutivo", "Tipo"]]
        hl = []
        for x in recs:
            v = x["vals"]
            if f"{MESES[v[0].month]} {v[0].year}" != mes:
                continue
            rows.append([v[0].strftime("%d/%m"), Paragraph(str(v[1] or "")[:60], sm), Paragraph(str(v[2] or ""), sm),
                         Paragraph(str(v[3] or "")[:90], sm), Paragraph(str(v[4] or ""), sm), v[5] or "",
                         f"{float(v[6]):,.2f}" if v[6] not in (None, "") else "", f"{float(v[7]):,.2f}" if v[7] not in (None, "") else "",
                         str(v[8] or ""), Paragraph(str(v[9] or ""), sm)])
            if x["nuevo"]:
                hl.append(len(rows) - 1)
        rows.append(["", "", "", "", "", "", "Total USD", f"{tot:,.2f}", "", ""])
        tb = Table(rows, colWidths=[34, 110, 80, 150, 70, 30, 62, 52, 105, 72], repeatRows=1)
        sty = [("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1F4E78")), ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
               ("FONTSIZE", (0, 0), (-1, -1), 7), ("VALIGN", (0, 0), (-1, -1), "TOP"), ("ALIGN", (6, 1), (7, -1), "RIGHT"),
               ("LINEBELOW", (0, 0), (-1, -2), 0.25, colors.lightgrey), ("FONTNAME", (6, -1), (7, -1), "Helvetica-Bold")]
        sty += [("BACKGROUND", (0, i), (-1, i), colors.HexColor("#FFF2CC")) for i in hl]
        tb.setStyle(TableStyle(sty))
        el += [tb, Spacer(1, 10)]
    doc.build(el)


def main():
    prev, nuevas_json, fecha, out = sys.argv[1:5]
    fecha = dt.date.fromisoformat(fecha)
    nuevos = json.load(open(nuevas_json, encoding="utf-8"))
    wb = openpyxl.load_workbook(prev)
    recs = leer_facturas(wb["Facturas por Mes"])
    existentes = {str(x["vals"][8]) for x in recs if x["vals"][8]} | {str(x["vals"][11]) for x in recs if x["vals"][11]}
    for n in nuevos:
        if n["consecutivo"] in existentes or n["archivo"] in existentes:
            print("Duplicado, se omite:", n["proveedor"], n["consecutivo"])
            continue
        usd = round(n["monto_original"] / TC, 2) if n["moneda"] == "CRC" else round(n["monto_original"], 2)
        n["usd"] = usd
        recs.append({"nuevo": True, "vals": [dt.datetime.fromisoformat(n["fecha"]), n["proveedor"], n["categoria"], n["descripcion"],
                     n["metodo"], n["moneda"], n["monto_original"], usd, n["consecutivo"], n["tipo"],
                     "Agregada" if n.get("gastos_diarios") else n.get("en_gd_texto", "No"), n["archivo"]]})
    resumen = escribir_facturas(wb, recs, fecha)
    agregar_gastos_diarios(wb, nuevos)
    xlsx = f"{out}/Canavida_Gastos_Facturas_{fecha}.xlsx"
    pdf = f"{out}/Canavida_Facturas_por_Mes_{fecha}.pdf"
    wb.save(xlsx)
    generar_pdf(pdf, recs, resumen, fecha)
    for m in resumen:
        print(m)
    print(xlsx, pdf)


if __name__ == "__main__":
    main()
