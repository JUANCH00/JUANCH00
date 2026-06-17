"""Genera Rutina_Gimnasio.xlsx a partir de la rutina de Juan Esteban.

Vuelve a correr este script si cambias ejercicios, series o reps:
    python3 generate_excel.py
"""
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import get_column_letter

COLORS = {
    "back": {"header": "1F4E78", "fill": "D9E2F3"},
    "chest": {"header": "C00000", "fill": "FCE4D6"},
    "legs": {"header": "375623", "fill": "E2EFDA"},
}

THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
LOG_ROWS = 20  # filas en blanco por ejercicio para ir anotando fecha a fecha

DAYS = [
    {
        "sheet": "Dia 1 Espalda-Biceps A",
        "title": "DIA 1 - ESPALDA Y BICEPS (A)",
        "color": "back",
        "exercises": [
            ("Jalon al pecho", 3, "8-12", ""),
            ("Remo cerrado en polea", 3, "8-12", ""),
            ("Pullover", 3, "10-15", ""),
            ("Curl spider", 3, "10-15", ""),
            ("Curl inclinado (banco inclinado)", 3, "10-15", ""),
            ("Curl martillo", 2, "10-15", ""),
            ("Antebrazo (tu ejercicio)", 3, "12-15", "Anota aqui el ejercicio de antebrazo que ya usas"),
        ],
    },
    {
        "sheet": "Dia 2 Pecho A",
        "title": "DIA 2 - PECHO (A)",
        "color": "chest",
        "exercises": [
            ("Press inclinado", 3, "8-12", ""),
            ("Press plano en maquina", 3, "8-12", ""),
            ("Peck deck (aperturas en maquina)", 3, "10-15", ""),
            ("Hombro lateral en polea", 3, "12-15", "Dropset en la ultima serie"),
            ("Posterior en polea (deltoide posterior)", 3, "12-15", ""),
            ("Press frances", 3, "10-15", ""),
            ("Jalon de triceps en polea (pulldown)", 3, "10-15", ""),
        ],
    },
    {
        "sheet": "Dia 3 Pierna Quads",
        "title": "DIA 3 - PIERNA (ENFOQUE CUADRICEPS)",
        "color": "legs",
        "exercises": [
            ("Hack squat", 3, "8-12", ""),
            ("Peso muerto", 3, "8-12", "Ver nota del entrenador en Portada"),
            ("Leg extension", 3, "12-15", ""),
            ("Abductores (maquina)", 3, "12-15", ""),
            ("Crunch en polea (abdomen)", 3, "12-15", ""),
        ],
    },
    {
        "sheet": "Dia 5 Espalda-Biceps B",
        "title": "DIA 5 - ESPALDA Y BICEPS (B)",
        "color": "back",
        "exercises": [
            ("Jalon al pecho unilateral", 3, "8-12", ""),
            ("Remo en barra cerrado", 3, "8-12", ""),
            ("Pullover", 3, "10-15", ""),
            ("Curl spider", 3, "10-15", ""),
            ("Curl declinado (banco Scott/declinado)", 3, "10-15", ""),
            ("Curl martillo", 2, "10-15", ""),
            ("Antebrazo (tu ejercicio)", 3, "12-15", "Anota aqui el ejercicio de antebrazo que ya usas"),
        ],
    },
    {
        "sheet": "Dia 6 Pecho B",
        "title": "DIA 6 - PECHO (B)",
        "color": "chest",
        "exercises": [
            ("Peck fly en polea (aperturas polea)", 3, "10-15", ""),
            ("Pecho inferior en polea (cruce alto-bajo)", 3, "10-15", ""),
            ("Fondos para pecho (dips)", 3, "8-12", ""),
            ("Laterales con mancuerna", 3, "12-15", ""),
            ("Press militar con mancuerna", 3, "8-12", ""),
            ("Press frances", 3, "10-15", ""),
            ("Tricep pushdown (jalon triceps en polea)", 3, "10-15", ""),
        ],
    },
    {
        "sheet": "Dia 7 Pierna Femoral",
        "title": "DIA 7 - PIERNA (ENFOQUE FEMORAL)",
        "color": "legs",
        "exercises": [
            ("Prensa", 3, "8-12", ""),
            ("Hip Thrust", 3, "8-12", 'Nombre corregido (antes "Hip Trust")'),
            ("Sentadilla bulgara", 3, "8-12", ""),
            ("Curl femoral acostado (maquina)", 3, "12-15", ""),
            ("Elevacion de piernas (abdomen)", 3, "12-15", ""),
        ],
    },
]


def style_header_row(ws, row, n_cols, color_hex):
    fill = PatternFill("solid", fgColor=color_hex)
    font = Font(color="FFFFFF", bold=True)
    for c in range(1, n_cols + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = fill
        cell.font = font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER


def build_day_sheet(wb, day):
    ws = wb.create_sheet(day["sheet"])
    colors = COLORS[day["color"]]

    ws.merge_cells("A1:I1")
    title_cell = ws["A1"]
    title_cell.value = day["title"]
    title_cell.font = Font(size=14, bold=True, color="FFFFFF")
    title_cell.fill = PatternFill("solid", fgColor=colors["header"])
    title_cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 26

    row = 3
    for name, sets, reps, note in day["exercises"]:
        ws.cell(row=row, column=1, value=name).font = Font(bold=True, size=12)
        ws.cell(row=row, column=2, value=f"{sets} series").font = Font(italic=True)
        ws.cell(row=row, column=3, value=f"{reps} reps").font = Font(italic=True)
        if note:
            note_cell = ws.cell(row=row, column=5, value=note)
            note_cell.font = Font(italic=True, color="806000")
        row += 1

        headers = ["Fecha"]
        for s in range(1, sets + 1):
            headers += [f"Serie {s} Peso (kg)", f"Serie {s} Reps"]
        headers += ["RIR", "Notas"]
        for idx, h in enumerate(headers, start=1):
            ws.cell(row=row, column=idx, value=h)
        style_header_row(ws, row, len(headers), colors["header"])
        header_row_idx = row
        row += 1

        rir_col = 2 * sets + 2
        first_log_row = row
        for _ in range(LOG_ROWS):
            for c in range(1, len(headers) + 1):
                ws.cell(row=row, column=c).border = BORDER
            row += 1
        last_log_row = row - 1

        dv = DataValidation(type="list", formula1='"0,1,2,3,4,5+"', allow_blank=True)
        ws.add_data_validation(dv)
        col_letter = get_column_letter(rir_col)
        dv.add(f"{col_letter}{first_log_row}:{col_letter}{last_log_row}")

        row += 1  # spacer

    ws.column_dimensions["A"].width = 28
    for col in range(2, 8):
        ws.column_dimensions[get_column_letter(col)].width = 15
    ws.column_dimensions["H"].width = 10
    ws.column_dimensions["I"].width = 32
    ws.freeze_panes = "A2"
    return ws


def section_header(ws, row, text, span="A:I"):
    start_col, end_col = span.split(":")
    ws.merge_cells(f"{start_col}{row}:{end_col}{row}")
    cell = ws[f"{start_col}{row}"]
    cell.value = text
    cell.font = Font(size=12, bold=True, color="FFFFFF")
    cell.fill = PatternFill("solid", fgColor="404040")
    cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 22
    return row + 1


def paragraph(ws, row, text, span="A:I", bold=False):
    start_col, end_col = span.split(":")
    ws.merge_cells(f"{start_col}{row}:{end_col}{row}")
    cell = ws[f"{start_col}{row}"]
    cell.value = text
    cell.font = Font(bold=bold)
    cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True, indent=1)
    ws.row_dimensions[row].height = 18
    return row + 1


def build_portada(wb):
    ws = wb.active
    ws.title = "Portada"

    ws.merge_cells("A1:I1")
    ws["A1"] = "RUTINA DE GIMNASIO - JUAN ESTEBAN"
    ws["A1"].font = Font(size=16, bold=True, color="FFFFFF")
    ws["A1"].fill = PatternFill("solid", fgColor="1F4E78")
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 30

    row = 2
    row = paragraph(ws, row, "Split de 8 dias - Enfoque hipertrofia (8-15 repeticiones)", bold=True)
    row += 1

    row = section_header(ws, row, "RESUMEN DEL CICLO (8 DIAS, SE REPITE DESDE EL DIA 1)")
    table_header_row = row
    for idx, h in enumerate(["Dia", "Enfoque", "Hoja"], start=1):
        ws.cell(row=row, column=idx, value=h)
    style_header_row(ws, row, 3, "1F4E78")
    row += 1

    summary_rows = [
        ("Dia 1", "Espalda y biceps (A)", "Dia 1 Espalda-Biceps A"),
        ("Dia 2", "Pecho (A)", "Dia 2 Pecho A"),
        ("Dia 3", "Pierna - enfoque cuadriceps", "Dia 3 Pierna Quads"),
        ("Dia 4", "Descanso", "-"),
        ("Dia 5", "Espalda y biceps (B)", "Dia 5 Espalda-Biceps B"),
        ("Dia 6", "Pecho (B)", "Dia 6 Pecho B"),
        ("Dia 7", "Pierna - enfoque femoral", "Dia 7 Pierna Femoral"),
        ("Dia 8", "Descanso", "-"),
    ]
    for d, enfoque, hoja in summary_rows:
        ws.cell(row=row, column=1, value=d).border = BORDER
        ws.cell(row=row, column=2, value=enfoque).border = BORDER
        ws.cell(row=row, column=3, value=hoja).border = BORDER
        row += 1
    row += 1

    row = section_header(ws, row, "COMO REGISTRAR TU ENTRENO")
    for line in [
        "Cada ejercicio tiene su propia mini-tabla. Cada vez que entrenes, agrega una fila nueva con la fecha y anota el peso y las repeticiones reales de cada serie.",
        "RIR = Repeticiones En Reserva: cuantas repeticiones mas sentiste que podias haber hecho antes de fallar. 0 = fallo total, 1 = una rep mas en reserva, 2 = dos reps mas... 5+ = muy lejos del fallo.",
        "Para hipertrofia, busca que la mayoria de tus series queden en RIR 1-3. Deja RIR 0-1 solo para la ultima serie de aislamiento o para dropsets.",
    ]:
        row = paragraph(ws, row, "- " + line)
    row += 1

    row = section_header(ws, row, "RANGOS DE REPETICIONES USADOS")
    for line in [
        "Compuestos / multiarticulares (jalon, remo, press, hack squat, peso muerto, prensa, hip thrust, fondos, press militar): 8-12 reps.",
        "Aislamiento / maquina (curl, pullover, peck fly, laterales, posterior, extension, abductores, antebrazo, abdomen, curl femoral, triceps): 12-15 reps.",
        "Techo general de 15 repeticiones, como pediste.",
    ]:
        row = paragraph(ws, row, "- " + line)
    row += 1

    row = section_header(ws, row, "NOTAS DEL ENTRENADOR")
    for line in [
        'Corregi "Hip Trust" a "Hip Thrust" (empuje de cadera); es el nombre correcto del ejercicio.',
        "En el dia de cuadriceps incluiste peso muerto, que en realidad recluta mas cadena posterior (gluteo/femoral) que cuadriceps. Lo deje igual porque ya estaba en tu plan; si quieres el dia 100% cuadriceps, puedo cambiarlo por sentadilla bulgara extra, sentadilla hack inversa o zancadas.",
        "En 'antebrazo' deje el nombre en blanco (3 series x 12-15 reps) para que pongas el ejercicio que ya usas.",
        "Para 'abdomen' agregue Crunch en polea (dia cuadriceps) y Elevacion de piernas (dia femoral) para variar el estimulo entre los dos dias de pierna; cambialos si prefieres otros.",
        "Unifique 'tricep pulldown' y 'tricep pushdown' como el mismo movimiento (jalon de triceps en polea); avisame si en tu rutina son variantes distintas.",
        "El 'hombro lateral en polea' del dia de pecho A quedo marcado con dropset en la ultima serie; usa la columna Notas para anotar el peso de cada caida si quieres el detalle.",
    ]:
        row = paragraph(ws, row, "- " + line)

    ws.column_dimensions["A"].width = 14
    ws.column_dimensions["B"].width = 26
    ws.column_dimensions["C"].width = 26
    for col in "DEFGHI":
        ws.column_dimensions[col].width = 14


def main():
    wb = openpyxl.Workbook()
    build_portada(wb)
    for day in DAYS:
        build_day_sheet(wb, day)
    out_path = "Rutina_Gimnasio.xlsx"
    wb.save(out_path)
    print(f"Generado {out_path}")


if __name__ == "__main__":
    main()
