"""Genera las fichas por cliente (Excel + PDF) y el resumen de aporte ante El Niño
DIRECTAMENTE desde salidas/ice_real.json. No requiere las bases crudas ni los módulos de modelado.

Uso:  python generar_fichas.py [--salidas salidas]
Salida: salidas/entregables/ICE360_entregables.xlsx  y  fichas_clientes.pdf
"""
import argparse, json, os
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from reportlab.lib import colors
from reportlab.lib.pagesizes import letter
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import cm
from reportlab.platypus import PageBreak, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

SUB = ['Eficiencia estructural', 'Gestión de la punta', 'Respuesta a El Niño', 'Previsibilidad', 'Salud técnica']
USOS = ['Carga permanente', 'Noche', 'Mañana', 'Día', 'Punta (6–9 p. m.)']
NOM_EXTRA = {'MANTENER': 'Mantener y monitorear'}


def cargar(sal):
    with open(os.path.join(sal, 'ice_real.json'), encoding='utf-8') as f:
        return json.load(f)


def nombre(J, cod):
    return NOM_EXTRA.get(cod) or J['productos'].get(cod, {}).get('nombre', cod)


def cuantificar(J, h):
    """kWh y COP del ahorro estimado; separa energía activa y reactiva."""
    tarifa = J['tarifa']
    m = J['impacto']['supuestos']['MESES_EP']
    kwh, cop = h['imp']['kwh_anio'], h['imp']['cop_anio']
    cop_activa = kwh * tarifa
    return {'kwh_anio': kwh, 'kwh_episodio': kwh * m / 12, 'cop_anio': cop,
            'cop_activa': cop_activa, 'cop_reactiva': max(cop - cop_activa, 0.0), 'w_punta': h['imp']['kw_punta'] * 1000}


def justificacion(J, h, q):
    """Explica en palabras cómo se cuantifica (o por qué no se cuantifica) el ahorro de cada cliente."""
    rec, t = h['rec'], J['tarifa']
    if q['kwh_anio'] > 0 and q['cop_reactiva'] > 100:
        return (f"Ahorro de energía activa de {q['kwh_anio']:,.0f} kWh/año a {t:,.1f} COP/kWh (${q['cop_activa']:,.0f}) "
                f"más ${q['cop_reactiva']:,.0f}/año por evitar energía reactiva.")
    if q['kwh_anio'] > 0:
        return f"Ahorro de energía activa de {q['kwh_anio']:,.0f} kWh/año a la tarifa observada de {t:,.1f} COP/kWh."
    if rec == 'EPM_A_TU_PUERTA':
        return (f"El beneficio es evitar el cargo por energía reactiva (${q['cop_anio']:,.0f}/año, tras corregir el factor de potencia "
                "con servicio técnico). No reduce kWh de energía activa, por eso kWh = 0.")
    if rec == 'PREPAGO':
        return ("Producto de control de pago: su beneficio es reducir mora y atrasos, no consumo. El modelo no le atribuye ahorro de "
                "kWh ni de pesos; el valor está en evitar costos de mora y suspensión.")
    if rec == 'SOLAR_COMUNITARIA':
        return ("Participación en planta solar virtual / respuesta de la demanda sin instalar nada. El modelo solo estima un aporte a la "
                "reducción de punta; no atribuye ahorro de kWh ni de pesos al hogar.")
    return "Sin señal fuerte para un producto: se mantiene y monitorea. No se declara ahorro."


def filas(J):
    out = []
    for h in sorted(J['hogares'], key=lambda x: x['t']):
        q = cuantificar(J, h)
        out.append((h, q, justificacion(J, h, q)))
    return out


# ------------------------------------------------------------------ Excel
def excel(J, ruta):
    wb = Workbook()
    hdr_fill, hdr_font = PatternFill('solid', fgColor='0B6B4F'), Font(bold=True, color='FFFFFF')

    def hoja(ws, titulo, cab, datos, anchos):
        ws.append([titulo]); ws['A1'].font = Font(bold=True, size=13)
        ws.append([])
        ws.append(cab)
        for c in ws[3]:
            c.fill, c.font, c.alignment = hdr_fill, hdr_font, Alignment(wrap_text=True, vertical='center')
        for r in datos:
            ws.append(r)
        for i, a in enumerate(anchos, 1):
            ws.column_dimensions[get_column_letter(i)].width = a
        for row in ws.iter_rows(min_row=4):
            for c in row:
                c.alignment = Alignment(wrap_text=True, vertical='top')
        ws.freeze_panes = 'B4'

    R = filas(J)
    ws = wb.active; ws.title = '1_ICE_hogares'
    hoja(ws, 'Entregable 1 · ICE, subíndices y segmento por hogar',
         ['Hogar', 'ICE (0-100)', 'IC90 bajo', 'IC90 alto', 'Nivel', 'Estado del nivel', 'Estabilidad'] + SUB + ['Segmento energético'],
         [[h['t'], h['ice'], h['lo'], h['hi'], h['nivel'], h['estado'], h['estable']] + h['c'] + [h['seg']] for h, _, _ in R],
         [9, 11, 10, 10, 13, 15, 11, 14, 14, 14, 14, 14, 20])

    ws = wb.create_sheet('2_Fichas')
    hoja(ws, f"Entregable 2 · Oportunidades y portafolio sugerido por cliente (tarifa observada {J['tarifa']:,.1f} COP/kWh)",
         ['Hogar', 'Segmento', 'Producto sugerido', 'Segundo producto', 'Por qué', 'Ahorro kWh/año', 'kWh en el episodio',
          'COP/año energía activa', 'COP/año energía reactiva', 'COP/año total', 'Reducción en punta (W)', 'Justificación de la cuantificación',
          'Riesgo tarifario (0-100)', '¿En riesgo?', 'Incremento COP/mes (alza ref.)'],
         [[h['t'], h['seg'], nombre(J, h['rec']), nombre(J, h['rec2']), h['razon'], round(q['kwh_anio'], 1), round(q['kwh_episodio'], 1),
           round(q['cop_activa']), round(q['cop_reactiva']), round(q['cop_anio']), round(q['w_punta']), just,
           h['riesgo']['score'], 'Sí' if h['riesgo']['en_riesgo'] else 'No', h['riesgo']['delta_mes']] for h, q, just in R],
         [9, 18, 24, 24, 48, 12, 12, 14, 14, 14, 12, 60, 11, 10, 14])

    A, imp = J['aporte_el_nino'], J['impacto']
    ws = wb.create_sheet('3_Aporte_El_Niño')
    hoja(ws, f"Entregable 3 · Aporte ante El Niño (extrapolado a {imp['supuestos']['N_PORT']:,} hogares; base: {len(J['hogares'])} hogares medidos)",
         ['Adopción', 'Hogares adoptantes', 'GWh ahorrados (bajo)', 'GWh ahorrados', 'GWh ahorrados (alto)',
          'MW evitados en punta (bajo)', 'MW evitados en punta', 'MW evitados en punta (alto)', 'Millones COP/año'],
         [[t['adopción'], t['hogares'], t['GWh_bajo'], t['GWh'], t['GWh_alto'], t['MW_punta_bajo'], t['MW_punta'], t['MW_punta_alto'],
           t['millones_COP_anio']] for t in imp['tabla']], [12, 16, 14, 14, 14, 16, 16, 16, 16])
    r = A['clientes_en_riesgo']
    n0 = ws.max_row + 2
    ws.cell(n0, 1, 'Clientes en riesgo por alza tarifaria (escenario de alza de referencia: '
                   f"{A['alza_referencia']*100:.0f} %; es un escenario, no un pronóstico de EPM)").font = Font(bold=True)
    ws.append(['En la muestra', f"{r['n']} de {r['de']} ({r['pct']} %)"])
    ws.append(['IC90 (%)', f"{r['ic90_pct'][0]} – {r['ic90_pct'][1]}"])
    ws.append(['Estimado en el portafolio (bajo / central / alto)', ' / '.join(f'{x:,}' for x in r['estimado_portafolio'])])
    ws.append(['Incremento medio COP/mes de los clientes en riesgo', r['incremento_mes_promedio_cop']])

    ws = wb.create_sheet('4_Casos_sin_ahorro')
    sin = [(h, q, j) for h, q, j in R if q['cop_anio'] == 0 or q['kwh_anio'] == 0]
    hoja(ws, 'Clientes con 0 kWh y/o 0 COP de ahorro: justificación (revisar contra la lógica de productos.py)',
         ['Hogar', 'Producto', 'kWh/año', 'COP/año', 'Justificación'],
         [[h['t'], nombre(J, h['rec']), round(q['kwh_anio'], 1), round(q['cop_anio']), j] for h, q, j in sin], [9, 26, 11, 12, 100])
    os.makedirs(os.path.dirname(ruta), exist_ok=True)
    wb.save(ruta)
    return len(sin)


# ------------------------------------------------------------------ PDF
def pdf(J, ruta):
    ss = getSampleStyleSheet()
    N = ParagraphStyle('n', parent=ss['Normal'], fontSize=9, leading=12)
    Hh = ParagraphStyle('h', parent=ss['Heading2'], textColor=colors.HexColor('#0B6B4F'))
    doc = SimpleDocTemplate(ruta, pagesize=letter, leftMargin=2*cm, rightMargin=2*cm, topMargin=1.8*cm, bottomMargin=1.8*cm,
                            title='Fichas por cliente · ICE-360')
    story = []
    R = filas(J)
    for i, (h, q, just) in enumerate(R):
        story += [Paragraph(f"Ficha del hogar {h['t']}", Hh),
                  Paragraph(f"<b>ICE {h['ice']:.1f}</b> (IC90 {h['lo']:.1f}–{h['hi']:.1f}) · nivel <b>{h['nivel']}</b> "
                            f"({h['estado']}) · segmento <b>{h['seg']}</b> · consumo {h['kwh_dia']:.1f} kWh/día", N), Spacer(1, 6)]
        t = Table([['Subíndice', 'Puntaje (0–100)']] + [[s, f'{v:.0f}'] for s, v in zip(SUB, h['c'])], colWidths=[9*cm, 4*cm])
        t2 = Table([['Uso final', '% del consumo']] + [[s, f'{v:.1f} %'] for s, v in zip(USOS, h['u'])], colWidths=[9*cm, 4*cm])
        for tb in (t, t2):
            tb.setStyle(TableStyle([('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#0B6B4F')), ('TEXTCOLOR', (0, 0), (-1, 0), colors.white),
                                    ('GRID', (0, 0), (-1, -1), 0.3, colors.grey), ('FONTSIZE', (0, 0), (-1, -1), 9)]))
        story += [t, Spacer(1, 6), t2, Spacer(1, 8),
                  Paragraph(f"<b>Producto sugerido:</b> {nombre(J, h['rec'])} (segunda opción: {nombre(J, h['rec2'])})", N),
                  Paragraph(f"<b>Por qué:</b> {h['razon']}", N), Spacer(1, 4),
                  Paragraph(f"<b>Ahorro estimado:</b> {q['kwh_anio']:,.0f} kWh/año ({q['kwh_episodio']:,.0f} kWh en el episodio de "
                            f"{J['impacto']['supuestos']['MESES_EP']} meses) y ${q['cop_anio']:,.0f} COP/año; reducción en punta {q['w_punta']:,.0f} W.", N),
                  Paragraph(f"<b>Justificación:</b> {just}", N), Spacer(1, 4),
                  Paragraph(f"<b>Exposición a alza tarifaria:</b> riesgo {h['riesgo']['score']:.0f}/100 "
                            f"({'EN RIESGO' if h['riesgo']['en_riesgo'] else 'fuera de riesgo'}); con el alza de referencia, su factura subiría "
                            f"≈ ${h['riesgo']['delta_mes']:,.0f} COP/mes ({h['riesgo']['delta_pct']:.0f} % de la factura).".replace('≈', '~'), N),
                  Spacer(1, 6), Paragraph('<i>Estimaciones con los supuestos del modelo (22 hogares medidos); franjas orientativas, no medición por aparato. '
                                          'Los porcentajes de alza son escenarios, no pronósticos de EPM.</i>', N)]
        if i < len(R) - 1:
            story.append(PageBreak())
    doc.build(story)


if __name__ == '__main__':
    ap = argparse.ArgumentParser(); ap.add_argument('--salidas', default='salidas'); a = ap.parse_args()
    J = cargar(a.salidas)
    d = os.path.join(a.salidas, 'entregables')
    n = excel(J, os.path.join(d, 'ICE360_entregables.xlsx'))
    pdf(J, os.path.join(d, 'fichas_clientes.pdf'))
    print(f'Listo: {d}/ICE360_entregables.xlsx y fichas_clientes.pdf · {n} clientes con ahorro 0 kWh y/o 0 COP justificados')
