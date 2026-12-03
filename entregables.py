"""Entregables de las bases del reto (sección 11): tabla del ICE, fichas por cliente y aporte ante El Niño.
`python run.py` los genera en salidas/entregables/."""
import os
import numpy as np
import pandas as pd
from .indice import CN

SUB = ['Eficiencia estructural', 'Gestión de la punta', 'Respuesta a El Niño', 'Previsibilidad', 'Salud técnica']
USOS = ['Carga permanente', 'Noche', 'Mañana', 'Día', 'Punta (6–9 p. m.)']
NOMBRE_PROD = {'MANTENER': 'Mantener y monitorear'}


def _producto(R, cod):
    p = R['port'].set_index('codigo')
    return NOMBRE_PROD.get(cod, p.producto.get(cod, cod))


def tabla_hogares(R):
    """Una fila por hogar con todo lo necesario para las hojas de Excel y las fichas PDF."""
    C, F, IMP, rg, raw = R['C'], R['F'], R['IMP'], R['riesgo'], R['raw']
    uc = ['u_base', 'u_noche', 'u_manana', 'u_dia', 'u_punta']
    U = R['OK'].groupby('id_service')[uc].sum()
    U = U.div(U.sum(axis=1), axis=0)
    t = pd.DataFrame(index=C.sort_values('ICE', ascending=False).index)
    t['ice'], t['lo'], t['hi'] = C.ICE, C.ice_lo, C.ice_hi
    t['nivel'], t['estado'], t['seg'] = C.nivel, C.nivel_estado, F.seg
    for k in CN:
        t[k] = C[k]
    for k, n in zip(uc, USOS):
        t[n] = U[k]
    t['kwh_dia'] = F.kwh_dia
    t['rec'], t['rec2'], t['razon'] = F.rec, F.rec2, F.razon
    t['kwh_anio'], t['kw_punta'] = IMP.kwh_anio, IMP.kw_punta*1000
    t['cop_reactiva'] = IMP.cop_anio - IMP.kwh_anio*R['tarifa']
    t['factura'], t['ea'], t['subsidio'] = rg.factura_media, rg.ea_media, rg.tasa_subsidio
    t['riesgo'], t['en_riesgo'], t['mora'] = rg.riesgo, rg.en_riesgo, rg.mora_activa
    t['salud_pago'], t['pf'], t['R'] = F.salud_pago, F.pf, raw.R*100
    return t.reindex(t.index)


# ------------------------------------------------------------------ Excel
def excel(R, cfg, ruta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter as L
    t = tabla_hogares(R)
    cal, imp = R['calib'], cfg['impacto']
    wb = Workbook()
    FN = 'Arial'
    f_n, f_b = Font(name=FN, size=10), Font(name=FN, size=10, bold=True)
    f_in = Font(name=FN, size=10, color='0000FF')
    f_h = Font(name=FN, size=10, bold=True, color='FFFFFF')
    fill_h = PatternFill('solid', fgColor='1A7F5A')
    fill_in = PatternFill('solid', fgColor='FFFF00')
    thin = Side(style='thin', color='D0D7D3')
    borde = Border(bottom=thin)

    def encabezado(ws, fila, cols, alto=42):
        for j, c in enumerate(cols, 1):
            x = ws.cell(row=fila, column=j, value=c)
            x.font, x.fill = f_h, fill_h
            x.alignment = Alignment(wrap_text=True, vertical='center', horizontal='center')
        ws.row_dimensions[fila].height = alto

    def base(ws, anchos):
        for j, a in enumerate(anchos, 1):
            ws.column_dimensions[L(j)].width = a
        ws.sheet_view.showGridLines = False

    # --- Supuestos (celdas de entrada en azul; clave en amarillo)
    sp = wb.active
    sp.title = 'Supuestos'
    base(sp, [46, 18, 70])
    sp['A1'], sp['A1'].font = 'Supuestos y parámetros (azul = editable; amarillo = supuesto clave)', Font(name=FN, size=12, bold=True)
    filas = [('Tarifa de energía observada (COP/kWh)', round(R['tarifa'], 1), 'Promedio ponderado de "Energía activa" en las facturas del reto', False),
             ('Meses del episodio de El Niño', imp['meses_episodio'], 'Supuesto: junio de 2026 a marzo de 2027 (pronósticos de NOAA a noviembre de 2026)', True),
             ('Hogares del portafolio (N)', imp['n_portafolio'], 'SUPUESTO ILUSTRATIVO: reemplazar con el dato real de EPM', True),
             ('Alza de tarifa de referencia', cfg['riesgo']['alza_referencia'], 'ESCENARIO, no pronóstico de EPM', True),
             ('Umbral de riesgo tarifario (0–100)', cfg['riesgo']['umbral'], 'Puntaje desde el cual un cliente se considera en riesgo', False)]
    encabezado(sp, 3, ['Parámetro', 'Valor', 'Fuente o nota'], 22)
    for i, (a, b, c, key) in enumerate(filas, 4):
        sp.cell(row=i, column=1, value=a).font = f_n
        x = sp.cell(row=i, column=2, value=b)
        x.font = f_in
        x.number_format = '0.0%' if 'Alza' in a else '#,##0.0' if 'Tarifa' in a else '#,##0'
        if key:
            x.fill = fill_in
        sp.cell(row=i, column=3, value=c).font = f_n
    # filas 4..8: tarifa B4, meses B5, N B6, alza B7, umbral B8
    sp['A10'], sp['A10'].font = 'Pesos del ICE (peso de experto × confiabilidad de cada subíndice, renormalizado)', f_b
    encabezado(sp, 11, ['Subíndice', 'Peso final', 'Peso de experto / confiabilidad medida'], 22)
    for i, (n, w, p0, r_) in enumerate(zip(SUB, cal['W'], cal['prior'], cal['rel']), 12):
        sp.cell(row=i, column=1, value=n).font = f_n
        x = sp.cell(row=i, column=2, value=round(float(w), 4))
        x.font, x.number_format = f_in, '0.0%'
        sp.cell(row=i, column=3, value=f'experto {p0:.0%} · confiabilidad {r_:.2f}').font = f_n
    # pesos B12:B16
    sp['A18'], sp['A18'].font = 'Cortes de nivel del ICE (congelados: percentiles 20, 50 y 80 del portafolio)', f_b
    encabezado(sp, 19, ['Corte', 'Valor', 'Nota'], 22)
    for i, (n, v) in enumerate(zip(['Vulnerable desde', 'Adaptable desde', 'Resiliente desde'], cal['cortes']), 20):
        sp.cell(row=i, column=1, value=n).font = f_n
        x = sp.cell(row=i, column=2, value=round(float(v), 2))
        x.font, x.number_format = f_in, '0.00'
        sp.cell(row=i, column=3, value='Por debajo del primer corte: Crítico').font = f_n
    # cortes B20:B22
    sp['A24'], sp['A24'].font = 'Supuestos de impacto por producto', f_b
    encabezado(sp, 25, ['Supuesto', 'Valor', 'Qué significa'], 22)
    sup = [('EFICIENCIA: parte del exceso de carga permanente que se reduce', imp['att_ef'], 'Sobre el percentil 25 del portafolio'),
           ('SOLAR: parte del consumo de 9 a. m. a 5 p. m. cubierta por paneles', imp['autoc'], ''),
           ('BATERÍAS: parte del consumo en punta atendida por la batería', imp['bat_frac'], ''),
           ('SOLAR COMUNITARIA / respuesta de la demanda: parte de la punta que se traslada', imp['shift'], ''),
           ('EPM A TU PUERTA: parte de la reactiva en exceso que se elimina', imp['att_reac'], '')]
    for i, (a, b, c) in enumerate(sup, 26):
        sp.cell(row=i, column=1, value=a).font = f_n
        x = sp.cell(row=i, column=2, value=b)
        x.font, x.number_format, x.fill = f_in, '0%', fill_in
        sp.cell(row=i, column=3, value=c).font = f_n
        sp.cell(row=i, column=1).alignment = Alignment(wrap_text=True)
    sp['A32'] = 'Nota: el riesgo tarifario supone que el subsidio es proporcional al costo de la energía. Los porcentajes de alza son escenarios.'
    sp['A32'].font = Font(name=FN, size=9, italic=True)

    # --- 1_Tabla_ICE
    ws = wb.create_sheet('1_Tabla_ICE')
    cols = ['Hogar', 'ICE (0–100)', 'ICE mínimo (IC 90 %)', 'ICE máximo (IC 90 %)', 'Nivel', 'Estado del nivel', 'Segmento energético'] + \
           [f'{c} {n}' for c, n in zip(CN, SUB)] + [f'Uso: {u} (%)' for u in USOS] + ['Consumo (kWh/día)']
    base(ws, [9, 11, 12, 12, 13, 14, 19] + [14]*5 + [12]*5 + [12])
    encabezado(ws, 1, cols, 58)
    for i, (h, r) in enumerate(t.iterrows(), 2):
        ws.cell(row=i, column=1, value=h).font = f_b
        ws.cell(row=i, column=2, value=f'=H{i}*Supuestos!$B$12+I{i}*Supuestos!$B$13+J{i}*Supuestos!$B$14+K{i}*Supuestos!$B$15+L{i}*Supuestos!$B$16')
        ws.cell(row=i, column=3, value=round(float(r.lo), 1))
        ws.cell(row=i, column=4, value=round(float(r.hi), 1))
        ws.cell(row=i, column=5, value=f'=IF(B{i}>=Supuestos!$B$22,"Resiliente",IF(B{i}>=Supuestos!$B$21,"Adaptable",IF(B{i}>=Supuestos!$B$20,"Vulnerable","Crítico")))')
        ws.cell(row=i, column=6, value=r.estado)
        ws.cell(row=i, column=7, value=r.seg)
        for j, k in enumerate(CN, 8):
            ws.cell(row=i, column=j, value=round(float(r[k]), 2))
        for j, n in enumerate(USOS, 13):
            ws.cell(row=i, column=j, value=round(float(r[n])*100, 1))
        ws.cell(row=i, column=18, value=round(float(r.kwh_dia), 2))
        for j in range(1, 19):
            c = ws.cell(row=i, column=j)
            c.font = c.font if j == 1 else f_n
            c.border = borde
            if j in (2, 3, 4):
                c.number_format = '0.0'
            if 8 <= j <= 12:
                c.number_format = '0.0'
            if 13 <= j <= 17:
                c.number_format = '0.0'
    n = len(t) + 1
    ws.cell(row=n + 2, column=1, value='Promedio').font = f_b
    for j in [2] + list(range(8, 19)):
        c = ws.cell(row=n + 2, column=j, value=f'=AVERAGE({L(j)}2:{L(j)}{n})')
        c.font, c.number_format = f_b, '0.0'
    for k, nv in enumerate(['Resiliente', 'Adaptable', 'Vulnerable', 'Crítico']):
        ws.cell(row=n + 4 + k, column=1, value=nv).font = f_n
        ws.cell(row=n + 4 + k, column=2, value=f'=COUNTIF($E$2:$E${n},A{n+4+k})').font = f_b
    ws.cell(row=n + 9, column=1, value='El ICE y el nivel se recalculan con los pesos y cortes de la hoja Supuestos. "Confirmado" = el nivel se mantiene en al menos el 80 % de las remuestras; "en transición" = no se debe usar para decisiones costosas sin más datos.').font = Font(name=FN, size=9, italic=True)
    ws.freeze_panes = 'B2'

    # --- 2_Fichas
    wf = wb.create_sheet('2_Fichas')
    cf = ['Hogar', 'Segmento energético', 'Portafolio sugerido', 'Alternativa', 'Por qué', 'Ahorro (kWh/año)', 'Ahorro en el episodio (kWh)',
          'Reactiva evitable (COP/año)', 'Ahorro total (COP/año)', 'Reducción en la punta (W)', 'Factura media (COP/mes)', 'Energía activa facturada (COP/mes)',
          'Tasa de subsidio', 'Incremento de factura por el alza (COP/mes)', 'Incremento (% de la factura)', 'El producto compensa el alza (%)', 'Riesgo tarifario (0–100)', '¿En riesgo?']
    base(wf, [9, 18, 26, 26, 60, 12, 13, 13, 14, 12, 13, 15, 10, 16, 12, 14, 11, 10])
    encabezado(wf, 1, cf, 70)
    for i, (h, r) in enumerate(t.iterrows(), 2):
        v = [h, r.seg, _producto(R, r.rec), _producto(R, r.rec2), r.razon, round(float(r.kwh_anio), 1), f'=F{i}*Supuestos!$B$5/12', round(float(r.cop_reactiva), 0),
             f'=F{i}*Supuestos!$B$4+H{i}', round(float(r.kw_punta), 1), round(float(r.factura), 0), round(float(r.ea), 0), round(float(r.subsidio), 4),
             f'=Supuestos!$B$7*L{i}*(1-M{i})', f'=IF(K{i}>0,N{i}/K{i},0)', f'=IF(N{i}>0,I{i}/(N{i}*12),0)', round(float(r.riesgo), 0), 'Sí' if r.en_riesgo else 'No']
        for j, x in enumerate(v, 1):
            c = wf.cell(row=i, column=j, value=x)
            c.font, c.border = (f_b if j == 1 else f_n), borde
            if j == 5:
                c.alignment = Alignment(wrap_text=True, vertical='top')
            if j in (6, 7, 8, 9, 10, 11, 12, 14):
                c.number_format = '#,##0;(#,##0);-'
            if j in (13, 15, 16):
                c.number_format = '0.0%' if j != 16 else '0%'
    m = len(t) + 1
    wf.cell(row=m + 2, column=1, value='Total / promedio').font = f_b
    for j in (6, 7, 8, 9, 10, 14):
        c = wf.cell(row=m + 2, column=j, value=f'=SUM({L(j)}2:{L(j)}{m})')
        c.font, c.number_format = f_b, '#,##0;(#,##0);-'
    wf.cell(row=m + 4, column=1, value='Ahorro de kWh y COP: estimación con los supuestos de la hoja Supuestos. El incremento por el alza depende del escenario de alza de referencia (editable).').font = Font(name=FN, size=9, italic=True)
    wf.freeze_panes = 'B2'

    # --- 3_Aporte_El_Nino
    wa = wb.create_sheet('3_Aporte_El_Nino')
    base(wa, [34, 16, 18, 18, 18, 18, 18, 18])
    wa['A1'], wa['A1'].font = 'Aporte ante El Niño', Font(name=FN, size=12, bold=True)
    wa['A2'] = 'Escala los 22 hogares del reto al portafolio indicado en Supuestos. Cambie la adopción (azul) o los supuestos y las cifras se recalculan.'
    wa['A2'].font = Font(name=FN, size=9, italic=True)
    encabezado(wa, 4, ['Adopción', 'Hogares adoptantes', 'GWh ahorrados en el episodio', 'MW evitados en la punta', 'Millones COP/año', 'GWh (IC 90 % bajo)', 'GWh (IC 90 % alto)', 'MW (IC 90 %: bajo – alto)'], 58)
    fr = f"'2_Fichas'!$G$2:$G${m}"
    for i, a in enumerate(imp['adopcion'], 5):
        k = f'{int(round(a*100))} %'
        x = wa.cell(row=i, column=1, value=a)
        x.font, x.number_format = f_in, '0%'
        wa.cell(row=i, column=2, value=f'=Supuestos!$B$6*A{i}').number_format = '#,##0'
        wa.cell(row=i, column=3, value=f"=B{i}*AVERAGE({fr})/1000000").number_format = '0.00'
        wa.cell(row=i, column=4, value=f"=B{i}*AVERAGE('2_Fichas'!$J$2:$J${m})/1000000").number_format = '0.00'
        wa.cell(row=i, column=5, value=f"=B{i}*AVERAGE('2_Fichas'!$I$2:$I${m})/1000000").number_format = '#,##0'
        g, mw = R['aporte']['GWh'][k], R['aporte']['MW_punta'][k]
        wa.cell(row=i, column=6, value=g[0]).number_format = '0.00'
        wa.cell(row=i, column=7, value=g[2]).number_format = '0.00'
        wa.cell(row=i, column=8, value=f'{mw[0]} – {mw[2]}')
        for j in range(2, 9):
            wa.cell(row=i, column=j).font = f_n
    wa['A9'] = 'Los rangos del 90 % (columnas F a H) se calcularon con remuestreo de hogares en Python para los niveles de adopción de la configuración; no cambian si se edita la adopción.'
    wa['A9'].font = Font(name=FN, size=9, italic=True)
    wa['A11'], wa['A11'].font = 'Clientes en riesgo por alza tarifaria', Font(name=FN, size=11, bold=True)
    cr = R['aporte']['clientes_en_riesgo']
    fil = [('Clientes en riesgo (de los 22)', f"=COUNTIF('2_Fichas'!$R$2:$R${m},\"Sí\")", '0'),
           ('Porcentaje', '=B12/22', '0.0%'),
           ('Estimado para el portafolio', '=B13*Supuestos!$B$6', '#,##0'),
           ('Rango del 90 % (Wilson), % del portafolio', f"{cr['ic90_pct'][0]} % – {cr['ic90_pct'][1]} %", '@'),
           ('Incremento medio (COP/mes) de los clientes en riesgo', f"=AVERAGEIF('2_Fichas'!$R$2:$R${m},\"Sí\",'2_Fichas'!$N$2:$N${m})", '#,##0')]
    for i, (a, b, nf) in enumerate(fil, 12):
        wa.cell(row=i, column=1, value=a).font = f_n
        x = wa.cell(row=i, column=2, value=b)
        x.font, x.number_format = f_b, nf
    wa['A18'], wa['A18'].font = 'Incremento mensual total de los clientes en riesgo según el alza (COP/mes)', Font(name=FN, size=11, bold=True)
    encabezado(wa, 19, ['Alza de tarifa', 'COP/mes (22 hogares)', 'COP/mes por hogar en riesgo'], 36)
    for i, a in enumerate(cfg['riesgo']['alzas'], 20):
        x = wa.cell(row=i, column=1, value=a)
        x.font, x.number_format = f_in, '0%'
        wa.cell(row=i, column=2, value=f"=A{i}*SUMPRODUCT(('2_Fichas'!$R$2:$R${m}=\"Sí\")*'2_Fichas'!$L$2:$L${m}*(1-'2_Fichas'!$M$2:$M${m}))").number_format = '#,##0'
        wa.cell(row=i, column=3, value=f'=IF($B$12>0,B{i}/$B$12,0)').number_format = '#,##0'
        for j in (2, 3):
            wa.cell(row=i, column=j).font = f_n
    wa['A24'], wa['A24'].font = 'Clientes en riesgo (ordenados por puntaje)', Font(name=FN, size=11, bold=True)
    encabezado(wa, 25, ['Hogar', 'Riesgo (0–100)', 'Incremento (COP/mes)', 'Mora activa', 'Portafolio sugerido'], 30)
    rr = t[t.en_riesgo].sort_values('riesgo', ascending=False)
    for i, (h, r) in enumerate(rr.iterrows(), 26):
        for j, x in enumerate([h, round(float(r.riesgo), 0), f"=INDEX('2_Fichas'!$N$2:$N${m},MATCH(A{i},'2_Fichas'!$A$2:$A${m},0))", 'Sí' if r.mora else 'No', _producto(R, r.rec)], 1):
            c = wa.cell(row=i, column=j, value=x)
            c.font = f_n
            if j == 3:
                c.number_format = '#,##0'

    # --- Calidad de datos
    wc = wb.create_sheet('Calidad_datos')
    base(wc, [26, 80, 80])
    encabezado(wc, 1, ['Tema', 'Evidencia', 'Decisión'], 24)
    aud = R['auditoria'].astype(str)
    for i, r in enumerate(aud.itertuples(index=False), 2):
        for j, x in enumerate([r.tema, r.evidencia, r._2], 1):
            c = wc.cell(row=i, column=j, value=x)
            c.font, c.alignment = f_n, Alignment(wrap_text=True, vertical='top')

    # --- Léame
    wl = wb.create_sheet('Leame', 0)
    base(wl, [30, 100])
    wl['A1'], wl['A1'].font = 'ICE-360: entregables del Hackatón Innóvate Grupo EPM 2026', Font(name=FN, size=14, bold=True)
    info = [('Versión', cfg['general']['version']), ('Datos', f"{len(t)} hogares reales (AMI horario, facturas, mora y portafolio) entregados por EPM; fecha de corte {cfg['general']['corte_facturacion']}"),
            ('1_Tabla_ICE', 'ICE, subíndices y segmento energético por hogar (entregable 1)'),
            ('2_Fichas', 'Oportunidades de mejora y portafolio sugerido por cliente, en kWh y pesos (entregable 2)'),
            ('3_Aporte_El_Nino', 'MW evitados en punta, GWh ahorrados y clientes en riesgo por alza tarifaria (entregable 3)'),
            ('Supuestos', 'Todos los parámetros editables (azul) y supuestos clave (amarillo)'), ('Calidad_datos', 'Hallazgos de la auditoría de datos y decisiones'),
            ('Reproducibilidad', 'Código, pruebas y manifiesto con hashes en el repositorio (ver README). Semilla ' + str(cfg['general']['semilla'])),
            ('Advertencias', 'Son 22 hogares y no hay temperatura local. Solo algunos niveles están confirmados. El impacto depende de supuestos (portafolio, adopción, efectividad). Los porcentajes de alza son escenarios.'),
            ('Confidencialidad', 'Contiene información derivada de datos reservados de EPM. No redistribuir sin aprobación de EPM.'),
            ('Uso de IA', 'El código, el análisis y los documentos se elaboraron con apoyo de Claude (Anthropic). Los autores deben poder explicarlos y defenderlos.')]
    for i, (a, b) in enumerate(info, 3):
        wl.cell(row=i, column=1, value=a).font = f_b
        c = wl.cell(row=i, column=2, value=b)
        c.font, c.alignment = f_n, Alignment(wrap_text=True, vertical='top')
    wb.move_sheet('Supuestos', offset=len(wb.sheetnames))
    os.makedirs(os.path.dirname(ruta), exist_ok=True)
    wb.save(ruta)
    return ruta


# ------------------------------------------------------------------ PDF
def _p(s):
    """Texto seguro para las fuentes estándar de PDF."""
    return str(s).replace('≥', '>=').replace('≤', '<=').replace('→', '->').replace('−', '-').replace('±', '+/-').replace('τ', 'tau').replace('Σ', 'suma')


def fichas_pdf(R, cfg, ruta):
    from reportlab.graphics.shapes import Drawing, Rect, String
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import letter
    from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
    from reportlab.lib.units import cm
    from reportlab.platypus import PageBreak, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle
    t = tabla_hogares(R)
    st = getSampleStyleSheet()
    H1 = ParagraphStyle('h1', parent=st['Title'], fontName='Helvetica-Bold', fontSize=17, textColor=colors.HexColor('#0B5D45'), alignment=0, spaceAfter=4)
    H2 = ParagraphStyle('h2', parent=st['Heading2'], fontName='Helvetica-Bold', fontSize=11, textColor=colors.HexColor('#0B5D45'), spaceBefore=8, spaceAfter=3)
    N = ParagraphStyle('n', parent=st['Normal'], fontName='Helvetica', fontSize=9.5, leading=13)
    S = ParagraphStyle('s', parent=N, fontSize=8, leading=10.5, textColor=colors.HexColor('#555555'))
    COL = {'Resiliente': '#2e9d57', 'Adaptable': '#cf9b14', 'Vulnerable': '#de7a1d', 'Crítico': '#c63c3c'}
    UCOL = ['#9ab3aa', '#4a6fa5', '#e6b93a', '#17996a', '#c63c3c']
    tarifa = R['tarifa']
    imp, ar = cfg['impacto'], cfg['riesgo']

    def barra(v, color='#1888b5', w=210, h=9):
        d = Drawing(w + 30, h + 2)
        d.add(Rect(0, 1, w, h, fillColor=colors.HexColor('#E3EAE6'), strokeColor=None))
        d.add(Rect(0, 1, w*max(min(v, 100), 0)/100, h, fillColor=colors.HexColor(color), strokeColor=None))
        d.add(String(w + 4, 2, f'{v:.0f}', fontName='Helvetica', fontSize=8))
        return d

    def usos(r):
        d = Drawing(430, 16)
        x = 0
        for n, c in zip(USOS, UCOL):
            w = float(r[n])*430
            d.add(Rect(x, 2, w, 12, fillColor=colors.HexColor(c), strokeColor=colors.white))
            x += w
        return d

    story = []
    # portada
    story += [Paragraph('Fichas por cliente · ICE-360', H1),
              Paragraph(_p(f"Hackatón Innóvate Grupo EPM 2026 · versión {cfg['general']['version']} · {len(t)} hogares reales"), N), Spacer(1, 8),
              Paragraph('Cómo leer una ficha', H2),
              Paragraph(_p('Cada ficha resume un hogar: su ICE con el rango del 90 %, el nivel y si está <b>confirmado</b> (se mantiene en al menos el 80 % de las remuestras) o <b>en transición</b>; '
                           'los cinco subíndices (0–100, más alto es mejor); cómo se reparte su energía; el producto del portafolio de EPM que mejor le corresponde con su ahorro en kWh y pesos; y su exposición a un alza de tarifa.'), N),
              Paragraph('Límites que conviene tener presentes', H2),
              Paragraph(_p('Son 22 hogares y no hay temperatura local, por lo que El Niño se modela por fase. Los ahorros dependen de supuestos de efectividad por producto y los porcentajes de alza de tarifa son escenarios, no pronósticos. '
                           'Los niveles "en transición" no deberían sustentar una decisión costosa sin más datos. Información derivada de datos reservados de EPM: no redistribuir sin su aprobación.'), N),
              Spacer(1, 8)]
    filas = [['Hogar', 'ICE', 'Nivel', 'Estado', 'Segmento', 'Portafolio sugerido']]
    for h, r in t.iterrows():
        filas.append([h, f'{r.ice:.1f}', r.nivel, r.estado, r.seg, _p(_producto(R, r.rec))])
    tb = Table(filas, colWidths=[1.6*cm, 1.5*cm, 2.4*cm, 2.8*cm, 3.6*cm, 5.5*cm])
    tb.setStyle(TableStyle([('FONTNAME', (0, 0), (-1, -1), 'Helvetica'), ('FONTSIZE', (0, 0), (-1, -1), 8), ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#1A7F5A')),
                            ('TEXTCOLOR', (0, 0), (-1, 0), colors.white), ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
                            ('ROWBACKGROUNDS', (0, 1), (-1, -1), [colors.white, colors.HexColor('#F1F6F3')]), ('LINEBELOW', (0, 0), (-1, -1), .25, colors.HexColor('#D0D7D3'))]))
    story += [tb, PageBreak()]
    for k, (h, r) in enumerate(t.iterrows()):
        cn = COL[r.nivel]
        story += [Paragraph(f'Ficha del cliente {h}', H1),
                  Paragraph(_p(f'<font color="{cn}"><b>ICE {r.ice:.1f}</b></font> (rango del 90 %: {r.lo:.1f} a {r.hi:.1f}) · nivel <b>{r.nivel}</b> · '
                               f'estado: <b>{r.estado}</b> · segmento: <b>{r.seg}</b>'), N),
                  Paragraph('Subíndices (0–100, más alto es mejor)', H2)]
        filas = [[n, barra(float(r[c]))] for c, n in zip(CN, SUB)]
        tb = Table(filas, colWidths=[5*cm, 9*cm])
        tb.setStyle(TableStyle([('FONTNAME', (0, 0), (-1, -1), 'Helvetica'), ('FONTSIZE', (0, 0), (-1, -1), 9), ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'), ('BOTTOMPADDING', (0, 0), (-1, -1), 2), ('TOPPADDING', (0, 0), (-1, -1), 2)]))
        story += [tb, Paragraph('En qué se va su energía', H2), usos(r)]
        story.append(Paragraph(_p(' · '.join(f'{n} {float(r[n])*100:.0f} %' for n in USOS) + f' · Consumo: {r.kwh_dia:.1f} kWh/día. Franjas orientativas; no es medición por aparato.'), S))
        kwh_ep = r.kwh_anio*imp['meses_episodio']/12
        cop = r.kwh_anio*tarifa + r.cop_reactiva
        story += [Paragraph('Oportunidad de mejora y portafolio sugerido', H2),
                  Paragraph(_p(f'<b>{_producto(R, r.rec)}</b> (alternativa: {_producto(R, r.rec2)}).'), N),
                  Paragraph(_p(f'<i>Por qué:</i> {r.razon}.'), N)]
        if r.rec in ('MANTENER', 'PREPAGO', 'SOLAR_COMUNITARIA') and cop <= 0:
            cuant = 'Este producto no reduce kWh por sí mismo: su aporte es financiero o de gestión de la punta' + (f' (traslado de unos {r.kw_punta:.0f} W de la punta).' if r.kw_punta > 0 else '.')
        else:
            cuant = (f'Ahorro estimado: <b>{r.kwh_anio:,.0f} kWh/año</b> ({kwh_ep:,.0f} kWh en el episodio de {imp["meses_episodio"]} meses) y <b>${cop:,.0f} COP/año</b>'
                     + (f', de los cuales ${r.cop_reactiva:,.0f} son reactiva evitable' if r.cop_reactiva > 0 else '') + (f'; baja la punta en unos {r.kw_punta:.0f} W.' if r.kw_punta > 0 else '.'))
        story.append(Paragraph(_p(cuant), N))
        d10, d20 = [a*r.ea*(1 - r.subsidio) for a in ar['alzas']]
        story += [Paragraph('Exposición a un alza de tarifa', H2),
                  Paragraph(_p(f'Factura media: ${r.factura:,.0f}/mes. Con un alza de {ar["alzas"][0]:.0%} pagaría ${d10:,.0f} más al mes ({d10/r.factura:.1%} de su factura); con {ar["alzas"][1]:.0%}, ${d20:,.0f} más. '
                               f'Riesgo tarifario: <b>{r.riesgo:.0f}/100</b> ({"EN RIESGO" if r.en_riesgo else "fuera del umbral de riesgo"}; salud de pago {r.salud_pago:.0f}/100'
                               + ('; tiene facturas vencidas' if r.mora else '') + ').'), N)]
        if r.estado != 'confirmado':
            story.append(Paragraph(_p('Nota: el nivel de este hogar está en transición; úselo como orientación y no como decisión definitiva.'), S))
        story.append(PageBreak() if k < len(t) - 1 else Spacer(1, 1))
    doc = SimpleDocTemplate(ruta, pagesize=letter, leftMargin=2*cm, rightMargin=2*cm, topMargin=1.8*cm, bottomMargin=1.6*cm, title='Fichas por cliente · ICE-360', author='Equipo ICE-360')
    os.makedirs(os.path.dirname(ruta), exist_ok=True)
    doc.build(story, onFirstPage=_pie, onLaterPages=_pie)
    return ruta


def _pie(c, doc):
    c.saveState()
    c.setFont('Helvetica', 7.5)
    c.setFillColorRGB(.4, .4, .4)
    c.drawString(2*28.35, 0.9*28.35, 'ICE-360 · Hackaton Innovate Grupo EPM 2026 · Informacion derivada de datos reservados de EPM')
    c.drawRightString(letter_w() - 2*28.35, 0.9*28.35, f'Pagina {doc.page}')
    c.restoreState()


def letter_w():
    from reportlab.lib.pagesizes import letter
    return letter[0]


def generar(R, cfg):
    d = os.path.join(cfg['rutas']['salidas'], 'entregables')
    return {'excel': excel(R, cfg, os.path.join(d, 'Entregables_ICE.xlsx')), 'fichas': fichas_pdf(R, cfg, os.path.join(d, 'Fichas_clientes.pdf'))}
