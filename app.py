"""Dashboard interactivo ICE-360 · Hackatón Innóvate Grupo EPM 2026.
Lee salidas/ice_real.json (generado por run.py). Uso:  streamlit run app.py
"""
import json
from pathlib import Path

import pandas as pd
import streamlit as st

st.set_page_config(page_title='ICE-360 · Grupo EPM', page_icon='⚡', layout='wide')
BASE = Path(__file__).parent
SUB = ['Eficiencia estructural', 'Gestión de la punta', 'Respuesta a El Niño', 'Previsibilidad', 'Salud técnica']
USOS = ['Carga permanente', 'Noche', 'Mañana', 'Día', 'Punta (6–9 p. m.)']


@st.cache_data
def cargar():
    for r in (BASE / 'salidas' / 'ice_real.json', BASE / 'ice_real.json'):
        if r.exists():
            return json.loads(r.read_text(encoding='utf-8'))
    return None


J = cargar()
if J is None:
    st.error('No encuentro salidas/ice_real.json. Ejecuta primero `python run.py`.')
    st.stop()

NOM = {k: v['nombre'] for k, v in J['productos'].items()} | {'MANTENER': 'Mantener y monitorear'}
tarifa = J['tarifa']
rows = []
for h in J['hogares']:
    rows.append({'Hogar': h['t'], 'ICE': h['ice'], 'IC90 bajo': h['lo'], 'IC90 alto': h['hi'], 'Nivel': h['nivel'], 'Estado': h['estado'],
                 'Estabilidad': h['estable'], 'Segmento': h['seg'], 'kWh/día': h['kwh_dia'], 'Producto': NOM.get(h['rec'], h['rec']),
                 'Segundo producto': NOM.get(h['rec2'], h['rec2']), 'Por qué': h['razon'], 'kWh/año': h['imp']['kwh_anio'],
                 'COP/año': h['imp']['cop_anio'], 'Reducción punta (W)': h['imp']['kw_punta'] * 1000, 'Riesgo (0-100)': h['riesgo']['score'],
                 'En riesgo': h['riesgo']['en_riesgo'], 'Incremento COP/mes': h['riesgo']['delta_mes'], 'Mora activa': h['riesgo']['mora_activa'],
                 **dict(zip(SUB, h['c'])), **dict(zip(USOS, h['u']))})
D = pd.DataFrame(rows)
V, A, IMP = J['validacion'], J['aporte_el_nino'], J['impacto']

st.title('⚡ ICE-360 · Índice de Comportamiento Energético')
st.caption(f"Hackatón Innóvate Grupo EPM 2026 · versión {J['version']} · tarifa observada {tarifa:,.1f} COP/kWh · {len(D)} hogares medidos")
t1, t2, t3, t4, t5, t6 = st.tabs(['Resumen', 'Hogares', 'Portafolio y ahorros', 'Aporte ante El Niño', 'Modelo y validación', 'Calidad de datos'])

with t1:
    c = st.columns(4)
    c[0].metric('ICE medio', f"{D.ICE.mean():.1f}")
    c[1].metric('Niveles confirmados', f"{(D.Estado == 'confirmado').sum()} de {len(D)}")
    c[2].metric('Clientes en riesgo tarifario', f"{int(D['En riesgo'].sum())} de {len(D)}")
    c[3].metric('WAPE horario (El Niño)', f"{V['modelo']['wape_horario']} %")
    a, b = st.columns(2)
    orden = ['Crítico', 'Vulnerable', 'Adaptable', 'Resiliente']
    a.subheader('Hogares por nivel'); a.bar_chart(D.Nivel.value_counts().reindex(orden).fillna(0))
    b.subheader('Hogares por segmento energético'); b.bar_chart(D.Segmento.value_counts())
    st.subheader('ICE por hogar')
    st.bar_chart(D.set_index('Hogar')[['ICE']].sort_values('ICE', ascending=False))
    st.warning(f"Limitaciones: solo {len(D)} hogares; {(D.Estado != 'confirmado').sum()} tienen nivel 'en transición' (no usar para decisiones costosas sin más datos). "
               f"Correlación ICE vs. salud de pago ρ = {V['icevspago']['rho']} (p = {V['icevspago']['p']}). Las cifras de impacto son extrapolaciones con supuestos.")

with t2:
    f1, f2 = st.columns(2)
    niv = f1.multiselect('Nivel', orden, default=orden)
    seg = f2.multiselect('Segmento', sorted(D.Segmento.unique()), default=sorted(D.Segmento.unique()))
    Dm = D[D.Nivel.isin(niv) & D.Segmento.isin(seg)]
    st.dataframe(Dm[['Hogar', 'ICE', 'IC90 bajo', 'IC90 alto', 'Nivel', 'Estado', 'Segmento', 'Producto', 'En riesgo'] + SUB], width='stretch', hide_index=True)
    st.divider()
    sel = st.selectbox('Ficha del hogar', D.Hogar.tolist())
    r = D[D.Hogar == sel].iloc[0]
    st.subheader(f"{sel} · {r.Nivel} ({r.Estado}) · {r.Segmento}")
    k = st.columns(4)
    k[0].metric('ICE', f"{r.ICE:.1f}", f"IC90 {r['IC90 bajo']:.1f}–{r['IC90 alto']:.1f}", delta_color='off')
    k[1].metric('Consumo', f"{r['kWh/día']:.1f} kWh/día")
    k[2].metric('Ahorro estimado', f"${r['COP/año']:,.0f}/año", f"{r['kWh/año']:,.0f} kWh/año", delta_color='off')
    k[3].metric('Riesgo tarifario', f"{r['Riesgo (0-100)']:.0f}/100", 'EN RIESGO' if r['En riesgo'] else 'fuera de riesgo', delta_color='off')
    g1, g2 = st.columns(2)
    g1.caption('Subíndices (0–100, más alto es mejor)'); g1.bar_chart(r[SUB].astype(float))
    g2.caption('Usos finales estimados (% del consumo)'); g2.bar_chart(r[USOS].astype(float))
    st.info(f"**Producto sugerido:** {r.Producto} (segunda opción: {r['Segundo producto']}). **Por qué:** {r['Por qué']}")

with t3:
    st.subheader('Producto sugerido y ahorro por cliente (kWh y pesos)')
    st.dataframe(D[['Hogar', 'Producto', 'Segundo producto', 'kWh/año', 'COP/año', 'Reducción punta (W)', 'Por qué']].sort_values('COP/año', ascending=False),
                 width='stretch', hide_index=True)
    st.subheader('Promedio por producto')
    pp = pd.DataFrame(IMP['por_producto']).rename(columns={'rec': 'Producto', 'hogares': 'Hogares', 'kwh_anio_hogar': 'kWh/año por hogar',
                                                           'kw_punta_hogar': 'kW punta por hogar', 'cop_anio_hogar': 'COP/año por hogar'})
    pp['Producto'] = pp['Producto'].map(lambda x: NOM.get(x, x))
    st.dataframe(pp, width='stretch', hide_index=True)
    sin = D[(D['kWh/año'] == 0) | (D['COP/año'] == 0)]
    st.warning(f"{len(sin)} clientes tienen 0 kWh y/o 0 COP de ahorro (productos de pago, de servicio técnico o sin señal fuerte). "
               'Su valor no es energía activa: ver hoja 4_Casos_sin_ahorro del Excel de entregables.')

with t4:
    st.subheader(f"Aporte ante El Niño (extrapolado a {IMP['supuestos']['N_PORT']:,} hogares)")
    T = pd.DataFrame(IMP['tabla']).set_index('adopción')
    c1, c2 = st.columns(2)
    c1.caption('GWh ahorrados en el episodio (bajo / central / alto)'); c1.bar_chart(T[['GWh_bajo', 'GWh', 'GWh_alto']])
    c2.caption('MW evitados en punta (bajo / central / alto)'); c2.bar_chart(T[['MW_punta_bajo', 'MW_punta', 'MW_punta_alto']])
    st.dataframe(T, width='stretch')
    rr = A['clientes_en_riesgo']
    st.subheader(f"Clientes en riesgo por alza tarifaria (escenario de {A['alza_referencia']*100:.0f} %)")
    m = st.columns(3)
    m[0].metric('En la muestra', f"{rr['n']} de {rr['de']}", f"{rr['pct']} %", delta_color='off')
    m[1].metric('Estimado en el portafolio', f"{rr['estimado_portafolio'][1]:,}", f"{rr['estimado_portafolio'][0]:,} – {rr['estimado_portafolio'][2]:,}", delta_color='off')
    m[2].metric('Incremento medio', f"${rr['incremento_mes_promedio_cop']:,.0f}/mes")
    st.caption('Los porcentajes de alza son escenarios, no pronósticos de EPM.')
    st.dataframe(D[D['En riesgo']][['Hogar', 'Riesgo (0-100)', 'Incremento COP/mes', 'Mora activa', 'Producto']], width='stretch', hide_index=True)

with t5:
    M = V['modelo']
    c = st.columns(4)
    c[0].metric('WAPE horario', f"{M['wape_horario']} %", f"mejor referencia {M['wape_ref_mejor']} %", delta_color='off')
    c[1].metric('WAPE diario', f"{M['wape_diario']} %")
    c[2].metric('Error en punta (portafolio)', f"{M['mape_punta_portafolio']} %")
    c[3].metric('Cobertura intervalo 80 %', f"{M['cobertura_intervalo_80']} %")
    st.caption(f"Modelo elegido: HistGradientBoostingRegressor ({M['elegido']}) · n de prueba = {M['n_test']:,}")
    st.subheader('Selección de modelo (validación temporal)'); st.dataframe(pd.DataFrame(V['seleccion_modelo']), width='stretch', hide_index=True)
    st.subheader('Deriva'); st.write(f"WAPE período neutro {V['deriva']['wape_neutro']} % vs. El Niño {V['deriva']['wape_nino']} %")
    st.subheader('Confiabilidad del ICE')
    st.write(f"Spearman-Brown {V['confiabilidad']['spearman_brown']} · por componente: {V['confiabilidad']['por_componente']}")
    st.subheader('Simulación de reentrenamiento'); st.dataframe(pd.DataFrame(J['reentrenamiento']), width='stretch', hide_index=True)

with t6:
    st.subheader('Auditoría de calidad de datos')
    st.dataframe(pd.DataFrame(J['auditoria']), width='stretch', hide_index=True)
