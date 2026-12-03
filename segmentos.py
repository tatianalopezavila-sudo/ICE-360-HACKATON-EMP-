"""Segmento energético por hogar y riesgo por alza tarifaria (entregables 1 y 3 de las bases del reto)."""
import numpy as np
import pandas as pd
from .productos import pr, _conc

SEGMENTOS = {
    'Autogenerador': 'Ya inyecta energía a la red (paneles). Su consumo diurno no es comparable con el resto.',
    'Siempre encendido': 'Alta carga permanente: gran parte del consumo ocurre aun en sus horas más tranquilas.',
    'Pico vespertino': 'Concentra el consumo en la punta (6–9 p. m.), la franja que más tensiona el sistema.',
    'Diurno': 'Consume sobre todo entre las 9 a. m. y las 5 p. m. (trabajo en casa o presencia diurna).',
    'Equilibrado': 'Sin una señal dominante: perfil repartido a lo largo del día.',
}


def umbrales(F):
    """Cuartil superior del portafolio para cada señal; se congelan junto con la referencia."""
    return {k: float(F[k].quantile(.75)) for k in ['base_share', 'pico_ratio', 'day_share']}


def segmentar(F, u):
    """Reglas transparentes y en orden de prioridad (se aplica la primera que se cumpla)."""
    def regla(r):
        if r.solar:
            return 'Autogenerador'
        if r.base_share >= u['base_share']:
            return 'Siempre encendido'
        if r.pico_ratio >= u['pico_ratio']:
            return 'Pico vespertino'
        if r.day_share >= u['day_share']:
            return 'Diurno'
        return 'Equilibrado'
    return F.apply(regla, axis=1)


def riesgo_tarifario(fx, fin, F, IMP, cfg):
    """Qué tan expuesto y qué tan frágil es cada cliente ante un alza de tarifa (por ejemplo, por El Niño).
    Exposición: cuánto subiría su factura (supone que el subsidio es proporcional al costo de la energía).
    Fragilidad: 100 − salud de pago. Puntaje = 50 % exposición (percentil) + 50 % fragilidad."""
    f = fx[fx.state != 'Cancelada'].copy()
    f['ea'] = f.L.map(lambda L: _conc(L, 'Energía activa'))
    f['sub'] = f.L.map(lambda L: -_conc(L, 'Subsidios'))
    g = f.groupby('id_service')
    ea, sub, fact = g.ea.mean(), g['sub'].mean(), g.payment_value.mean()
    R = pd.DataFrame({'factura_media': fact, 'ea_media': ea, 'tasa_subsidio': (sub/ea).clip(0, 1).fillna(0)})
    for a in cfg['riesgo']['alzas']:
        R[f'delta_mes_{int(round(a*100))}'] = a*R.ea_media*(1 - R.tasa_subsidio)
    ref = cfg['riesgo']['alza_referencia']
    R['delta_mes'] = ref*R.ea_media*(1 - R.tasa_subsidio)
    R['delta_pct_factura'] = R.delta_mes/R.factura_media*100
    R['fragilidad'] = 100 - fin.salud_pago.reindex(R.index)
    R['mora_activa'] = fin.facturas_vencidas.reindex(R.index) > 0
    R['riesgo'] = .5*pr(R.delta_pct_factura) + .5*R.fragilidad
    R['en_riesgo'] = R.riesgo >= cfg['riesgo']['umbral']
    R['cobertura_pct'] = (IMP.cop_anio.reindex(R.index)/(R.delta_mes*12)*100).replace([np.inf, -np.inf], np.nan)
    return R.reindex(F.index)


def _wilson(k, n, z=1.645):
    p = k/n
    c = (p + z*z/(2*n))/(1 + z*z/n)
    h = z*np.sqrt(p*(1 - p)/n + z*z/(4*n*n))/(1 + z*z/n)
    return max(c - h, 0), min(c + h, 1)


def aporte(riesgo, imp_res, cfg):
    """Resumen del 'aporte ante El Niño': MW evitados en punta, GWh ahorrados y clientes en riesgo por alza tarifaria."""
    n, k = len(riesgo), int(riesgo.en_riesgo.sum())
    lo, hi = _wilson(k, n)
    N = cfg['impacto']['n_portafolio']
    t = imp_res['tabla']
    return {'MW_punta': {r['adopción']: [r['MW_punta_bajo'], r['MW_punta'], r['MW_punta_alto']] for r in t},
            'GWh': {r['adopción']: [r['GWh_bajo'], r['GWh'], r['GWh_alto']] for r in t},
            'clientes_en_riesgo': {'n': k, 'de': n, 'pct': round(k/n*100, 1), 'ic90_pct': [round(lo*100, 1), round(hi*100, 1)],
                                   'estimado_portafolio': [int(N*lo), int(N*k/n), int(N*hi)],
                                   'incremento_mes_promedio_cop': round(float(riesgo[riesgo.en_riesgo].delta_mes.mean()), 0) if k else 0},
            'alza_referencia': cfg['riesgo']['alza_referencia']}
