"""Verifica que las bases de datos-reto/ sean las mismas del manifiesto y repite los chequeos básicos de la auditoría.
Uso:  python verificar_entradas.py [--datos datos-reto] [--manifiesto salidas/manifiesto.json]
"""
import argparse, hashlib, json, os
import pandas as pd

ap = argparse.ArgumentParser()
ap.add_argument('--datos', default='datos-reto'); ap.add_argument('--manifiesto', default='salidas/manifiesto.json')
a = ap.parse_args()
M = json.load(open(a.manifiesto, encoding='utf-8'))


def sha(p):
    h = hashlib.sha256()
    with open(p, 'rb') as f:
        for b in iter(lambda: f.read(1 << 20), b''):
            h.update(b)
    return h.hexdigest()


ok = True
for f, esperado in M['entradas_sha256'].items():
    p = os.path.join(a.datos, f)
    if not os.path.exists(p):
        print(f'FALTA   {f}'); ok = False; continue
    bien = sha(p) == esperado
    ok &= bien
    print(f"{'OK     ' if bien else 'DIFIERE'} {f}")
if ok:
    c = pd.read_csv(os.path.join(a.datos, 'consumos.csv'), usecols=['id_service', 'date', 'vb', 'ic', 'vc'])
    print(f"\nConsumos: {len(c):,} lecturas · {c.id_service.nunique()} hogares · duplicados {int(c.duplicated(['id_service', 'date']).sum())} · {c.date.min()} a {c.date.max()}")
    print('Hogares con voltaje de fase B siempre en 0:', sorted(c.groupby('id_service').vb.max().loc[lambda s: s == 0].index))
    print(f"ic y vc en 0 en todas las lecturas: {bool((c.ic == 0).all() and (c.vc == 0).all())}")
print('\nRESULTADO:', 'entradas idénticas a las del manifiesto' if ok else 'hay diferencias o faltantes')
