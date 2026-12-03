"""Configuración y utilidades de reproducibilidad.

NOTA: este archivo fue reconstruido a partir del uso que hacen run.py, pipeline.py y salida.py
(el original no venía en el ZIP). `hash_config` se verificó: reproduce el config_sha256 del
manifiesto original. `rng` es una convención inferida (semilla + desplazamiento); si el original
usaba otra, los intervalos bootstrap pueden diferir levemente.
"""
import hashlib
import json
import tomllib

import numpy as np


def cargar_config(ruta='config.toml'):
    with open(ruta, 'rb') as f:
        return tomllib.load(f)


def rng(cfg, k=0):
    """Generador aleatorio determinista: una corriente independiente por etapa `k`."""
    return np.random.default_rng(int(cfg['general']['semilla']) + int(k))


def hash_config(cfg):
    """SHA-256 de la configuración serializada de forma canónica."""
    return hashlib.sha256(json.dumps(cfg, sort_keys=True).encode()).hexdigest()


def sha256_archivo(ruta, bloque=1 << 20):
    h = hashlib.sha256()
    with open(ruta, 'rb') as f:
        for b in iter(lambda: f.read(bloque), b''):
            h.update(b)
    return h.hexdigest()
