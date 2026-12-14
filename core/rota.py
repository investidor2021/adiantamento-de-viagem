"""Distância rodoviária Vargem Grande do Sul -> destino (ida e volta).

Usa Nominatim (geocodificação) e OSRM (rota). Falhas NÃO ficam em cache:
o lru_cache só guarda resultados bem-sucedidos (exceções não são cacheadas).
"""
from __future__ import annotations

import json
import urllib.parse
import urllib.request
from functools import lru_cache

# Coordenadas fixas da sede (Vargem Grande do Sul - SP): (lon, lat)
ORIGEM = (-46.8936, -21.8325)
USER_AGENT = "AdiantamentoViagemApp/2.0"
TIMEOUT = 15


def _get_json(url: str):
    req = urllib.request.Request(url, headers={"User-Agent": USER_AGENT})
    with urllib.request.urlopen(req, timeout=TIMEOUT) as resp:
        return json.loads(resp.read().decode())


@lru_cache(maxsize=512)
def _coordenadas(cidade: str, uf: str) -> tuple[float, float]:
    q = urllib.parse.quote(f"{cidade}, {uf}, Brazil")
    data = _get_json(f"https://nominatim.openstreetmap.org/search?format=json&limit=1&q={q}")
    if not data:
        raise LookupError(f"Município não encontrado: {cidade}/{uf}")
    return float(data[0]["lon"]), float(data[0]["lat"])


@lru_cache(maxsize=512)
def _km_ida_volta(cidade: str, uf: str) -> float:
    lon, lat = _coordenadas(cidade, uf)
    url = (
        "https://router.project-osrm.org/route/v1/driving/"
        f"{ORIGEM[0]},{ORIGEM[1]};{lon},{lat}?overview=false"
    )
    data = _get_json(url)
    if data.get("code") != "Ok":
        raise RuntimeError(f"OSRM: {data.get('code')}")
    return data["routes"][0]["distance"] / 1000 * 2


def distancia_ida_volta_km(cidade: str, uf: str) -> float | None:
    """Retorna km (ida e volta) ou None se o serviço online falhar."""
    try:
        return _km_ida_volta(cidade.strip(), uf.strip())
    except Exception:
        return None
