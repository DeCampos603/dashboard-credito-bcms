# -*- coding: utf-8 -*-
"""
Filtro persistente de Notas de Crédito ocultadas do histórico do Dashboard BCMS.

Lê a lista declarativa em `data/ncs_ocultas.json` para suprimir NCs específicas
das visões de histórico, resumo diário, mapa de NCs e listas de células — mantendo
os totais consolidados oficiais do SIAFI/Tesouro Gerencial intactos.

A correspondência é feita pelo código completo da NC (23 caracteres SIAFI),
evitando colisões com sequências de detalhamento de outras OMs (ex.: 160238 vs 160329).
"""

import json
from functools import lru_cache
from pathlib import Path

CONFIG_PATH = Path(__file__).resolve().parent / "data" / "ncs_ocultas.json"


def _norm_nc(val) -> str:
    return str(val or "").strip().upper()


def _norm_ug(val) -> str:
    return str(val or "").strip().replace("'", "")


@lru_cache(maxsize=4)
def _carregar_regras_cached(path_str: str) -> tuple[tuple[str, str], ...]:
    p = Path(path_str)
    if not p.exists():
        return ()
    raw = json.loads(p.read_text(encoding="utf-8"))
    regras: list[tuple[str, str]] = []
    for item in raw.get("ncs", []):
        if isinstance(item, str):
            nc = _norm_nc(item)
            ug = ""
        elif isinstance(item, dict):
            nc = _norm_nc(item.get("nc"))
            ug = _norm_ug(item.get("ug_favorecida"))
        else:
            continue
        if nc:
            regras.append((nc, ug))
    return tuple(regras)


def carregar_ncs_ocultas(config_path: Path | str | None = None) -> tuple[tuple[str, str], ...]:
    """Retorna tupla imutável de (nc_completa, ug_favorecida) configuradas para ocultação."""
    p = Path(config_path) if config_path is not None else CONFIG_PATH
    return _carregar_regras_cached(str(p.resolve()))


def limpar_cache_ncs_ocultas() -> None:
    _carregar_regras_cached.cache_clear()


def eh_nc_oculta(
    nc,
    ug_favorecida=None,
    regras: tuple[tuple[str, str], ...] | None = None,
) -> bool:
    """Retorna True se a NC deve ser ocultada das visões de histórico/movimentação.

    - NC completa (ex.: 160329000012026NC000102): comparação exata; se `ug_favorecida`
      de 6 dígitos for informada e a regra exigir UG específica, ambas devem bater.
    - NC curta (ex.: 2026NC020729): só casa se `ug_favorecida` de 6 dígitos for
      informada e coincidir exatamente com a UG da regra (impede falso positivo
      entre detalhamentos de UGs distintas com o mesmo número sequencial).
    """
    nc_norm = _norm_nc(nc)
    if not nc_norm:
        return False

    ug_norm = _norm_ug(ug_favorecida)
    ug_completa = ug_norm if (len(ug_norm) == 6 and ug_norm.isdigit()) else ""

    lista = regras if regras is not None else carregar_ncs_ocultas()
    for rule_nc, rule_ug in lista:
        if nc_norm == rule_nc:
            if rule_ug and ug_completa and ug_completa != rule_ug:
                continue
            return True
        if ug_completa and rule_ug and ug_completa == rule_ug and len(nc_norm) >= 10 and rule_nc.endswith(nc_norm):
            return True
    return False
