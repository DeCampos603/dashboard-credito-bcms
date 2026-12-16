import json
import re
import datetime
from pathlib import Path
from collections import defaultdict

from prazo_nc import resolver_prazo
from ncs_ocultas import eh_nc_oculta


UG_TO_SIGLA = {
    "160329": "BCMS", "167329": "BCMS",
    "160238": "Ba Ap Log", "167238": "Ba Ap Log",
    "160246": "D C Mun", "167246": "D C Mun",
    "160304": "BMSA", "167304": "BMSA",
    "160307": "1º D Sup", "167307": "1º D Sup",
    "160321": "ECT", "167321": "ECT",
}

UG_NAMES = {
    "160504": "CMAT - Centro de Material Bélico / COLOG",
    "160073": "SGS / DGO - Diretoria de Gestão Orçamentária",
    "160505": "DSup - Diretoria de Suprimento / COLOG",
    "167505": "D Sau - Diretoria de Saúde (FUSEx)",
    "167504": "D Sau - Diretoria de Saúde (Apoio Hospitalar)",
    "167503": "D Sau - Diretoria de Saúde (Descentralização)",
    "160298": "Comando Militar do Leste (CML)",
    "160539": "DMAvEx - Diretoria de Material de Aviação",
    "160502": "DEC - Departamento de Engenharia e Construção",
    "160035": "CCOMGEX - Cmdo Comunicações e Guerra Eletrônica",
    "167086": "D Sau - Fundo de Saúde do Exército",
    "160238": "Ba Ap Log - Base de Apoio Logístico (OGU)",
    "167238": "Ba Ap Log (FEX — Fundo do Exército)",
    "160329": "BCMS - Batalhão Central de Manutenção e Suprimento (OGU)",
    "167329": "BCMS (FEX — Fundo do Exército)",
    "160304": "BMSA - Batalhão de Manutenção e Suprimento de Armamento (OGU)",
    "167304": "BMSA (FEX — Fundo do Exército)",
    "160307": "1º D Sup - 1º Depósito de Suprimento (OGU)",
    "167307": "1º D Sup (FEX — Fundo do Exército)",
    "160321": "ECT - Estabelecimento Central de Transportes (OGU)",
    "167321": "ECT (FEX — Fundo do Exército)",
    "160246": "D C Mun - Depósito Central de Munições (OGU)",
    "167246": "D C Mun (FEX — Fundo do Exército)",
}

OM_DEFINITIONS = [
    {
        "id": "BCMS",
        "sigla": "BCMS",
        "nome": "Batalhão Central de Manutenção e Suprimento",
        "descricao": "Manutenção de viaturas, blindados e suprimento classe IX",
        "logo": "assets/logos/BCMS.png",
        "accent": "#ef4444",
        "ug_ord": "160329",
        "ug_sau": "167329",
        "ugs": ["160329 (OGU)", "167329 (FEX)"],
    },
    {
        "id": "BAAPLOG",
        "sigla": "Ba Ap Log",
        "nome": "Base de Apoio Logístico",
        "descricao": "Comando logístico regional e administração geral das operações",
        "logo": "assets/logos/BAAPLOG.png",
        "accent": "#3b82f6",
        "ug_ord": "160238",
        "ug_sau": "167238",
        "ugs": ["160238 (OGU)", "167238 (FEX)"],
    },
    {
        "id": "DCMUN",
        "sigla": "D C Mun",
        "nome": "Depósito Central de Munições",
        "descricao": "Gestão, armazenagem e segurança estratégica de munições",
        "logo": "assets/logos/DCMUN.png",
        "accent": "#0ea5e9",
        "ug_ord": "160246",
        "ug_sau": "167246",
        "ugs": ["160246 (OGU)", "167246 (FEX)"],
    },
    {
        "id": "BMSA",
        "sigla": "BMSA",
        "nome": "Batalhão de Manutenção e Suprimento de Armamento",
        "descricao": "Manutenção pesada de armamento leve e pesado do Exército",
        "logo": "assets/logos/BMSA.png",
        "accent": "#8b5cf6",
        "ug_ord": "160304",
        "ug_sau": "167304",
        "ugs": ["160304 (OGU)", "167304 (FEX)"],
    },
    {
        "id": "DSUP1",
        "sigla": "1º D Sup",
        "nome": "1º Depósito de Suprimento",
        "descricao": "Distribuição e gestão de suprimentos logísticos regionais",
        "logo": "assets/logos/1DSUP.png",
        "accent": "#10b981",
        "ug_ord": "160307",
        "ug_sau": "167307",
        "ugs": ["160307 (OGU)", "167307 (FEX)"],
    },
    {
        "id": "ECT",
        "sigla": "ECT",
        "nome": "Estabelecimento Central de Transportes",
        "descricao": "Gestão estratégica de frotas operacionais e transporte rodoviário",
        "logo": "assets/logos/Ect.png",
        "accent": "#f59e0b",
        "ug_ord": "160321",
        "ug_sau": "167321",
        "ugs": ["160321 (OGU)", "167321 (FEX)"],
    },
]

BCMS_OM_DEFINITIONS = [om for om in OM_DEFINITIONS if om["id"] == "BCMS"]

MESES_PT = {
    1: "Janeiro", 2: "Fevereiro", 3: "Março", 4: "Abril",
    5: "Maio", 6: "Junho", 7: "Julho", 8: "Agosto",
    9: "Setembro", 10: "Outubro", 11: "Novembro", 12: "Dezembro",
}

FORMAT_HELPERS_JS = """// Utilitários de formatação BRL oficial
function formatBRL(val) {
  if (val === null || val === undefined || isNaN(val)) return "R$ 0,00";
  const safe = Math.abs(val) < 0.005 ? 0 : val;
  return new Intl.NumberFormat("pt-BR", {
    style: "currency",
    currency: "BRL",
    minimumFractionDigits: 2,
    maximumFractionDigits: 2
  }).format(safe);
}

function formatPercent(val) {
  if (val === null || val === undefined || isNaN(val)) return "0,00%";
  const safe = Math.abs(val) < 0.005 ? 0 : val;
  return safe.toFixed(2).replace(".", ",") + "%";
}
"""


def _cents(val) -> int:
    return int(round(float(val or 0.0) * 100))


def _resolve_siafi_totais(data_json, history):
    emp = data_json.get("empenhodata", {})
    siafi_totais = emp.get("om_totais_siafi", {}) or {}
    if siafi_totais and sum(float(v.get("prov", 0.0) or 0.0) for k, v in siafi_totais.items() if k in UG_TO_SIGLA) > 0:
        return siafi_totais

    fallback_source = data_json.get("res_totais") or (history[-1] if history else {})
    rebuilt = {}
    if isinstance(fallback_source, dict):
        for ug_cod, sigla in UG_TO_SIGLA.items():
            src = fallback_source.get(ug_cod)
            if isinstance(src, dict):
                entry = {
                    fld: round(float(src.get(fld, 0.0) or 0.0), 2)
                    for fld in ("prov", "conc", "cred", "emp", "liq", "pag")
                }
                rebuilt[ug_cod] = entry
                if sigla not in rebuilt:
                    rebuilt[sigla] = {fld: 0.0 for fld in ("prov", "conc", "cred", "emp", "liq", "pag")}
                for fld in ("prov", "conc", "cred", "emp", "liq", "pag"):
                    rebuilt[sigla][fld] = (_cents(rebuilt[sigla][fld]) + _cents(entry[fld])) / 100.0
    if not rebuilt and isinstance(data_json.get("celulas"), dict):
        for cid, c in data_json["celulas"].items():
            ug_cod = str(c.get("uasg") or "").strip()
            sigla = UG_TO_SIGLA.get(ug_cod)
            if not sigla:
                continue
            if ug_cod not in rebuilt:
                rebuilt[ug_cod] = {fld: 0.0 for fld in ("prov", "conc", "cred", "emp", "liq", "pag")}
            if sigla not in rebuilt:
                rebuilt[sigla] = {fld: 0.0 for fld in ("prov", "conc", "cred", "emp", "liq", "pag")}
            for dst_fld, src_fld in (("prov", "r"), ("emp", "e"), ("liq", "l"), ("pag", "p"), ("cred", "d")):
                inc = _cents(c.get(src_fld, 0.0))
                for target in (rebuilt[ug_cod], rebuilt[sigla]):
                    target[dst_fld] = (_cents(target[dst_fld]) + inc) / 100.0
    if rebuilt:
        print("⚠ [FALLBACK] siafi_totais reconstruído a partir de res_totais/history/celulas.")
        return rebuilt
    return siafi_totais


def _build_bundle(
    data_json,
    resumos,
    history,
    siafi_totais,
    om_definitions,
    *,
    scope: str,
    include_consolidado: bool,
    logo_prefix: str = "",
):
    allowed_om_ids = {om["id"] for om in om_definitions}
    allowed_ugs = {om["ug_ord"] for om in om_definitions} | {om["ug_sau"] for om in om_definitions}
    allowed_siglas = {om["sigla"] for om in om_definitions}

    teladata_all = data_json.get("teladata", {})
    daydata_all = data_json.get("daydata", {})
    ncdata_all = data_json.get("ncdata", {})
    emp = data_json.get("empenhodata", {})
    nes_raw_all = emp.get("nes", []) or []
    nc_to_nes_all = emp.get("nc_to_nes", {}) or {}

    # Filtragem rigorosa por escopo (todas as 6 OMDS vs BCMS 160329/167329)
    ncdata = {k: v for k, v in ncdata_all.items() if k.split("_")[0] in allowed_om_ids}
    teladata = {
        k: v
        for k, v in teladata_all.items()
        if k.split("_")[0] in allowed_om_ids
        and (not v.get("uasg") or str(v.get("uasg")).strip() in allowed_ugs)
    }
    daydata = {k: v for k, v in daydata_all.items() if k.split("_")[0] in allowed_om_ids}
    nes_raw = [
        n
        for n in nes_raw_all
        if str(n.get("ug") or "").strip() in allowed_ugs
        or (not n.get("ug") and n.get("om_sigla") in allowed_siglas)
    ]

    # 1. Mapa Completo de Notas de Crédito
    mapa_ncs = {}

    for k, v in ncdata.items():
        nc_code = v.get("nc")
        if not nc_code or eh_nc_oculta(nc_code):
            continue
        short_nc = nc_code[-10:] if len(nc_code) >= 10 else nc_code
        om_key = k.split("_")[0]
        concedente_ug = nc_code[:6] if len(nc_code) >= 6 else ""
        concedente_nome = UG_NAMES.get(concedente_ug, f"UG {concedente_ug}" if concedente_ug else "Órgão Concedente")

        if nc_code not in mapa_ncs:
            mapa_ncs[nc_code] = {
                "nc": nc_code,
                "short_nc": short_nc,
                "om": om_key,
                "ug": v.get("u", "160"),
                "concedente_ug": concedente_ug,
                "concedente_nome": concedente_nome,
                "acao": v.get("acao", ""),
                "pi": v.get("pi", ""),
                "nd": v.get("nd", ""),
                "ndn": v.get("ndn", ""),
                "op_principal": v.get("op", "DESCENTRALIZACAO DE CREDITO"),
                "dia": v.get("dia", ""),
                "val_alocado": 0.0,
                "val_reduzido": 0.0,
                "saldo_tela": 0.0,
                "dias_tela": 0,
                "prazo": "",
                "obj": v.get("obj", ""),
                "movimentacoes": [],
                "nes": [],
            }
        entry = mapa_ncs[nc_code]
        val = float(v.get("val", 0.0))
        if val >= 0:
            entry["val_alocado"] = round(entry["val_alocado"] + val, 2)
        else:
            entry["val_reduzido"] = round(entry["val_reduzido"] + abs(val), 2)

        entry["movimentacoes"].append({
            "dia": v.get("dia", ""),
            "op": v.get("op", ""),
            "nd": v.get("nd", ""),
            "ndn": v.get("ndn", ""),
            "val": val,
            "obj": v.get("obj", ""),
        })

    # Cruzar com teladata
    for k, v in teladata.items():
        nc_code = v.get("nc")
        if not nc_code or eh_nc_oculta(nc_code, v.get("uasg")):
            continue
        if nc_code in mapa_ncs:
            mapa_ncs[nc_code]["saldo_tela"] = float(v.get("v", 0.0))
            mapa_ncs[nc_code]["dias_tela"] = int(v.get("dias", 0))
            if v.get("obj"):
                mapa_ncs[nc_code]["obj"] = v.get("obj")
            if v.get("nd"):
                mapa_ncs[nc_code]["nd"] = v.get("nd")
            if v.get("ndnome"):
                mapa_ncs[nc_code]["ndn"] = v.get("ndnome")
            if v.get("pi"):
                mapa_ncs[nc_code]["pi"] = v.get("pi")

    for nc_code, entry in mapa_ncs.items():
        entry["prazo"], entry["prazo_info"] = resolver_prazo(
            entry["obj"], entry["dia"], resumos.get(nc_code, {}).get("prazo")
        )

    # Cruzar com nc_to_nes (filtrando NEs estritamente pelas UGs do escopo)
    for nc_key, nes_list in nc_to_nes_all.items():
        scoped_nes = [
            n
            for n in nes_list
            if str(n.get("ug") or "").strip() in allowed_ugs
            or (not n.get("ug") and n.get("om_sigla") in allowed_siglas)
        ]
        if not scoped_nes:
            continue
        matched = None
        if nc_key in mapa_ncs:
            matched = mapa_ncs[nc_key]
        else:
            for full_nc, item in mapa_ncs.items():
                if item["short_nc"] == nc_key or full_nc.endswith(nc_key):
                    matched = item
                    break
        if matched:
            matched["nes"] = [
                {
                    "ne": n.get("ne", ""),
                    "dia": n.get("dia", ""),
                    "fav": n.get("fav", ""),
                    "doc": n.get("doc", ""),
                    "val": float(n.get("val", 0.0)),
                    "proc": n.get("proc", ""),
                    "prova": n.get("prova", "Confirmado"),
                }
                for n in scoped_nes
            ]

    # Adicionar ponteiros por código curto
    for full_nc, entry in list(mapa_ncs.items()):
        short = entry["short_nc"]
        if short and short not in mapa_ncs:
            mapa_ncs[short] = entry

    # 2. Processar Créditos em Tela
    creditos_em_tela = []
    for k, v in teladata.items():
        om_key = k.split("_")[0]
        nc_num = v.get("nc", "")
        if eh_nc_oculta(nc_num, v.get("uasg")):
            continue
        dias = int(v.get("dias", 0))
        val_disp = float(v.get("v", 0.0))

        prazo, prazo_info = resolver_prazo(
            v.get("obj", ""), v.get("dia", ""), resumos.get(nc_num, {}).get("prazo")
        )

        info_mapa = mapa_ncs.get(nc_num, {})
        val_alocado = info_mapa.get("val_alocado", val_disp * 1.5)
        nes_nc = info_mapa.get("nes", [])
        val_emp = sum(n["val"] for n in nes_nc) if nes_nc else max(0.0, val_alocado - val_disp)
        if val_alocado <= 0:
            val_alocado = val_disp + val_emp

        taxa_exec = (val_emp / val_alocado * 100) if val_alocado > 0 else 0.0

        creditos_em_tela.append({
            "id": k,
            "om": om_key,
            "nc": nc_num,
            "uasg": v.get("uasg", ""),
            "u": str(v.get("u", "160")),
            "nd": v.get("nd", ""),
            "ndnome": v.get("ndnome", ""),
            "pi": v.get("pi", ""),
            "pinome": v.get("pinome", ""),
            "v": val_disp,
            "prov": round(val_alocado, 2),
            "emp": round(val_emp, 2),
            "saldo": val_disp,
            "taxa": round(taxa_exec, 2),
            "dias": dias,
            "dia": v.get("dia", ""),
            "obj": v.get("obj", ""),
            "prazo": prazo,
            "prazo_info": prazo_info,
            "concedente": info_mapa.get("concedente_nome", "Órgão Concedente"),
        })

    creditos_em_tela.sort(key=lambda x: x["v"], reverse=True)

    # 3. Processar Resumo Diário de Movimentações
    resumo_diario = {}
    for k, v in daydata.items():
        om_key = k.split("_")[0]
        ncs_orig = v.get("ncs") or []
        ncs_visiveis = [row for row in ncs_orig if not (row and eh_nc_oculta(row[0]))]
        if ncs_orig and not ncs_visiveis:
            continue
        if len(ncs_visiveis) != len(ncs_orig):
            rec_cents = sum(_cents(r[3]) for r in ncs_visiveis if float(r[3]) > 0)
            red_cents = sum(_cents(r[3]) for r in ncs_visiveis if float(r[3]) < 0)
            day_item = {
                **v,
                "n": len(ncs_visiveis),
                "rec": rec_cents / 100.0,
                "red": red_cents / 100.0,
                "liq": (rec_cents + red_cents) / 100.0,
                "ncs": ncs_visiveis,
            }
        else:
            day_item = v
        resumo_diario.setdefault(om_key, []).append(day_item)

    # 4. Unidades com Nomenclaturas Oficiais e Totais Dinâmicos (em centavos)
    unidades = []
    tot_prov_c = tot_emp_c = tot_liq_c = tot_pag_c = tot_cred_c = tot_conc_c = 0

    for om_def in om_definitions:
        sigla = om_def["sigla"]
        t_om = siafi_totais.get(sigla, {})
        t_ord = siafi_totais.get(om_def["ug_ord"], {})
        t_sau = siafi_totais.get(om_def["ug_sau"], {})

        prov = round(float(t_om.get("prov", 0.0)), 2)
        emp_val = round(float(t_om.get("emp", 0.0)), 2)
        liq = round(float(t_om.get("liq", 0.0)), 2)
        pag = round(float(t_om.get("pag", 0.0)), 2)
        cred = round(float(t_om.get("cred", 0.0)), 2)
        conc = round(float(t_om.get("conc", 0.0)), 2)

        tot_prov_c += _cents(prov)
        tot_emp_c += _cents(emp_val)
        tot_liq_c += _cents(liq)
        tot_pag_c += _cents(pag)
        tot_cred_c += _cents(cred)
        tot_conc_c += _cents(conc)

        taxa_emp = (emp_val / prov * 100) if prov > 0 else 0.0
        taxa_liq = (liq / emp_val * 100) if emp_val > 0 else 0.0
        taxa_pag = (pag / liq * 100) if liq > 0 else 0.0

        ord_prov = round(float(t_ord.get("prov", 0.0)), 2)
        ord_emp = round(float(t_ord.get("emp", 0.0)), 2)
        ord_liq = round(float(t_ord.get("liq", 0.0)), 2)
        ord_pag = round(float(t_ord.get("pag", 0.0)), 2)
        ord_cred = round(float(t_ord.get("cred", 0.0)), 2)

        sau_prov = round(float(t_sau.get("prov", 0.0)), 2)
        sau_emp = round(float(t_sau.get("emp", 0.0)), 2)
        sau_liq = round(float(t_sau.get("liq", 0.0)), 2)
        sau_pag = round(float(t_sau.get("pag", 0.0)), 2)
        sau_cred = round(float(t_sau.get("cred", 0.0)), 2)

        unit_entry = {
            "id": om_def["id"],
            "sigla": sigla,
            "nome": om_def["nome"],
            "descricao": om_def["descricao"],
            "logo": f"{logo_prefix}{om_def['logo']}",
            "ugs": om_def["ugs"],
            "prov": prov,
            "emp": emp_val,
            "liq": liq,
            "pag": pag,
            "cred": cred,
            "conc": conc,
            "taxaEmpenho": round(taxa_emp, 2),
            "taxaLiquidacao": round(taxa_liq, 2),
            "taxaPagamento": round(taxa_pag, 2),
            "sub": {
                "ordinario": {
                    "ug": om_def["ug_ord"],
                    "prov": ord_prov,
                    "emp": ord_emp,
                    "liq": ord_liq,
                    "pag": ord_pag,
                    "cred": ord_cred,
                    "taxaEmp": round((ord_emp / ord_prov * 100) if ord_prov > 0 else 0, 2),
                },
                "saude": {
                    "ug": om_def["ug_sau"],
                    "prov": sau_prov,
                    "emp": sau_emp,
                    "liq": sau_liq,
                    "pag": sau_pag,
                    "cred": sau_cred,
                    "taxaEmp": round((sau_emp / sau_prov * 100) if sau_prov > 0 else 0, 2),
                },
            },
        }
        if include_consolidado:
            unit_entry["accent"] = om_def["accent"]
        unidades.append(unit_entry)

    tot_prov = tot_prov_c / 100.0
    tot_emp = tot_emp_c / 100.0
    tot_liq = tot_liq_c / 100.0
    tot_pag = tot_pag_c / 100.0
    tot_cred = tot_cred_c / 100.0
    tot_conc = tot_conc_c / 100.0

    taxa_emp_total = (tot_emp / tot_prov * 100) if tot_prov > 0 else 0.0
    taxa_liq_total = (tot_liq / tot_emp * 100) if tot_emp > 0 else 0.0
    taxa_pag_total = (tot_pag / tot_liq * 100) if tot_liq > 0 else 0.0

    if include_consolidado:
        unidade_total = {
            "id": "total",
            "sigla": "CONSOLIDADO",
            "nome": "Base de Apoio Logístico (Consolidado 6 OMDS)",
            "descricao": "Visão consolidada da Base de Apoio Logístico e das 5 OMDS Subordinadas",
            "logo": None,
            "accent": "#0f3d3e",
            "ugs": ["Consolidado Geral (12 UGs)"],
            "prov": tot_prov,
            "emp": tot_emp,
            "liq": tot_liq,
            "pag": tot_pag,
            "cred": tot_cred,
            "conc": tot_conc,
            "taxaEmpenho": round(taxa_emp_total, 2),
            "taxaLiquidacao": round(taxa_liq_total, 2),
            "taxaPagamento": round(taxa_pag_total, 2),
        }
        unidades.insert(0, unidade_total)

    # 5. Timeline dinâmica (estritamente filtrada para as UGs do escopo)
    timeline = []
    if history:
        step = max(1, len(history) // 10)
        selected_history = [history[i] for i in range(0, len(history), step)]
        if history[-1] not in selected_history:
            selected_history.append(history[-1])

        for h in selected_history:
            d_str = h.get("data", "")
            try:
                parts = d_str.split("-")
                label = f"{parts[2]}/{parts[1]}"
            except Exception:
                label = d_str

            if include_consolidado and isinstance(h.get("total"), dict):
                t = h["total"]
                point = {
                    "data": label,
                    "prov": round(float(t.get("prov", 0.0)), 2),
                    "emp": round(float(t.get("emp", 0.0)), 2),
                    "liq": round(float(t.get("liq", 0.0)), 2),
                    "pag": round(float(t.get("pag", 0.0)), 2),
                    "cred": round(float(t.get("cred", 0.0)), 2),
                }
            else:
                acc = {fld: 0 for fld in ("prov", "emp", "liq", "pag", "cred")}
                for ug_cod in allowed_ugs:
                    u_snap = h.get(ug_cod)
                    if isinstance(u_snap, dict):
                        for fld in acc:
                            acc[fld] += _cents(u_snap.get(fld, 0.0))
                point = {"data": label, **{fld: acc[fld] / 100.0 for fld in acc}}
            timeline.append(point)

    # 6. Top Fornecedores e Processos (estritamente do escopo)
    fav_map = defaultdict(lambda: {"val": 0.0, "qtd": 0, "cnpjs": set(), "oms": set()})
    proc_map = defaultdict(lambda: {"val": 0.0, "qtd": 0, "descs": [], "oms": set()})

    todas_nes = []
    for n in nes_raw:
        fav = (n.get("fav") or "").strip().upper()
        val = float(n.get("val") or 0.0)
        doc = (n.get("doc") or "").strip()
        om = n.get("om_sigla", "")
        proc = (n.get("proc") or "").strip()
        desc = (n.get("desc") or "").strip()
        ne_code = n.get("ne", "")
        ug = str(n.get("ug") or "").strip()
        dia = n.get("dia", "")
        nc = n.get("nc", "")

        if fav:
            fav_map[fav]["val"] += val
            fav_map[fav]["qtd"] += 1
            if doc:
                fav_map[fav]["cnpjs"].add(doc)
            if om:
                fav_map[fav]["oms"].add(om)

        if proc:
            proc_map[proc]["val"] += val
            proc_map[proc]["qtd"] += 1
            if desc and len(proc_map[proc]["descs"]) < 2:
                proc_map[proc]["descs"].append(desc[:100])
            if om:
                proc_map[proc]["oms"].add(om)

        todas_nes.append({
            "ne": ne_code,
            "ug": ug,
            "omSigla": om,
            "credor": fav,
            "cnpj": doc,
            "valor": round(val, 2),
            "data": dia,
            "processo": proc if proc else (n.get("acao", "") or "-"),
            "ncOrigem": nc,
            "status": "Liquidado" if (float(n.get("pago", 0)) > 0 or float(n.get("a_liquidar", 0)) == 0) else "Emitido",
            "aLiquidar": round(float(n.get("a_liquidar", 0.0)), 2),
            "pago": round(float(n.get("pago", 0.0)), 2),
        })

    todas_nes.sort(key=lambda x: (x["data"].split("/")[::-1] if "/" in x["data"] else [x["data"]]), reverse=True)

    top_fornecedores = []
    for name, info in sorted(fav_map.items(), key=lambda x: x[1]["val"], reverse=True)[:15]:
        cnpj_str = list(info["cnpjs"])[0] if info["cnpjs"] else "N/I"
        if len(cnpj_str) == 14 and cnpj_str.isdigit():
            cnpj_fmt = f"{cnpj_str[:2]}.{cnpj_str[2:5]}.{cnpj_str[5:8]}/{cnpj_str[8:12]}-{cnpj_str[12:]}"
        else:
            cnpj_fmt = cnpj_str

        top_fornecedores.append({
            "nome": name,
            "cnpj": cnpj_fmt,
            "qtdNEs": info["qtd"],
            "omds": ", ".join(sorted(info["oms"])),
            "val": round(info["val"], 2),
        })

    top_processos = []
    for proc_name, info in sorted(proc_map.items(), key=lambda x: x[1]["val"], reverse=True)[:15]:
        objeto = info["descs"][0] if info["descs"] else "Contratação / Aquisição de Material ou Serviço"
        top_processos.append({
            "proc": proc_name,
            "objeto": objeto,
            "omds": ", ".join(sorted(info["oms"])),
            "val": round(info["val"], 2),
        })

    # Data de posição, última movimentação real (NC) e encerramento
    meta_meta = data_json.get("metadata", {})
    gerado_em = meta_meta.get("gerado_em", "")
    tz_br = datetime.timezone(datetime.timedelta(hours=-3))
    hoje = datetime.datetime.now(tz_br).date()

    data_coleta = meta_meta.get("data_coleta", "")
    if data_coleta:
        posicao_data = data_coleta
    elif "às" in gerado_em:
        posicao_data = gerado_em.split("às")[0].strip()
        print("⚠ [POSIÇÃO] data_coleta ausente no data.json; usando a data do build.")
    else:
        posicao_data = hoje.strftime("%d/%m/%Y")
        print("⚠ [POSIÇÃO] data_coleta ausente no data.json; usando a data de hoje.")

    datas_nc = []
    for src_dict in (ncdata, teladata):
        for v in src_dict.values():
            d_str = str(v.get("dia") or "").strip()
            if re.match(r"^\d{2}/\d{2}/\d{4}$", d_str):
                try:
                    datas_nc.append(datetime.datetime.strptime(d_str, "%d/%m/%Y").date())
                except ValueError:
                    pass
    for cid, c_val in data_json.get("celulas", {}).items():
        if cid.split("_")[0] not in allowed_om_ids:
            continue
        for nc_row in c_val.get("ncs", []):
            if len(nc_row) > 5:
                d_str = str(nc_row[5] or "").strip()
                if re.match(r"^\d{2}/\d{2}/\d{4}$", d_str):
                    try:
                        datas_nc.append(datetime.datetime.strptime(d_str, "%d/%m/%Y").date())
                    except ValueError:
                        pass
    ultima_data_nc = max(datas_nc).strftime("%d/%m/%Y") if datas_nc else ""

    mes_atual_nome = MESES_PT.get(hoje.month, "Novembro")
    fim_exercicio = datetime.date(hoje.year, 12, 31)
    dias_restantes = max(0, (fim_exercicio - hoje).days)

    orgao_superior = (
        "Comando Logístico (COLOG) / Base de Apoio Logístico"
        if include_consolidado
        else "Batalhão Central de Manutenção e Suprimento (BCMS) · UG 160329 / 167329"
    )

    data_dict = {
        "meta": {
            "escopo": scope,
            "exercicio": str(hoje.year),
            "posicaoData": posicao_data,
            "dataColetaHora": meta_meta.get("data_coleta_hora", ""),
            "dataColetaFonte": meta_meta.get("data_coleta_fonte", ""),
            "atualizadoEm": gerado_em,
            "ultimaMovimentacao": ultima_data_nc,
            "mesAtualNome": mes_atual_nome,
            "fonte": "SIAFI / Tesouro Gerencial / SICOF",
            "orgaoSuperior": orgao_superior,
            "statusGeral": f"Execução Avançada ({round(taxa_emp_total, 2)}% Empenhado)",
            "diasAteEncerramento": dias_restantes,
            "totalNEs": len(todas_nes),
            "totalNEsAuditadas": len([n for n in todas_nes if n["valor"] > 0]),
            "valorTotalEmpenhado": round(tot_emp, 2),
        },
        "unidades": unidades,
        "creditosEmTela": creditos_em_tela,
        "resumoDiario": resumo_diario,
        "mapaNCs": mapa_ncs,
        "timeline": timeline,
        "topFornecedores": top_fornecedores,
        "topProcessos": top_processos,
        "todasNEs": todas_nes,
    }
    return data_dict


def _write_output(out_dir: Path, data_dict: dict, cache_ver: str):
    out_dir.mkdir(parents=True, exist_ok=True)
    js_path = out_dir / "dashboard-data.js"
    js_output = "const DASHBOARD_DATA = " + json.dumps(data_dict, ensure_ascii=False, separators=(",", ":")) + ";\n\n" + FORMAT_HELPERS_JS
    js_path.write_text(js_output, encoding="utf-8")
    print(f"✓ Sucesso! Gerado {js_path} ({js_path.stat().st_size} bytes)")

    html_path = out_dir / "index.html"
    if not html_path.exists():
        return

    meta = data_dict["meta"]
    ultima_data_nc = meta.get("ultimaMovimentacao", "")
    posicao_data = meta.get("posicaoData", "")
    dias_restantes = meta.get("diasAteEncerramento", 0)
    mes_atual_nome = meta.get("mesAtualNome", "")
    exercicio = meta.get("exercicio", "")
    total_nes = meta.get("totalNEs", 0)

    ult_nc_txt = f" (Últ. NC: {ultima_data_nc})" if ultima_data_nc else ""
    pos_header_txt = f"● Posição {posicao_data}{ult_nc_txt} • {dias_restantes} dias para o encerramento do exercício"
    nes_fmt_txt = f"{total_nes:,}".replace(",", ".") + " NEs"
    chart_title_txt = f"Curva de Aceleração Orçamentária (Julho a {mes_atual_nome}/{exercicio})"
    riscos_sub_txt = f"Análise preventiva de créditos parados, prazos críticos e risco de estorno no encerramento ({dias_restantes} dias)"

    ht = html_path.read_text(encoding="utf-8")
    ht = re.sub(
        r'(<div\s+id="header-posicao-meta"[^>]*>)[\s\S]*?(</div>)',
        rf'\g<1>\n          {pos_header_txt}\n        \2',
        ht,
        count=1,
    )
    ht = re.sub(
        r'(<h3\s+id="chart-accel-title"[^>]*>).*?(</h3>)',
        rf'\g<1>{chart_title_txt}\2',
        ht,
        count=1,
    )
    ht = re.sub(
        r'(<span\s+id="ne-count-badge"[^>]*>).*?(</span>)',
        rf'\g<1>{nes_fmt_txt}\2',
        ht,
        count=1,
    )
    ht = re.sub(
        r'(<p\s+id="riscos-subtitle"[^>]*>).*?(</p>)',
        rf'\g<1>{riscos_sub_txt}\2',
        ht,
        count=1,
    )
    ht = re.sub(
        r'(<script\s+src="dashboard-data\.js)(?:\?v=[^"]*)?(")',
        rf'\g<1>?v={cache_ver}\2',
        ht,
        count=1,
    )
    html_path.write_text(ht, encoding="utf-8")
    print(f"✓ Metadados HTML atualizados em {html_path}")


def build(root_dir=None):
    if root_dir is None:
        p = Path(__file__).resolve().parent
        if (p / "data").exists():
            root_dir = p
        elif (p / "Dashboard-Credito-BCMS" / "data").exists():
            root_dir = p / "Dashboard-Credito-BCMS"
        else:
            root_dir = Path("Dashboard-Credito-BCMS").resolve() if Path("Dashboard-Credito-BCMS").exists() else p

    ROOT = Path(root_dir)
    data_json_path = ROOT / "data" / "data.json"
    resumos_path = ROOT / "data" / "resumos_nc.json"
    history_path = ROOT / "data" / "history.json"

    assert data_json_path.exists(), f"Erro: {data_json_path} não encontrado!"
    assert history_path.exists(), f"Erro: {history_path} não encontrado!"

    data_json = json.loads(data_json_path.read_text(encoding="utf-8"))
    resumos = json.loads(resumos_path.read_text(encoding="utf-8")) if resumos_path.exists() else {}
    history = json.loads(history_path.read_text(encoding="utf-8"))
    siafi_totais = _resolve_siafi_totais(data_json, history)

    tz_br = datetime.timezone(datetime.timedelta(hours=-3))
    cache_ver = datetime.datetime.now(tz_br).strftime("%Y%m%d%H%M")

    # Saída 1: Base de Apoio Logístico (Consolidado das 6 OMDS) -> site/
    baaplog_data = _build_bundle(
        data_json,
        resumos,
        history,
        siafi_totais,
        OM_DEFINITIONS,
        scope="baaplog",
        include_consolidado=True,
        logo_prefix="",
    )
    _write_output(ROOT / "site", baaplog_data, cache_ver)

    # Saída 2: BCMS Exclusivo (UG 160329 + 167329) -> site/bcms/
    bcms_data = _build_bundle(
        data_json,
        resumos,
        history,
        siafi_totais,
        BCMS_OM_DEFINITIONS,
        scope="bcms",
        include_consolidado=False,
        logo_prefix="../",
    )
    _write_output(ROOT / "site" / "bcms", bcms_data, cache_ver)

    print(
        f"[Ba Ap Log] NEs: {len(baaplog_data['todasNEs'])} | Em Tela: {len(baaplog_data['creditosEmTela'])} | NCs: {len(baaplog_data['mapaNCs'])}"
    )
    print(
        f"[BCMS]      NEs: {len(bcms_data['todasNEs'])} | Em Tela: {len(bcms_data['creditosEmTela'])} | NCs: {len(bcms_data['mapaNCs'])}"
    )
    return True


if __name__ == "__main__":
    build()
