# -*- coding: utf-8 -*-
"""
scripts/pipeline_sentinel.py
Auditoria automatizada pré-deploy para o Dashboard de Créditos Orçamentários.
Valida rigorosamente todas as 6 OMDS da Base de Apoio Logístico, consistência matemática e alvos críticos.
"""
from datetime import datetime, timezone
import json
import os
from pathlib import Path
import sys

# Lista oficial das 6 OMDS
OMDS_ESPERADAS = ["BCMS", "Ba Ap Log", "D C Mun", "BMSA", "1º D Sup", "ECT"]

def auditar_pipeline() -> None:
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass

    base_dir = Path(__file__).resolve().parent.parent
    json_path = base_dir / "data" / "data.json"

    print("==================================================================")
    print("  SENTINELA MULTI-OMDS: AUDITORIA DE INTEGRIDADE PRÉ-DEPLOY")
    print("==================================================================")

    if not json_path.exists():
        print(f"[ERRO CRÍTICO] Arquivo de dados ausente: {json_path}")
        sys.exit(1)

    try:
        with open(json_path, "r", encoding="utf-8") as f:
            data = json.load(f)
    except Exception as e:
        print(f"[ERRO CRÍTICO] Falha ao decodificar JSON: {e}")
        sys.exit(1)

    # 1. Validação de Estrutura de Chaves
    required_keys = ["metadata", "unidades", "celulas", "ncdata", "daydata", "teladata", "histdata"]
    for k in required_keys:
        if k not in data:
            print(f"[ERRO ESTRUTURAL] Chave mandatória ausente no JSON: '{k}'")
            sys.exit(1)

    # 2. Validação das 6 OMDS no Manifesto
    unidades = data.get("unidades", [])
    siglas_unidades = [u.get("sigla") for u in unidades]
    for om in OMDS_ESPERADAS:
        if om not in siglas_unidades:
            print(f"[ERRO DE COBERTURA] OM obrigatória ausente em unidades: '{om}'")
            sys.exit(1)
    print(f"✓ Manifesto de Unidades: 6 OMDS validadas ({', '.join(siglas_unidades)})")

    # 3. Validação das Células Orçamentárias
    celulas = data.get("celulas", {})
    if not celulas:
        print("[ERRO CRÍTICO] Nenhuma célula orçamentária registrada no data.json.")
        sys.exit(1)

    # Agrupamento e auditoria por OMDS
    stats_omds = {om: {"celulas": 0, "aloc": 0.0, "emp": 0.0, "disp": 0.0} for om in OMDS_ESPERADAS}
    
    # Mapeamento de prefixos de ID para siglas de OM
    prefix_to_om = {
        "BCMS": "BCMS",
        "BAAPLOG": "Ba Ap Log",
        "DCMUN": "D C Mun",
        "BMSA": "BMSA",
        "DSUP1": "1º D Sup",
        "ECT": "ECT"
    }

    for cid, c in celulas.items():
        prefix = cid.split("_")[0] if "_" in cid else ""
        om_nome = prefix_to_om.get(prefix)
        if not om_nome:
            continue

        aloc = float(c.get("r", 0.0) or 0.0)
        emp  = float(c.get("e", 0.0) or 0.0)
        disp = float(c.get("d", 0.0) or 0.0)

        # Regra de ouro SIAFI: Saldo disponível nunca pode ser negativo
        if disp < -0.01:
            print(f"[ERRO DE SALDO] Célula {cid} ({c.get('t')}) com saldo disponível negativo: R$ {disp:,.2f}")
            sys.exit(1)

        stats_omds[om_nome]["celulas"] += 1
        stats_omds[om_nome]["aloc"] += aloc
        stats_omds[om_nome]["emp"]  += emp
        stats_omds[om_nome]["disp"] += disp

    print("\n--- RESUMO DE EXECUÇÃO DAS 6 OMDS ---")
    for om, st in stats_omds.items():
        if st["celulas"] == 0:
            print(f"[ERRO DE CARGA] OM {om} não possui células orçamentárias!")
            sys.exit(1)
        print(f"• {om:<12} | Células: {st['celulas']:>3} | Alocado: R$ {st['aloc']:>12,.2f} | Empenhado: R$ {st['emp']:>12,.2f} | Disponível: R$ {st['disp']:>12,.2f}")

    # 4. Auditoria de Alvos Críticos Específicos
    # Alvo 1: BCMS - NC 000771 (R$ 360k para Viaturas Blindadas AMAN, PI E5MBPDRDEGE)
    bcms_aman = [c for cid, c in celulas.items() if cid.startswith("BCMS_") and c.get("pi") == "E5MBPDRDEGE" and c.get("nd") == "339030"]
    if not bcms_aman:
        print("[FALHA AUDITORIA] Célula BCMS E5MBPDRDEGE ND 339030 não localizada.")
        sys.exit(1)
    ncs_bcms_aman = [nc for nc in bcms_aman[0].get("ncs", []) if "NC000771" in str(nc[0])]
    if not ncs_bcms_aman:
        print("[FALHA AUDITORIA] NC 000771 (R$ 360k AMAN) não indexada na célula BCMS.")
        sys.exit(1)
    val_nc_aman = float(ncs_bcms_aman[0][2] or 0.0)
    saldo_bcms_aman = float(bcms_aman[0].get("d", 0.0) or 0.0)
    print(f"✓ Alvo BCMS E5MBPDRDEGE validado: NC 000771 (R$ {val_nc_aman:,.2f}) indexada com sucesso (Saldo Disp atual: R$ {saldo_bcms_aman:,.2f})")

    # Alvo 2: Ba Ap Log - NC 417751 (R$ 190k para Manutenção de Blindados, PI E5MBPDRDEGE)
    baaplog_aman = [c for cid, c in celulas.items() if cid.startswith("BAAPLOG_") and c.get("pi") == "E5MBPDRDEGE"]
    if not baaplog_aman:
        print("[FALHA AUDITORIA] Célula Ba Ap Log E5MBPDRDEGE não localizada.")
        sys.exit(1)
    ncs_baaplog = [nc for c in baaplog_aman for nc in c.get("ncs", []) if "NC417751" in str(nc[0])]
    if not ncs_baaplog:
        print("[FALHA AUDITORIA] NC 417751 (R$ 190k Manutenção Blindados) não indexada na Ba Ap Log.")
        sys.exit(1)
    val_nc_baaplog = float(ncs_baaplog[0][2] or 0.0)
    saldo_baaplog = sum(float(c.get("d", 0.0) or 0.0) for c in baaplog_aman)
    print(f"✓ Alvo Ba Ap Log E5MBPDRDEGE validado: NC 417751 (R$ {val_nc_baaplog:,.2f}) indexada com sucesso (Saldo Disp atual: R$ {saldo_baaplog:,.2f})")

    # 5. Auditoria de NCs Ocultadas (garantia de zero vazamento no histórico e painel)
    if str(base_dir) not in sys.path:
        sys.path.insert(0, str(base_dir))
    from ncs_ocultas import carregar_ncs_ocultas, eh_nc_oculta

    regras_ocultas = carregar_ncs_ocultas()
    if regras_ocultas:
        vazamentos = []
        for nid, nv in data.get("ncdata", {}).items():
            if eh_nc_oculta(nv.get("nc"), regras=regras_ocultas):
                vazamentos.append(f"data.json:ncdata[{nid}]={nv.get('nc')}")
        for dk, dv in data.get("daydata", {}).items():
            for row in dv.get("ncs", []):
                if row and eh_nc_oculta(row[0], regras=regras_ocultas):
                    vazamentos.append(f"data.json:daydata[{dk}]={row[0]}")
        for tid, tv in data.get("teladata", {}).items():
            if eh_nc_oculta(tv.get("nc"), tv.get("uasg"), regras=regras_ocultas):
                vazamentos.append(f"data.json:teladata[{tid}]={tv.get('nc')}")
        for it in data.get("histdata", {}).get("items", []):
            if eh_nc_oculta(it.get("nc"), it.get("fav_cod"), regras=regras_ocultas):
                vazamentos.append(f"data.json:histdata[{it.get('hid')}]={it.get('nc')}")
        for cid, cv in celulas.items():
            for row in cv.get("ncs", []):
                if row and eh_nc_oculta(row[0], cv.get("uasg"), regras=regras_ocultas):
                    vazamentos.append(f"data.json:celulas[{cid}]={row[0]}")

        for rel_js in ("site/dashboard-data.js", "site/bcms/dashboard-data.js"):
            js_bundle_path = base_dir / rel_js
            if js_bundle_path.exists():
                js_txt = js_bundle_path.read_text(encoding="utf-8")
                for rule_nc, _ in regras_ocultas:
                    if rule_nc in js_txt:
                        vazamentos.append(f"{rel_js} contém {rule_nc}")

        if vazamentos:
            print("[ERRO DE SIGILO/OCULTAÇÃO] NC(s) configurada(s) em data/ncs_ocultas.json vazaram para a saída:")
            for v in vazamentos[:20]:
                print(f"  - {v}")
            sys.exit(1)
        print(f"✓ Filtro de NCs Ocultadas validado: {len(regras_ocultas)} NC(s) suprimidas com zero vazamentos")

    # 5b. Validação da separação Ba Ap Log x BCMS (site/bcms/dashboard-data.js)
    bcms_js_path = base_dir / "site" / "bcms" / "dashboard-data.js"
    baaplog_js_path = base_dir / "site" / "dashboard-data.js"
    if bcms_js_path.exists() and baaplog_js_path.exists():
        def _load_bundle_json(p: Path) -> dict:
            txt = p.read_text(encoding="utf-8")
            start = txt.index("{")
            end = txt.rindex("};") + 1
            return json.loads(txt[start:end])

        b_all = _load_bundle_json(baaplog_js_path)
        b_bcms = _load_bundle_json(bcms_js_path)

        bcms_in_all = next((u for u in b_all["unidades"] if u["id"] == "BCMS"), None)
        bcms_only = b_bcms["unidades"][0] if len(b_bcms["unidades"]) == 1 else None
        if not bcms_in_all or not bcms_only or bcms_only["id"] != "BCMS":
            print("[ERRO DIVISÃO BCMS] site/bcms/dashboard-data.js deve conter exclusivamente a unidade BCMS.")
            sys.exit(1)

        for fld in ("prov", "emp", "liq", "pag", "cred", "conc"):
            if abs(float(bcms_in_all[fld]) - float(bcms_only[fld])) > 0.005:
                print(f"[ERRO PARIDADE BCMS] Campo '{fld}' diverge: Ba Ap Log={bcms_in_all[fld]} vs BCMS={bcms_only[fld]}")
                sys.exit(1)

        allowed_ugs = {"160329", "167329"}
        bad_tela = [c["uasg"] for c in b_bcms["creditosEmTela"] if c.get("om") != "BCMS" or c.get("uasg") not in allowed_ugs]
        bad_nes = [n["ug"] for n in b_bcms["todasNEs"] if n.get("ug") not in allowed_ugs or n.get("omSigla") != "BCMS"]
        bad_days = [k for k in b_bcms["resumoDiario"].keys() if k != "BCMS"]
        bad_ncs = [nc["om"] for nc in b_bcms["mapaNCs"].values() if nc.get("om") != "BCMS"]
        if bad_tela or bad_nes or bad_days or bad_ncs:
            print(f"[ERRO ISOLAMENTO BCMS] Dados de outra OM vazaram para site/bcms/: tela={len(bad_tela)} nes={len(bad_nes)} days={bad_days} ncs={len(bad_ncs)}")
            sys.exit(1)
        print("✓ Isolamento e paridade numérica BCMS (UG 160329 + 167329) validados em site/bcms/dashboard-data.js")

    # 6. Validação de Metadados de Geração
    meta = data.get("metadata", {})
    gerado_em = meta.get("gerado_em", "")
    print(f"\n✓ Metadados: Gerado em '{gerado_em}', Período: '{meta.get('periodo', '')}'")
    if meta.get("usando_cache"):
        print("⚠ AVISO OPERACIONAL: Base gerada em modo contingência (cache offline).")

    print("==================================================================")
    print("  ✓ AUDITORIA SENTINELA APROVADA: DADOS 100% ÍNTEGROS PARA DEPLOY")
    print("==================================================================")

if __name__ == "__main__":
    auditar_pipeline()
