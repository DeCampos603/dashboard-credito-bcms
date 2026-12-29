# -*- coding: utf-8 -*-
"""
Gera um dashboard HTML autocontido de CRÉDITO DISPONÍVEL do BCMS
(UASG 160329 - OGU e 167329 - Fundo do Exército) e das OMDS da Ba Ap Log Ex
a partir do export do Tesouro Gerencial 'CRÉDITO DISP.xlsx' publicado no Google Drive.

- Baixa o xlsx público do Drive (ou usa --local para testar com arquivo local).
- Lê a aba 'CRÉDITO DISP' (cabeçalho dinâmico), valida o layout por nome de coluna,
  filtra as OMDS e calcula KPIs, quebras por Ação/ND e detalhe por NC.
- VALIDAÇÃO anti-falha: Crédito Disponível tem de fechar com Recebido − Concedido − Empenhado.
- Acumula um snapshot diário em data/history.json (para o gráfico de tendência).
- Escreve site/index.html (self-contained: CSS Moderno + Google Fonts + SVG + Tabela + Excel) e site/data/history.json.

Design UI/UX & Neurodesign Sênior (ui-ux-cognitive-engineering.md):
- Design tokens semânticos completos em HSL (Light & Dark mode com zero fadiga visual).
- Tipografia fluida (clamp), Google Fonts Inter + JetBrains Mono + Newsreader.
- Equação matemática em chips visuais (Recebido − Empenhado = Disponível).
- Pódio gamificado 3D (🥇, 🥈, 🥉) com benchmarking de execução orçamentária.
- Badges cromáticos de idade de crédito em tela (≤30d, 31–60d, >60d).
- Exportação nativa para Excel (.xls formatado) com tipos de dados numéricos e toast feedback.
- Modal drill-down com física spring e backdrop blur.
- Conformidade estrita WCAG 2.2 AA/AAA, 60fps GPU e zero clichês amadores.

Uso:
    python gerar_dashboard.py                 # baixa do Drive (FileId padrão / env DRIVE_FILE_ID)
    python gerar_dashboard.py --local X.xlsx  # usa arquivo local (teste)
    python gerar_dashboard.py --date 2026-07-14  # força a data do snapshot (default: hoje)
"""
import os, sys, json, argparse, datetime, urllib.request, tempfile, html, math, re, shutil
try:
    sys.stdout.reconfigure(encoding="utf-8")
except Exception:
    pass
import openpyxl
from rastreabilidade_empenhos import (
    DEFAULT_EMPENHOS_URL, LayoutTGError, baixar_empenhos, etl_empenhos,
    secao_rastreabilidade_empenhos, CSS_RASTREIO, JS_RASTREIO
)
from ncs_ocultas import eh_nc_oculta

HDR_ROW, DATA_ROW = 8, 9
# Manifesto das OMDS da Ba Ap Log — cada OM = par OGU (16xxxx) + FEx (167xxx).
UNIDADES = [
    {"sigla": "BCMS",      "nome": "Batalhão Central de Manutenção e Suprimento", "ogu": "160329", "fex": "167329", "logo": "BCMS.png",    "accent": "#DC2626", "key": "BCMS"},
    {"sigla": "Ba Ap Log", "nome": "Base de Apoio Logístico do Exército",          "ogu": "160238", "fex": "167238", "logo": "BAAPLOG.png", "accent": "#2563EB", "key": "BAAPLOG"},
    {"sigla": "D C Mun",   "nome": "Depósito Central de Munição",                  "ogu": "160246", "fex": "167246", "logo": "DCMUN.png",   "accent": "#0284C7", "key": "DCMUN"},
    {"sigla": "BMSA",      "nome": "BMSA",                                         "ogu": "160304", "fex": "167304", "logo": "BMSA.png",    "accent": "#7C3AED", "key": "BMSA"},
    {"sigla": "1º D Sup",  "nome": "1º Depósito de Suprimento",                    "ogu": "160307", "fex": "167307", "logo": "1DSUP.png",   "accent": "#059669", "key": "DSUP1"},
    {"sigla": "ECT",       "nome": "ECT",                                          "ogu": "160321", "fex": "167321", "logo": "Ect.png",     "accent": "#D97706", "key": "ECT"},
]
def _par(u):  # par de UASGs (OGU, FEx) de uma unidade, no formato (cod, label)
    return [(u["ogu"], f'{u["sigla"]} · OGU'), (u["fex"], f'{u["sigla"]} · FEx')]

ALVOS = [p for u in UNIDADES for p in _par(u)]
FONTE_CURTA = {}
for _u in UNIDADES:
    FONTE_CURTA[_u["ogu"]] = "160"; FONTE_CURTA[_u["fex"]] = "167"
DEFAULT_FILE_ID = "1Jv546wpWQSFAlep3oLRAg29hVy86iJxJ"
HERE = os.path.dirname(os.path.abspath(__file__))
SITE = os.path.join(HERE, "site")
DATA = os.path.join(HERE, "data")
HISTFILE = os.path.join(DATA, "history.json")

# ---------------- leitura ----------------
def norm(s): return str(s).strip().upper() if s is not None else ""

def to_num(v):
    if v is None: return 0.0
    if isinstance(v, (int, float)): return float(v)
    s = str(v).strip().replace("'", "")
    if s in ("", "-", "-9", "NAO SE APLICA", "NÃO SE APLICA"): return 0.0
    try: return float(s)
    except ValueError:
        try: return float(s.replace(".", "").replace(",", "."))
        except ValueError: return 0.0

_SIAFI_CAO_RE = re.compile(
    r'\b(AQUISI|DESCENTRALIZA|INDENIZA|LEGISLA|LIQUIDA|PRESTA|SELE|CONTRATA|MANUTEN|OPERA|ADEQUA|INSTALA|'
    r'CONSTRU|INSTRU|PROTE|LOCA|CALIBRA|INSPE|EXECU|ADMINISTRA|ALIMENTA|MUNI|EMBARCA|REFEI|APLICA|ORIENTA|'
    r'SOLICITA|AUTORIZA|REGULARIZA|ATUALIZA|UTILIZA|CLASSIFICA|ESPECIFICA|IDENTIFICA|VERIFICA|PARTICIPA|'
    r'CAPACITA|HABILITA|DESTINA|PROGRAMA|DOTA|MOVIMENTA|ANULA|LIBERA|APROVA|HOMOLOGA|PUBLICA|DIVULGA|'
    r'REALIZA|ORGANIZA|MODERNIZA|PADRONIZA|CENTRALIZA|FISCALIZA|AVALIA|CONCILIA|COMPENSA|RESTITUI|SUBSTITUI|'
    r'DISTRIBUI|CONTRIBUI|ATRIBUI|CONSTITUI|INSTITUI|REDU|PRODU|TRADU|CONDU|DEDU|INDU|SE|RECEP|EXCE|CONCE|'
    r'PERCEP|DESCRI|INSCRI|PRESCRI|SUBSCRI|TRANSCRI|PROPOR|RELA|SITU|ATU|CONTINU|FLUTU|PONTU|ACENTU|EFETU)\s{1,3}O\b',
    re.IGNORECASE
)
_SIAFI_COES_RE = re.compile(
    r'\b(INSTALA|OPERA|CONTRATA|MANUTEN|ADEQUA|CONSTRU|INSTRU|EMBARCA|REFEI|APLICA|ORIENTA|SOLICITA|AUTORIZA|'
    r'ESPECIFICA|OBRIGA|CONDI|POSI|DISPOSI|PROPOSI|EXPOSI|COMPOSI|REPOSI|IMPOSI|OPOSI|TRANSPOSI|RELA|SITU|'
    r'LIQUIDA|ANULA|MOVIMENTA|ALTERA|DOTA|PRESTA|INDENIZA|AQUISI|PUBLICA|COMUNICA|TELECOMUNICA)\s{1,3}ES\b',
    re.IGNORECASE
)
_SIAFI_SUBS = [
    (re.compile(r'\bSERVI\s{1,2}OS\b', re.IGNORECASE), 'SERVIÇOS'),
    (re.compile(r'\bSERVI\s{1,2}O\b', re.IGNORECASE), 'SERVIÇO'),
    (re.compile(r'\bONCOL\s{1,2}GICOS\b', re.IGNORECASE), 'ONCOLÓGICOS'),
    (re.compile(r'\bONCOL\s{1,2}GICO\b', re.IGNORECASE), 'ONCOLÓGICO'),
    (re.compile(r'(^|(?<=[\s_.,;/(-]))PRA\s{1,2}AS\b', re.IGNORECASE), 'PRAÇAS'),
    (re.compile(r'(^|(?<=[\s_.,;/(-]))PRA\s{1,2}A\b', re.IGNORECASE), 'PRAÇA'),
    (re.compile(r'\bCOMISS\s{1,2}O\b', re.IGNORECASE), 'COMISSÃO'),
    (re.compile(r'\bMISS\s{1,2}O\b', re.IGNORECASE), 'MISSÃO'),
    (re.compile(r'\bCONCESS\s{1,2}O\b', re.IGNORECASE), 'CONCESSÃO'),
    (re.compile(r'\bEMISS\s{1,2}O\b', re.IGNORECASE), 'EMISSÃO'),
    (re.compile(r'\bTRANSMISS\s{1,2}O\b', re.IGNORECASE), 'TRANSMISSÃO'),
    (re.compile(r'\bREVIS\s{1,2}O\b', re.IGNORECASE), 'REVISÃO'),
    (re.compile(r'\bDIVIS\s{1,2}O\b', re.IGNORECASE), 'DIVISÃO'),
    (re.compile(r'\bPREVIS\s{1,2}O\b', re.IGNORECASE), 'PREVISÃO'),
    (re.compile(r'\bPROVIS\s{1,2}O\b', re.IGNORECASE), 'PROVISÃO'),
    (re.compile(r'\bSUPERVIS\s{1,2}O\b', re.IGNORECASE), 'SUPERVISÃO'),
    (re.compile(r'\bADES\s{1,2}O\b', re.IGNORECASE), 'ADESÃO'),
    (re.compile(r'\bUNI\s{1,2}O\b', re.IGNORECASE), 'UNIÃO'),
    (re.compile(r'\bREGI\s{1,2}O\b', re.IGNORECASE), 'REGIÃO'),
    (re.compile(r'\bREUNI\s{1,2}O\b', re.IGNORECASE), 'REUNIÃO'),
    (re.compile(r'\bCAMINH\s{1,2}O\b', re.IGNORECASE), 'CAMINHÃO'),
    (re.compile(r'\bAVI\s{1,2}O\b', re.IGNORECASE), 'AVIÃO'),
    (re.compile(r'\bBATALH\s{1,2}O\b', re.IGNORECASE), 'BATALHÃO'),
    (re.compile(r'\bESQUADR\s{1,2}O\b', re.IGNORECASE), 'ESQUADRÃO'),
    (re.compile(r'\bPELOT\s{1,2}O\b', re.IGNORECASE), 'PELOTÃO'),
    (re.compile(r'\bESCAL\s{1,2}O\b', re.IGNORECASE), 'ESCALÃO'),
    (re.compile(r'\b[OÓ]RG\s{1,2}O\b', re.IGNORECASE), 'ÓRGÃO'),
    (re.compile(r'\bM\s{1,2}O\b', re.IGNORECASE), 'MÃO'),
    (re.compile(r'\bP\s{1,2}O\b', re.IGNORECASE), 'PÃO'),
    (re.compile(r'\bN\s{1,3}O\b', re.IGNORECASE), 'NÃO'),
    (re.compile(r'\bMAR\s{1,2}O\b', re.IGNORECASE), 'MARÇO'),
    (re.compile(r'\bFRAN\s{1,2}A\b', re.IGNORECASE), 'FRANÇA'),
    (re.compile(r'\bLICEN\s{1,2}A\b', re.IGNORECASE), 'LICENÇA'),
    (re.compile(r'\bSEGURAN\s{1,2}A\b', re.IGNORECASE), 'SEGURANÇA'),
    (re.compile(r'\bMUDAN\s{1,2}A\b', re.IGNORECASE), 'MUDANÇA'),
    (re.compile(r'\bPE\s{1,2}AS\b', re.IGNORECASE), 'PEÇAS'),
    (re.compile(r'\bPE\s{1,2}A\b', re.IGNORECASE), 'PEÇA'),
    (re.compile(r'\bFOR\s{1,2}A\b', re.IGNORECASE), 'FORÇA'),
    (re.compile(r'\bTER\s{1,2}A\b', re.IGNORECASE), 'TERÇA'),
    (re.compile(r'\bCABE\s{1,2}A\b', re.IGNORECASE), 'CABEÇA'),
    (re.compile(r'\bBALAN\s{1,2}A\b', re.IGNORECASE), 'BALANÇA'),
    (re.compile(r'\bCOBRAN\s{1,2}A\b', re.IGNORECASE), 'COBRANÇA'),
    (re.compile(r'\bDESEMBARA\s{1,2}O\b', re.IGNORECASE), 'DESEMBARAÇO'),
    (re.compile(r'\bESPA\s{1,2}O\b', re.IGNORECASE), 'ESPAÇO'),
    (re.compile(r'\bPRE\s{1,2}OS\b', re.IGNORECASE), 'PREÇOS'),
    (re.compile(r'\bPRE\s{1,2}O\b', re.IGNORECASE), 'PREÇO'),
    (re.compile(r'\bENDERE\s{1,2}O\b', re.IGNORECASE), 'ENDEREÇO'),
    (re.compile(r'\bREFOR\s{1,2}O\b', re.IGNORECASE), 'REFORÇO'),
    (re.compile(r'\bALMO\s{1,2}O\b', re.IGNORECASE), 'ALMOÇO'),
    (re.compile(r'\bPO\s{1,2}O\b', re.IGNORECASE), 'POÇO'),
    (re.compile(r'\bAT\s{2,}(?=\d|JAN|FEV|MAR|ABR|MAI|JUN|JUL|AGO|SET|OUT|NOV|DEZ|FINAL|FIM)', re.IGNORECASE), 'ATÉ '),
    (re.compile(r'\b(EMPENHAR|EMPENHO|EMP\.?|LIQUIDAR|PAGAR|VIGENCIA|VALIDADE)\s+AT\s+(?=\d|JAN|FEV|MAR|ABR|MAI|JUN|JUL|AGO|SET|OUT|NOV|DEZ)', re.IGNORECASE), r'\1 ATÉ '),
    (re.compile(r'\b([123])\s{2,}(SGT|TEN|CAP|MAJ|CEL|GEN|CB|SD)\b', re.IGNORECASE), r'\1º \2'),
    (re.compile(r'\b([1-9])\s{2,}(PARCELA|COTA|CIA|RM|BDA|DE|BEC|BIS|BIL|BPE|BTL|RCC|RCM|GAC)\b', re.IGNORECASE), r'\1ª \2'),
    (re.compile(r'\b([1-4])\s{2,}(SEM|TRI|BIM|ESC|ESQD|PEL|D\s*SUP)\b', re.IGNORECASE), r'\1º \2'),
    (re.compile(r'\bDIEX\s+N\s{2,}(?=\d)', re.IGNORECASE), 'DIEX Nº '),
    (re.compile(r'\bJ\s+LIO\b', re.IGNORECASE), 'JÚLIO'),
    (re.compile(r'\bV\s+TOR\b', re.IGNORECASE), 'VÍTOR'),
    (re.compile(r'\bHIL\s+RIO\b', re.IGNORECASE), 'HILÁRIO'),
    (re.compile(r'\bJES\s+S\b', re.IGNORECASE), 'JESUS'),
    (re.compile(r'\bJOS\s{2,}(?=[A-Z])', re.IGNORECASE), 'JOSÉ '),
    (re.compile(r'\bJO\s+O\b', re.IGNORECASE), 'JOÃO'),
    (re.compile(r'\bBRAND\s+O\b', re.IGNORECASE), 'BRANDÃO'),
    (re.compile(r'\bBULC\s+O\b', re.IGNORECASE), 'BULCÃO'),
    (re.compile(r'\bUCH\s+A\b', re.IGNORECASE), 'UCHÔA'),
    (re.compile(r'\bCORR\s+A\b', re.IGNORECASE), 'CORRÊA'),
    (re.compile(r'\bDORM\s+A\b', re.IGNORECASE), 'DORMÊA'),
    (re.compile(r'\bPR\s+PRIOS\b', re.IGNORECASE), 'PRÓPRIOS'),
    (re.compile(r'\bPR\s+PRIO\b', re.IGNORECASE), 'PRÓPRIO'),
    (re.compile(r'\bPR\s+PRIA\b', re.IGNORECASE), 'PRÓPRIA'),
    (re.compile(r'\bTR\s+NSITO\b', re.IGNORECASE), 'TRÂNSITO'),
    (re.compile(r'\bSA\s+DE\b', re.IGNORECASE), 'SAÚDE'),
    (re.compile(r'\bEL\s+TRIC([OA]S?)\b', re.IGNORECASE), r'ELÉTRIC\1'),
    (re.compile(r'\bM\s+DIC([OA]S?)\b', re.IGNORECASE), r'MÉDIC\1'),
    (re.compile(r'\bT\s+CNIC([OA]S?)\b', re.IGNORECASE), r'TÉCNIC\1'),
    (re.compile(r'\bLOG\s+STIC([OA]S?)\b', re.IGNORECASE), r'LOGÍSTIC\1'),
    (re.compile(r'\bOR\s+AMENT\s*RI([OA]S?)\b', re.IGNORECASE), r'ORÇAMENTÁRI\1'),
    (re.compile(r'\bSANIT\s+RI([OA]S?)\b', re.IGNORECASE), r'SANITÁRI\1'),
    (re.compile(r'\bDI\s+RI([OA]S?)\b', re.IGNORECASE), r'DIÁRI\1'),
    (re.compile(r'\bVE\s+CUL(OS?)\b', re.IGNORECASE), r'VEÍCUL\1'),
    (re.compile(r'\bCOMBUST\s+VE(L|IS)\b', re.IGNORECASE), r'COMBUSTÍVE\1'),
    (re.compile(r'\bM\s+S\b', re.IGNORECASE), 'MÊS'),
    (re.compile(r'\bEM\s{2,}PENHO\b', re.IGNORECASE), 'EMPENHO'),
    (re.compile(r'\bCOL\s{2,}OG\b', re.IGNORECASE), 'COLOG'),
]

def restaurar_texto_siafi(s):
    """Restaura palavras corrompidas na exportação do SIAFI onde letras acentuadas viraram espaços."""
    if not s:
        return ""
    s = str(s)
    s = _SIAFI_CAO_RE.sub(r'\1ÇÃO', s)
    s = _SIAFI_COES_RE.sub(r'\1ÇÕES', s)
    for pat, rep in _SIAFI_SUBS:
        s = pat.sub(rep, s)
    return re.sub(r'\s{2,}', ' ', s).strip()

def disp(v):
    s = "" if v is None else str(v).strip().replace("'", "")
    if s in ("-9", "NAO SE APLICA", "NÃO SE APLICA"):
        return ""
    return restaurar_texto_siafi(s)

def carregar_resumos_extras():
    """Carrega resumos curados (data/resumos_nc.json) e descrições de PDFs locais (se existirem) para enriquecer a busca."""
    extras = {}
    res_path = os.path.join(DATA, "resumos_nc.json")
    if os.path.exists(res_path):
        try:
            with open(res_path, "r", encoding="utf-8") as f:
                raw = json.load(f)
            for k, v in raw.items():
                if isinstance(v, dict):
                    txt = f"{v.get('finalidade', '')} {v.get('prazo', '')}".strip()
                    if txt:
                        extras[k] = txt
                        m = re.search(r'(202\dNC\d{6})', k, re.IGNORECASE)
                        if m:
                            extras[m.group(1).upper()] = txt
        except Exception:
            pass
    pdf_json = os.path.join(os.path.dirname(HERE), "Requisicoes-Empenho-BCMS", "dados", "ncs.json")
    if os.path.exists(pdf_json):
        try:
            with open(pdf_json, "r", encoding="utf-8") as f:
                raw_pdf = json.load(f).get("ncs", {})
            items = raw_pdf.values() if isinstance(raw_pdf, dict) else raw_pdf
            for p in items:
                if not isinstance(p, dict):
                    continue
                desc_p = restaurar_texto_siafi(p.get("descricao", ""))
                chave_p = str(p.get("chave", "")).upper()
                ug_p = str(p.get("ug_emitente", "")).strip()
                if desc_p and chave_p:
                    extras.setdefault(chave_p, desc_p)
                    if ug_p:
                        extras[f"{ug_p}:{chave_p}"] = desc_p
        except Exception:
            pass
    return extras

RESUMOS_NC_EXTRA = {}

def obter_extra_nc(nc_full, emit=""):
    if not RESUMOS_NC_EXTRA:
        RESUMOS_NC_EXTRA.update(carregar_resumos_extras())
    nc_s = str(nc_full or "").strip()
    if not nc_s:
        return ""
    partes = []
    if nc_s in RESUMOS_NC_EXTRA:
        partes.append(RESUMOS_NC_EXTRA[nc_s])
    m = re.search(r'(202\dNC\d{6})', nc_s, re.IGNORECASE)
    if m:
        ch = m.group(1).upper()
        if emit and f"{emit}:{ch}" in RESUMOS_NC_EXTRA:
            partes.append(RESUMOS_NC_EXTRA[f"{emit}:{ch}"])
        if ch in RESUMOS_NC_EXTRA:
            partes.append(RESUMOS_NC_EXTRA[ch])
    return " · ".join(dict.fromkeys(p for p in partes if p))

def baixar(file_id):
    cache_path = os.path.join(DATA, "credito_disp_cache.xlsx")
    tmp = os.path.join(tempfile.gettempdir(), "credito_disp_download.xlsx")
    
    urls = [
        f"https://docs.google.com/spreadsheets/d/{file_id}/export?format=xlsx",
        f"https://drive.google.com/uc?export=download&id={file_id}",
        f"https://docs.google.com/spreadsheets/u/0/d/{file_id}/export?format=xlsx"
    ]
    
    headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36",
        "Accept": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,application/octet-stream,*/*"
    }

    print(f"[DOWNLOAD] Baixando planilha de Créditos do Google Drive (File ID: {file_id})...")
    import time
    for attempt in range(1, 4):
        for u in urls:
            try:
                req = urllib.request.Request(u, headers=headers)
                with urllib.request.urlopen(req, timeout=45) as r:
                    content = r.read()
                    if len(content) > 4000 and content.startswith(b"PK\x03\x04"):
                        with open(tmp, "wb") as f:
                            f.write(content)
                        try:
                            os.makedirs(DATA, exist_ok=True)
                            with open(cache_path, "wb") as f_cache:
                                f_cache.write(content)
                        except Exception as e_c:
                            print("[AVISO] Falha ao salvar cache:", e_c)
                        print(f"[OK] Download de créditos concluído com sucesso ({len(content):,} bytes).")
                        return tmp, False
                    elif b"<html" in content[:300].lower() or b"<!doctype" in content[:300].lower():
                        print(f"[AVISO] Tentativa {attempt} em {u} retornou HTML (possível captcha/rate-limit).")
            except Exception as e:
                print(f"[AVISO] Tentativa {attempt} falhou ({u}): {e}")
        time.sleep(2 * attempt)
    
    if os.path.exists(cache_path) and os.path.getsize(cache_path) > 4000:
        try:
            with open(cache_path, "rb") as f_cache:
                header = f_cache.read(4)
            if header == b"PK\x03\x04":
                shutil.copyfile(cache_path, tmp)
                print(f"\n[CONTINGÊNCIA ATIVADA] Download do Drive indisponível. Utilizando cache persistente ({cache_path}).")
                return tmp, True
        except Exception as e_cf:
            print("[AVISO] Falha ao ler cache persistente:", e_cf)

    raise SystemExit(
        f"[ERRO CRÍTICO] Falha no download do Google Drive (ID: {file_id}) e nenhum cache válido encontrado.\n"
        "Verifique o compartilhamento público do arquivo ou a conectividade da rede."
    )

def data_coleta_drive(file_id):
    """Data/hora (Brasília) da última modificação do arquivo no Drive = dia em que os dados foram colhidos.

    A URL uc?export=download devolve o arquivo original com o cabeçalho Last-Modified;
    a de exportação do Sheets (usada no download) não traz essa data. Só lê os cabeçalhos.
    Devolve {"data": "dd/mm/aaaa", "hora": "HH:MM", "fonte": str} ou None.
    """
    from email.utils import parsedate_to_datetime
    url = f"https://drive.google.com/uc?export=download&id={file_id}"
    req = urllib.request.Request(url, method="HEAD", headers={"User-Agent": "Mozilla/5.0"})
    for tentativa in range(2):
        try:
            with urllib.request.urlopen(req, timeout=30) as r:
                lm = r.headers.get("Last-Modified")
            if not lm:
                return None
            dt = parsedate_to_datetime(lm).astimezone(datetime.timezone(datetime.timedelta(hours=-3)))
            return {"data": dt.strftime("%d/%m/%Y"), "hora": dt.strftime("%H:%M"),
                    "fonte": "Last-Modified do arquivo no Google Drive"}
        except Exception as e:
            print(f"[AVISO] Data de coleta (tentativa {tentativa + 1}) indisponível: {e}")
    return None


def data_coleta_anterior():
    """Data de coleta gravada no data.json anterior (vale para o modo cache, que reusa aquele arquivo)."""
    try:
        with open(os.path.join(DATA, "data.json"), "r", encoding="utf-8") as f:
            meta = json.load(f).get("metadata", {})
        if meta.get("data_coleta"):
            return {"data": meta["data_coleta"], "hora": meta.get("data_coleta_hora", ""),
                    "fonte": (meta.get("data_coleta_fonte") or "") + " (cache)"}
    except Exception:
        pass
    return None


# ---------------- ETL ----------------
def _dt_br(s):
    try:
        dd, mm, aa = str(s).split("/")
        return datetime.date(int(aa), int(mm), int(dd))
    except Exception:
        return None


_MESES_BR = {
    'JAN': 1, 'FEV': 2, 'MAR': 3, 'ABR': 4, 'MAI': 5, 'JUN': 6,
    'JUL': 7, 'AGO': 8, 'SET': 9, 'OUT': 10, 'NOV': 11, 'DEZ': 12
}
_RE_PRAZO_DATA = re.compile(
    r'(?:EMPENH(?:AR|O)?|EMPH|RECOLH(?:ER|IMENTO)?|PRAZO|LIMITE|VENCIMENTO).*?'
    r'(?:AT[ÉE]|ATE)\s+(\d{1,2})\s*(?:DE|\/)?\s*([A-Z]{3}|\d{1,2})\s*(?:DE|\/)?\s*(\d{2,4})?',
    re.IGNORECASE
)
_RE_PRAZO_IMEDIATO = re.compile(
    r'\b(?:EMPENH(?:AR|O)?|EMPH|RECOLH(?:ER|IMENTO)?)\s+(?:IMEDIATO|IMTO|URGENTE)\b',
    re.IGNORECASE
)

def extrair_prazo_empenho(obj_texto, ref_date=None):
    if not obj_texto:
        return None
    if ref_date is None:
        ref_date = datetime.date.today()
    t = str(obj_texto).upper()
    if _RE_PRAZO_IMEDIATO.search(t) or 'EMPENHO IMEDIATO' in t or 'EMPH IMTO' in t or 'EMPH IMEDIATO' in t:
        return {
            'tipo': 'imediato',
            'txt': 'EMPENHO IMEDIATO',
            'data': None,
            'dias': 0,
            'urgencia': 'critica'
        }
    m = _RE_PRAZO_DATA.search(t)
    if m:
        try:
            dia = int(m.group(1))
            mes_s = m.group(2).upper()
            mes = int(mes_s) if mes_s.isdigit() else _MESES_BR.get(mes_s[:3])
            if not mes:
                return None
            ano = int(m.group(3)) if m.group(3) else 2026
            if ano < 100:
                ano += 2000
            dt = datetime.date(ano, mes, dia)
            dias = (dt - ref_date).days
            if dias < 0:
                urg = 'vencido'
                txt = f'Vencido em {dia:02d}/{mes:02d}'
            elif dias == 0:
                urg = 'critica'
                txt = 'Vence HOJE'
            elif dias <= 5:
                urg = 'critica'
                txt = f'Empenho até {dia:02d}/{mes:02d} ({dias}d)'
            elif dias <= 15:
                urg = 'atencao'
                txt = f'Empenho até {dia:02d}/{mes:02d} ({dias}d)'
            else:
                urg = 'normal'
                txt = f'Empenho até {dia:02d}/{mes:02d}'
            return {
                'tipo': 'data',
                'txt': txt,
                'data': dt.isoformat(),
                'dias': dias,
                'urgencia': urg
            }
        except Exception:
            return None
    return None

def _eh_troca_nd(txt):
    t = norm(str(txt or ""))
    return any(k in t for k in ("MUDANCA DE ND", "ALTERACAO DE ND", "TROCA DE ND", "DETALHAMENTO DE ND", "REMANEJAMENTO DE ND"))

def anotar_trocas_nd(res):
    """Identifica as TROCAS INTERNAS DE ND ("mudança/alteração de ND") e rastreia a NC de ORIGEM.

    Como a planilha não traz o vínculo, ele é deduzido da ESTRUTURA (validado em 100% dos
    261 casos de AGO/2026): uma troca de ND é uma mesma NC que, dentro da MESMA Ação+PI,
    lança valores opostos que se anulam — sai da ND antiga (linha negativa) e entra na ND
    nova (linha positiva, cujo crédito original é cred + emp caso já tenha sido empenhado).
    A NC de origem é então a que trouxe o crédito para a célula da ND antiga; se essa também
    for uma troca, sobe-se a cadeia até a DESCENTRALIZAÇÃO original (a que carrega o objeto real).
    Anota em cada linha positiva:
        L["nd_de"]     -> ND de onde o crédito veio
        L["nc_origem"] -> {nc, obj, dia, emit, op} da NC que originou o crédito
    """
    for cod, d in res.items():
        linhas = d["linhas"]
        if not linhas:
            continue
        por_nc = {}
        for L in linhas:
            if L["nc"]:
                por_nc.setdefault(L["nc"], []).append(L)
        # trocas[nc][(acao,pi)] = (nd_origem, nd_destino, valor)
        trocas = {}
        for nc, ls in por_nc.items():
            grupos = {}
            for L in ls:
                grupos.setdefault((L["acao"], L["pi"]), []).append(L)
            for k, gl in grupos.items():
                pos = [x for x in gl if (x["cred"] + x.get("emp", 0.0)) > 0.005 and x["cred"] >= -0.005]
                neg = [x for x in gl if x["cred"] < -0.005]
                if pos and neg and abs(sum(x["cred"] + x.get("emp", 0.0) for x in gl)) <= 0.05:
                    val_pos = pos[0]["cred"] + pos[0].get("emp", 0.0)
                    trocas.setdefault(nc, {})[k] = (neg[0]["nd"], pos[0]["nd"], val_pos)
        if not trocas:
            continue
        # entradas de crédito por célula (candidatas a origem)
        entradas = {}
        entradas_acao_pi = {}
        for L in linhas:
            if eh_nc_oculta(L.get("nc"), cod):
                continue
            if (L["cred"] > 0.005 or L.get("prov", 0.0) > 0.005 or (L["cred"] + L.get("emp", 0.0)) > 0.005) and L["nc"]:
                entradas.setdefault((L["acao"], L["pi"], L["nd"]), []).append(L)
                entradas_acao_pi.setdefault((L["acao"], L["pi"]), []).append(L)

        def rastrear(nc_alt, acao, pi, nd_org, valor, prof=0, visto=None):
            if visto is None:
                visto = set()
            if prof > 6 or nc_alt in visto:
                return None
            visto.add(nc_alt)
            dt_alt = None
            citadas = set()
            for L_alt in por_nc.get(nc_alt, []):
                if not dt_alt:
                    dt_alt = _dt_br(L_alt["dia"])
                for m_cit in re.finditer(r'(?:202\d)?NC\s*(\d{6})', str(L_alt.get("obj") or ""), re.IGNORECASE):
                    citadas.add("NC" + m_cit.group(1))
            cands = [L for L in entradas.get((acao, pi, nd_org), [])
                     if L["nc"] != nc_alt
                     and (_dt_br(L["dia"]) or datetime.date.min) <= (dt_alt or datetime.date.max)]
            if not cands and citadas:
                cands = [L for L in entradas_acao_pi.get((acao, pi), [])
                         if L["nc"] != nc_alt and any(str(L["nc"]).upper().endswith(cit) for cit in citadas)]
            if not cands:
                return None
            # Prioridade 1: NC explicitamente citada no texto da mudança de ND
            if citadas:
                cit_matches = [c for c in cands if any(str(c["nc"]).upper().endswith(cit) for cit in citadas)]
                if cit_matches:
                    cands = cit_matches
            exatos = [c for c in cands if abs((c.get("prov") or c["cred"]) - valor) < 0.05 or abs(c["cred"] - valor) < 0.05]
            cands = exatos or sorted(cands, key=lambda c: (_dt_br(c["dia"]) or datetime.date.min), reverse=True)
            orig = cands[0]
            t = trocas.get(orig["nc"], {}).get((acao, pi))
            if t:  # a origem também é troca de ND -> sobe a cadeia até a descentralização real
                acima = rastrear(orig["nc"], acao, pi, t[0], t[2], prof + 1, visto)
                if acima:
                    return acima
            return orig

        for nc, mp in trocas.items():
            for (acao, pi), (nd_org, nd_dst, val) in mp.items():
                orig = rastrear(nc, acao, pi, nd_org, val)
                for L in por_nc.get(nc, []):
                    if L["acao"] == acao and L["pi"] == pi and (L["cred"] > 0.005 or (L["cred"] + L.get("emp", 0.0)) > 0.005):
                        L["nd_de"] = nd_org
                        if orig:
                            L["nc_origem"] = {"nc": orig["nc"], "obj": orig["obj"], "dia": orig["dia"],
                                              "emit": orig["emit"], "op": orig["op"]}

def obter_horario_brasilia():
    """Retorna datetime atual no fuso horário de Brasília (UTC-3), imune ao fuso do servidor."""
    try:
        import zoneinfo
        tz_br = zoneinfo.ZoneInfo("America/Sao_Paulo")
        return datetime.datetime.now(tz_br)
    except Exception:
        tz_br = datetime.timezone(datetime.timedelta(hours=-3))
        return datetime.datetime.now(tz_br)

def etl(path):
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    ws = None
    for nm in wb.sheetnames:
        if norm(nm).startswith("CREDITO DISP") or "CRÉDITO DISP" in nm:
            ws = wb[nm]; break
    if ws is None:
        ws = wb.active
    aba_titulo = ws.title
    rows = list(ws.iter_rows(values_only=True))
    wb.close()

    def cell_val(r_1idx, c_1idx):
        if r_1idx < 1 or r_1idx > len(rows): return None
        r = rows[r_1idx - 1]
        if not r or c_1idx < 1 or c_1idx > len(r): return None
        return r[c_1idx - 1]

    hdr_row = None
    max_c = max(len(r) for r in rows) if rows else 0
    for r in range(1, min(16, len(rows) + 1)):
        rowvals = {norm(cell_val(r, c)) for c in range(1, max_c + 1)}
        if "CREDITO DISPONIVEL" in rowvals or "PROVISAO RECEBIDA" in rowvals:
            hdr_row = r; break
    if not hdr_row:
        raise SystemExit("Não encontrei o cabeçalho (PROVISAO RECEBIDA / CREDITO DISPONIVEL) — a fonte no Drive pode ter mudado de formato.")

    hdr = {}
    for c in range(1, max_c + 1):
        n = norm(cell_val(hdr_row, c))
        if n and n not in hdr: hdr[n] = c

    def col(name, req=True):
        c = hdr.get(name)
        if not c and req:
            raise SystemExit(f"Coluna '{name}' não encontrada (aba '{aba_titulo}') — a fonte mudou de layout.")
        return c

    C = dict(prov=col("PROVISAO RECEBIDA"), cred=col("CREDITO DISPONIVEL"),
             emp=col("DESPESAS EMPENHADAS"), liq=col("DESPESAS LIQUIDADAS"), pag=col("DESPESAS PAGAS"),
             conc=col("PROVISAO CONCEDIDA", req=False))

    hdrL = {}
    for rr in range(max(1, hdr_row - 4), hdr_row + 1):
        for c in range(1, max_c + 1):
            nn = norm(cell_val(rr, c))
            if nn and nn not in hdrL:
                hdrL[nn] = c

    def colL(name, fb):
        c = hdrL.get(name)
        return c if c else fb

    CA    = colL("ACAO GOVERNO", 6)           # código da Ação de Governo
    CPI   = colL("PI", 7)                      # código do Plano Interno
    CPID  = CPI + 1                            # descrição do PI (coluna à direita, sem cabeçalho próprio)
    CND   = colL("NATUREZA DESPESA", 9)        # código da Natureza de Despesa
    CNDD  = CND + 1                            # descrição da ND
    CNC   = colL("NC", 5)                      # número da Nota de Crédito
    COBJ  = colL("NC - DESCRICAO", 11)         # descrição/objeto da NC
    COP   = colL("NC - OPERACAO (TIPO)", 12)   # operação (recebimento/detalhamento/anulação)
    CDIA  = colL("NC - DIA EMISSAO", 13)       # data de emissão da NC
    CEMIT = colL("EMITENTE - UG", 1)           # UG emitente

    data_row = None
    for r in range(hdr_row + 1, min(hdr_row + 8, len(rows) + 1)):
        if norm(cell_val(r, 3)).replace("'", "").isdigit():
            data_row = r; break
    if not data_row:
        data_row = hdr_row + 1

    periodo = None
    for r in range(max(1, hdr_row - 2), min(hdr_row + 3, len(rows) + 1)):
        for c in range(1, max_c + 1):
            v = str(cell_val(r, c) or "").strip().upper()
            if re.match(r"^[A-Z]{3}/\d{4}$", v):
                periodo = v; break
        if periodo:
            break

    res = {c: {"prov": 0.0, "conc": 0.0, "cred": 0.0, "emp": 0.0, "liq": 0.0, "pag": 0.0,
               "nome": label, "linhas": [], "celulas": {}, "por_acao": {}, "por_nd": {}, "nd_nome": {}, "n": 0}
           for c, label in ALVOS}
    codigos_alvo = set(res.keys())
    ugs_presentes = set()

    for r in range(data_row, len(rows) + 1):
        ug_raw = cell_val(r, 3)
        if ug_raw is None: continue
        ug = str(ug_raw).strip().replace("'", "")
        if not ug.isdigit(): continue
        ugs_presentes.add(ug)
        if ug not in codigos_alvo: continue

        prov = to_num(cell_val(r, C["prov"]))
        conc = to_num(cell_val(r, C["conc"])) if C["conc"] else 0.0
        cred = to_num(cell_val(r, C["cred"]))
        emp  = to_num(cell_val(r, C["emp"]))
        liq  = to_num(cell_val(r, C["liq"]))
        pag  = to_num(cell_val(r, C["pag"]))

        d = res[ug]
        d["prov"] += prov; d["conc"] += conc; d["cred"] += cred
        d["emp"]  += emp;  d["liq"]  += liq;  d["pag"]  += pag
        d["n"]    += 1

        acao     = disp(cell_val(r, CA))
        pi       = disp(cell_val(r, CPI))
        pi_nome  = disp(cell_val(r, CPID))
        nd       = disp(cell_val(r, CND))
        nd_nome  = disp(cell_val(r, CNDD))
        nc       = disp(cell_val(r, CNC))
        dia      = disp(cell_val(r, CDIA))
        emit      = disp(cell_val(r, CEMIT))
        emit_nome = disp(cell_val(r, CEMIT + 1))
        fav_nome  = disp(cell_val(r, 4)) or d["nome"]
        op        = disp(cell_val(r, COP))
        obj       = disp(cell_val(r, COBJ))

        # fallback na busca de descrição caso a coluna 13 esteja vazia
        if not obj:
            for ci in (15, 16, 17, 18, 19, 20):
                if ci <= max_c:
                    cand = disp(cell_val(r, ci))
                    if len(cand) > 10 and not cand.replace(".", "").replace(",", "").replace("-", "").isdigit():
                        obj = cand; break

        d["linhas"].append(dict(
            acao=acao, pi=pi, pi_nome=pi_nome, nd=nd, nd_desc=nd_nome,
            nc=nc, dia=dia, emit=emit, emit_nome=emit_nome, fav_nome=fav_nome, op=op, obj=obj,
            prov=prov, conc=conc, cred=cred, emp=emp, liq=liq, pag=pag))

        if acao: d["por_acao"][acao] = d["por_acao"].get(acao, 0.0) + cred
        if nd:
            d["por_nd"][nd] = d["por_nd"].get(nd, 0.0) + cred
            if nd_nome and nd not in d["nd_nome"]: d["nd_nome"][nd] = nd_nome

        k_cel = (acao, pi, nd)
        if k_cel not in d["celulas"]:
            d["celulas"][k_cel] = {"acao": acao, "pi": pi, "pi_nome": pi_nome, "nd": nd, "nd_nome": nd_nome,
                                   "prov": 0.0, "conc": 0.0, "cred": 0.0, "emp": 0.0, "liq": 0.0, "pag": 0.0,
                                   "cpos": 0.0, "cneg": 0.0, "n_nc": 0, "ncs": []}
        cel = d["celulas"][k_cel]
        cel["prov"] += prov; cel["conc"] += conc; cel["cred"] += cred
        cel["emp"]  += emp;  cel["liq"]  += liq;  cel["pag"]  += pag
        # decompõe a col. Crédito Disponível: movimentos + (recebido) e − (consumido/empenho/anulação)
        if cred >= 0: cel["cpos"] += cred
        else:         cel["cneg"] += -cred
        if nc:
            cel["n_nc"] += 1
            cel["ncs"].append((nc, dia, emit, op, cred, obj))

    total_linhas = sum(d["n"] for d in res.values())
    if total_linhas == 0:
        raise SystemExit(
            f"Nenhuma linha das UASGs da Ba Ap Log na aba '{aba_titulo}'. "
            f"UGs presentes: {', '.join(sorted(ugs_presentes)[:8]) or 'nenhuma'}. "
            "Verifique a planilha no Google Drive.")

    for d in res.values():
        for cel in d["celulas"].values():
            # Alocação = Provisão recebida líquida ou créditos positivos em tela
            cel["aloc"] = cel["prov"] if cel["prov"] > 0 else cel["cpos"]
            # Preserva cel["emp"] intacto com as Despesas Empenhadas reais do SIAFI (não sobrescrever com cneg!)

    anotar_trocas_nd(res)

    alertas = []
    for cod, d in res.items():
        if d["n"] == 0: continue
        saldo_calc = d["prov"] - d["conc"] - d["emp"]
        if abs(saldo_calc - d["cred"]) > 0.05:
            alertas.append(f"{d['nome']}: Crédito Disponível ({d['cred']:.2f}) difere de Recebido−Concedido−Empenhado ({saldo_calc:.2f}).")
        if d["emp"] < -0.01:
            alertas.append(f"{d['nome']}: Empenhado negativo ({d['emp']:.2f}).")

    return res, periodo, alertas

# ---------------- histórico ----------------
def atualizar_historico(res, data_str):
    os.makedirs(DATA, exist_ok=True)
    hist = []
    if os.path.exists(HISTFILE):
        try:
            with open(HISTFILE, "r", encoding="utf-8") as f:
                hist = json.load(f)
        except Exception:
            hist = []
    hist = [h for h in hist if h.get("data") != data_str]
    snap = {"data": data_str}
    for cod, _ in ALVOS:
        snap[cod] = {k: round(res[cod][k], 2) for k in ("prov", "conc", "cred", "emp", "liq", "pag")}
    snap["total"] = {k: round(sum(res[c][k] for c, _ in ALVOS), 2) for k in ("prov", "conc", "cred", "emp", "liq", "pag")}
    hist.append(snap)
    hist.sort(key=lambda h: h.get("data", ""))
    with open(HISTFILE, "w", encoding="utf-8") as f:
        json.dump(hist, f, ensure_ascii=False, indent=1)
    return hist

# ---------------- formatação ----------------
def _fmt(v):
    if v is None:
        return "0,00"
    cents = int(round(abs(float(v)) * 100))
    inteiro = cents // 100
    resto = cents % 100
    s_int = f"{inteiro:,}".replace(",", ".")
    return f"{s_int},{resto:02d}"

def brl(v):
    if v is None:
        return "R$ 0,00"
    cents = int(round(float(v) * 100))
    if cents == 0:
        return "R$ 0,00"
    prefix = "−R$ " if cents < 0 else "R$ "
    return prefix + _fmt(v)

def num(v):
    if v is None:
        return "0,00"
    cents = int(round(float(v) * 100))
    if cents == 0:
        return "0,00"
    prefix = "−" if cents < 0 else ""
    return prefix + _fmt(v)

def pct(a, b): return (100.0 * a / b) if b else 0.0

def abrev(v):
    a = abs(v); s = "−" if v < 0 else ""
    if a >= 1e6: return s + f"{a/1e6:.1f}".replace(".", ",") + " mi"
    if a >= 1e3: return s + f"{a/1e3:.0f} mil"
    return s + f"{a:.0f}"

def esc(s): return html.escape(str(s))

# ---------------- SVG ----------------
def _r(x, y, w, h, var, extra=""):
    fallback = "#10B981" if "success" in var else ("#F59E0B" if "warning" in var else ("#EF4444" if "danger" in var else "#2563EB"))
    return f'<rect x="{x:.1f}" y="{y:.1f}" width="{max(0,w):.1f}" height="{h:.1f}" style="fill:var(--{var}, {fallback})" {extra}/>'

def svg_util(recebido, empenhado, disponivel):
    """Barra empilhada de utilização: Recebido = Empenhado + Disponível."""
    if recebido <= 0:
        return '<p class="vazio">Sem provisão recebida</p>'
    x0, x1, y, h, W, H = 4, 636, 40, 32, 640, 92
    plot = x1 - x0
    fe = max(0.0, min(1.0, empenhado / recebido))
    we = plot * fe
    wd = plot - we
    pe, pd = pct(empenhado, recebido), pct(disponivel, recebido)
    return f'''<svg viewBox="0 0 {W} {H}" class="svg" role="img" aria-label="Utilização do crédito recebido">
<title>Provisão Recebida {brl(recebido)}: Empenhado {brl(empenhado)} ({pe:.1f}%) + Crédito Disponível {brl(disponivel)} ({pd:.1f}%)</title>
<text x="{x0}" y="20" class="s-lbl">PROVISÃO RECEBIDA TOTAL · {esc(brl(recebido))}</text>
<line x1="{x0}" y1="26" x2="{x1}" y2="26" class="s-brk"/><line x1="{x0}" y1="26" x2="{x0}" y2="32" class="s-brk"/><line x1="{x1}" y1="26" x2="{x1}" y2="32" class="s-brk"/>
{_r(x0, y, we, h, "warning-main", 'rx="6"')}
{_r(x0+we, y, wd, h, "success-main", 'rx="6"')}
<line x1="{x0+we:.1f}" y1="{y}" x2="{x0+we:.1f}" y2="{y+h}" style="stroke:var(--bg-surface);stroke-width:2.5"/>
<text x="{x0+8}" y="{y+h+17}" class="s-seg">Empenhado {esc(brl(empenhado))} · {pe:.1f}%</text>
<text x="{x1-8}" y="{y+h+17}" text-anchor="end" class="s-seg s-seg-ok">Crédito Disponível {esc(brl(disponivel))} · {pd:.1f}%</text>
</svg>'''

def svg_waterfall(recebido, empenhado, disponivel, mini=False):
    """Waterfall horizontal: Recebida → (−)Empenhado → (=)Disponível."""
    if recebido <= 0:
        return '<p class="vazio">Sem dados</p>'
    if mini:
        W, H, xL, rh, gap, fs = 360, 118, 112, 26, 10, 10
        L1, L2, L3 = "Recebido", "(−) Empenhado", "(=) Disponível"
    else:
        W, H, xL, rh, gap, fs = 720, 196, 190, 42, 16, 13
        L1, L2, L3 = "Provisão Recebida", "(−) Empenhado", "(=) Crédito Disponível"
    xR = W - 24
    plot = xR - xL
    R = recebido
    def X(v): return xL + (v / R) * plot
    y1 = 14; y2 = y1 + rh + gap; y3 = y2 + rh + gap
    xd = X(max(disponivel, 0))
    parts = [f'<svg viewBox="0 0 {W} {H}" class="svg" role="img" aria-label="Composição do crédito">',
             f'<title>Provisão Recebida {brl(recebido)} menos Empenhado {brl(empenhado)} igual a Crédito Disponível {brl(disponivel)}</title>',
             f'<desc>{esc(brl(recebido))} − {esc(brl(empenhado))} = {esc(brl(disponivel))}</desc>']
    # linha 1 — Recebida
    parts.append(_r(xL, y1, plot, rh, "primary-600", 'rx="5"'))
    parts.append(f'<text x="{xL-10}" y="{y1+rh/2+4:.0f}" text-anchor="end" class="s-cat">{esc(L1)}</text>')
    parts.append(f'<text x="{xR-8}" y="{y1+rh/2+4:.0f}" text-anchor="end" class="s-val s-on">{esc(brl(recebido))}</text>')
    # linha 2 — Empenhado (flutuante)
    we = plot - (xd - xL)
    parts.append(_r(xd, y2, we, rh, "warning-main", 'rx="5"'))
    parts.append(f'<text x="{xL-10}" y="{y2+rh/2+4:.0f}" text-anchor="end" class="s-cat">{esc(L2)}</text>')
    parts.append(f'<text x="{xd+8:.1f}" y="{y2+rh/2+4:.0f}" class="s-val s-on">−{esc(brl(empenhado).replace("R$ ","R$ "))}</text>')
    # linha 3 — Disponível
    parts.append(_r(xL, y3, xd - xL, rh, "success-main", 'rx="5"'))
    parts.append(f'<text x="{xL-10}" y="{y3+rh/2+4:.0f}" text-anchor="end" class="s-cat s-cat-ok">{esc(L3)}</text>')
    parts.append(f'<text x="{xd+8:.1f}" y="{y3+rh/2+4:.0f}" class="s-val s-ok">{esc(brl(disponivel))}</text>')
    # conectores tracejados
    parts.append(f'<line x1="{xR:.1f}" y1="{y1+rh}" x2="{xR:.1f}" y2="{y2}" class="s-conn"/>')
    parts.append(f'<line x1="{xd:.1f}" y1="{y2+rh}" x2="{xd:.1f}" y2="{y3}" class="s-conn"/>')
    parts.append('</svg>')
    return "".join(parts)

def svg_diverg(itens, titulo, max_itens=8):
    itens = [(k, v) for k, v in itens if round(v, 2) != 0]
    itens = sorted(itens, key=lambda x: abs(x[1]), reverse=True)
    resto = sum(v for _, v in itens[max_itens:])
    itens = itens[:max_itens]
    if round(resto, 2) != 0:
        itens.append(("Outras", resto))
    if not itens:
        return f'<div class="card chart"><div class="eyebrow">{esc(titulo)}</div><p class="vazio">Sem valores no período</p></div>'
    vmax = max(abs(v) for _, v in itens) or 1
    labW, rh, pad = 150, 32, 10
    tem_neg = any(v < 0 for _, v in itens)
    if tem_neg:
        zx = labW + 240
        half = 220
        W = zx + half + 115
    else:
        zx = labW + 16
        half = 400
        W = zx + half + 115
    H = pad * 2 + rh * len(itens) + 16
    el = [f'<line x1="{zx}" y1="{pad}" x2="{zx}" y2="{pad+rh*len(itens):.0f}" class="s-zero"/>']
    for i, (k, v) in enumerate(itens):
        y = pad + i * rh
        w = max(3, abs(v) / vmax * half)
        lbl = k if len(k) <= 24 else k[:23] + "…"
        el.append(f'<text x="{labW-8}" y="{y+rh/2+4:.0f}" text-anchor="end" class="s-cat">{esc(lbl)}</text>')
        if v >= 0:
            el.append(_r(zx, y+5, w, rh-10, "success-main", f'rx="4"><title>{esc(k)}: {esc(brl(v))}</title></rect'.replace("/>", ">")))
            el.append(f'<text x="{zx+w+8:.1f}" y="{y+rh/2+4:.0f}" class="s-num s-ok">{esc(num(v))}</text>')
        else:
            el.append(_r(zx-w, y+5, w, rh-10, "danger-main", f'rx="4"><title>{esc(k)}: {esc(brl(v))}</title></rect'.replace("/>", ">")))
            el.append(f'<text x="{zx-w-8:.1f}" y="{y+rh/2+4:.0f}" text-anchor="end" class="s-num s-neg">{esc(num(v))}</text>')
    svg = f'<svg viewBox="0 0 {W} {H}" class="svg" role="img" aria-label="{esc(titulo)}">{"".join(el)}</svg>'
    return f'<div class="card chart"><div class="eyebrow">{esc(titulo)}</div>{svg}</div>'

def svg_funil(cod, d):
    emp, liq, pag = d["emp"], d["liq"], d["pag"]
    base = emp or 1
    W, rh, gap, xL = 340, 26, 12, 110
    plot = W - xL - 75
    H = 18 + 3 * (rh + gap)
    rows = [("Empenhado", emp, "stg1", ""), ("Liquidado", liq, "stg2", f"{pct(liq,emp):.0f}% do emp."),
            ("Pago", pag, "stg3", f"{pct(pag,liq):.0f}% do liq.")]
    el = []
    for i, (nome, val, cls, conv) in enumerate(rows):
        y = 12 + i * (rh + gap)
        w = max(4, abs(val) / base * plot)
        el.append(f'<text x="{xL-10}" y="{y+rh/2+4:.0f}" text-anchor="end" class="s-cat">{nome}</text>')
        el.append(f'<rect x="{xL}" y="{y}" width="{w:.1f}" height="{rh}" rx="4" style="fill:var(--{cls})"><title>{nome}: {esc(brl(val))}</title></rect>')
        el.append(f'<text x="{xL+w+8:.1f}" y="{y+rh/2+4:.0f}" class="s-num s-on2">{esc(num(val))}</text>')
        if conv:
            el.append(f'<text x="{W-4}" y="{y+rh/2+4:.0f}" text-anchor="end" class="s-conv">{conv}</text>')
    svg = f'<svg viewBox="0 0 {W} {H}" class="svg" role="img" aria-label="Estágios {cod}">{"".join(el)}</svg>'
    return f'<div class="card chart"><div class="eyebrow">Estágios da Despesa · {esc(cod)} {esc(FONTE_CURTA[cod])}</div>{svg}</div>'

def svg_tendencia(hist):
    wk, order = {}, []
    for h in hist:
        try:
            y, m, dd = (int(x) for x in h["data"].split("-"))
            key = datetime.date(y, m, dd).isocalendar()[:2]
        except Exception:
            key = h.get("data")
        if key not in wk:
            order.append(key)
        wk[key] = h
    semanas = [wk[k] for k in order]
    pts = [(h["data"], h["total"]["cred"]) for h in semanas]
    W, H, pl, pb, pt, pr = 720, 220, 70, 36, 18, 80
    pw, ph = W - pl - pr, H - pb - pt
    vals = [v for _, v in pts]
    vmin, vmax = min(vals + [0]), max(vals + [1])
    rng = (vmax - vmin) or 1
    n = len(pts)
    def X(i): return pl + (pw * (i / (n - 1)) if n > 1 else pw / 2)
    def Y(v): return pt + ph - ((v - vmin) / rng * ph)
    el = []
    for t in range(4):
        val = vmin + rng * t / 3; y = Y(val)
        el.append(f'<line x1="{pl}" y1="{y:.1f}" x2="{W-pr}" y2="{y:.1f}" class="s-grid"/>')
        el.append(f'<text x="{pl-10}" y="{y+4:.1f}" text-anchor="end" class="s-ax">{esc(abrev(val))}</text>')
    if n > 1:
        line = "M" + " L".join(f"{X(i):.1f},{Y(v):.1f}" for i, (_, v) in enumerate(pts))
        area = f"M{X(0):.1f},{Y(vmin):.1f} L" + " L".join(f"{X(i):.1f},{Y(v):.1f}" for i, (_, v) in enumerate(pts)) + f" L{X(n-1):.1f},{Y(vmin):.1f} Z"
        el.append(f'<path d="{area}" class="s-area"/>')
        el.append(f'<path d="{line}" class="s-line"/>')
    step = max(1, n // 6)
    for i, (dt, v) in enumerate(pts):
        show = (i % step == 0 or i == n - 1)
        el.append(f'<circle cx="{X(i):.1f}" cy="{Y(v):.1f}" r="4" class="s-dot"><title>{esc(dt)}: {esc(brl(v))}</title></circle>')
        if show:
            el.append(f'<text x="{X(i):.1f}" y="{H-pb+18}" text-anchor="middle" class="s-ax">{dt[8:10]}/{dt[5:7]}</text>')
    if n >= 1:
        dt, v = pts[-1]
        el.append(f'<text x="{X(n-1):.1f}" y="{Y(v)-12:.1f}" text-anchor="end" class="s-num s-ok">{esc(brl(v))}</text>')
    nota = "" if n > 1 else '<p class="vazio">A curva semanal se desenvolve a partir da 2ª semana de histórico.</p>'
    svg = f'<svg viewBox="0 0 {W} {H}" class="svg" role="img" aria-label="Tendência semanal do Crédito Disponível">{"".join(el)}</svg>'
    return f'<div class="card chart wide"><div class="eyebrow">Tendência Histórica · Crédito Disponível Consolidado</div>{svg}{nota}</div>'

# ---------------- componentes HTML ----------------
def kpi_tile(label, valor, chip, cls, id_v=""):
    chip_html = f'<span class="chip">{esc(chip)}</span>' if chip else ""
    id_attr = f' id="{esc(id_v)}"' if id_v else ""
    return (f'<div class="kpi kpi-{cls}"><div class="kpi-l">{esc(label)}</div>'
            f'<div class="kpi-v num"{id_attr}>{esc(valor)}</div>{chip_html}</div>')

def uasg_card(cod, d):
    barp = pct(d["emp"], d["prov"])
    return (f'<div class="card uasg">'
            f'<div class="uasg-h"><span class="uasg-cod num">{esc(cod)}</span>'
            f'<span class="pill-fonte">{esc(FONTE_CURTA[cod])}</span>'
            f'<span class="uasg-nome">{esc(d["nome"].split("·")[1].strip())}</span></div>'
            f'<div class="uasg-disp"><span class="uasg-disp-l">Crédito Disponível</span>'
            f'<span class="uasg-disp-v num">{esc(brl(d["cred"]))}</span></div>'
            f'<div class="uasg-eq num">{esc(brl(d["prov"]))} <i>−</i> {esc(brl(d["emp"]))}</div>'
            f'{svg_waterfall(d["prov"], d["emp"], d["cred"], mini=True)}'
            f'<div class="uasg-exec"><div class="exec-l"><span>Empenhado / Recebido</span><span class="num">{barp:.1f}%</span></div>'
            f'<div class="exec-track"><div class="exec-fill" style="width:{min(barp,100):.1f}%"></div></div></div>'
            f'</div>')

def tabela_html(tid, celulas, com_fonte, ativo):
    """Relação de dotações e créditos por célula orçamentária no exercício."""
    cols = (["Fonte"] if com_fonte else []) + ["Ação", "PI", "ND", "Aplicação", "Recebido (líq)", "Empenhado", "Liquidado", "Crédito Disp."]
    ths = []
    for c in cols:
        numc = c in ("Recebido (líq)", "Empenhado", "Liquidado", "Crédito Disp.")
        cls = ' class="num"' if numc else ''
        ths.append(f'<th{cls} tabindex="0" role="button" aria-sort="none" onclick="bcmsSort(this)" onkeydown="if(event.key==\'Enter\'||event.key==\' \'){{event.preventDefault();bcmsSort(this)}}">{esc(c)}<span class="sort"></span></th>')
    body = []
    tot_cred = sum(c["cred"] for c in celulas)
    tot_aloc = sum(c["aloc"] for c in celulas)
    tot_emp  = sum(c["emp"]  for c in celulas)
    tot_liq  = sum(c.get("liq", 0.0) for c in celulas)
    n_com_saldo = sum(1 for c in celulas if c["cred"] > 0.005)
    n_zeradas   = len(celulas) - n_com_saldo
    for c in celulas:
        fonte_curta = FONTE_CURTA.get(c.get("uasg", ""), "")
        fonte = f'<td><span class="pill-fonte">{esc(fonte_curta)}</span></td>' if com_fonte else ''
        pi_desc = c.get("pinome") or c.get("pi_nome") or ""
        nd_desc = c.get("ndnome") or c.get("nd_nome") or ""
        if pi_desc and ("CONSUMO" in nd_desc.upper() or "SERVICOS" in nd_desc.upper() or "APLICACOES" in nd_desc.upper() or "PERMANENTE" in nd_desc.upper()):
            aplic = f'{nd_desc} · {pi_desc}'
        else:
            aplic = nd_desc or pi_desc or "—"
        cid = esc(c.get("cid", ""))
        is_zerada = c["cred"] <= 0.005
        liq_val = c.get("liq", 0.0)
        liq_fmt = esc(brl(liq_val)) if liq_val > 0.005 else '<span style="color:var(--ink-soft);">R$ 0,00</span>'
        cred_disp_html = (f'{esc(brl(c["cred"]))}<i class="chev" aria-hidden="true">›</i>'
                          if not is_zerada else
                          f'<span class="pill-100" title="Crédito 100% empenhado no exercício">100% Empenhado</span> {esc(brl(c["cred"]))}<i class="chev" aria-hidden="true">›</i>')
        search_cel = f'{c.get("uasg","")} {fonte_curta} {c["acao"]} {c["pi"]} {c.get("pi_nome","")} {c["nd"]} {c.get("nd_nome","")} {c.get("ncs_search","")}'
        body.append(
            f'<tr class="cel-row{" cel-zerada" if is_zerada else ""}" tabindex="0" role="button" data-cel="{cid}" data-cred="{c["cred"]:.2f}" '
            f'data-search="{esc(search_cel)}" '
            f'title="Ver as notas de crédito desta célula (descrição completa)" '
            f'onclick="bcmsCel(this)" onkeydown="if(event.key==\'Enter\'||event.key==\' \'){{event.preventDefault();bcmsCel(this)}}">'
            f'{fonte}<td>{esc(c["acao"])}</td><td class="mono2">{esc(c["pi"])}</td><td class="mono2">{esc(c["nd"])}</td>'
            f'<td class="obj" title="{esc(aplic)}" data-full-desc="{esc(aplic)}">{esc(aplic[:60])}' + (f' <span class="chip-prazo chip-prazo-{c["prazo_urgente"]["urgencia"]}">{esc(c["prazo_urgente"]["txt"])}</span>' if (c.get("prazo_urgente") and not is_zerada) else '') + '</td>'
            f'<td class="num" data-sort="{c["aloc"]:.2f}">{esc(brl(c["aloc"]))}</td>'
            f'<td class="num" data-sort="{c["emp"]:.2f}">{esc(brl(c["emp"]))}</td>'
            f'<td class="num" data-sort="{liq_val:.2f}">{liq_fmt}</td>'
            f'<td class="num anchor" data-sort="{c["cred"]:.2f}">{cred_disp_html}</td></tr>')
    ncols = len(cols)
    tfoot = (f'<tfoot><tr><td colspan="{ncols-4}" id="tf-lbl-{tid}">TOTAL · {len(celulas)} célula(s) orçamentária(s)</td>'
             f'<td class="num" id="tf-aloc-{tid}" data-sort="{tot_aloc:.2f}">{esc(brl(tot_aloc))}</td>'
             f'<td class="num" id="tf-emp-{tid}" data-sort="{tot_emp:.2f}">{esc(brl(tot_emp))}</td>'
             f'<td class="num" id="tf-liq-{tid}" data-sort="{tot_liq:.2f}">{esc(brl(tot_liq))}</td>'
             f'<td class="num anchor" id="tf-cred-{tid}" data-sort="{tot_cred:.2f}">{esc(brl(tot_cred))}</td></tr></tfoot>')
    disp_style = "" if ativo else ' style="display:none"'
    tgl_zero = (f'<label class="toggle-zero" title="Alternar visualização para focar apenas nas células com saldo disponível">'
                f'<input type="checkbox" id="chk-zero-{tid}" onchange="bcmsToggleZero(this,\'{tid}\')"> '
                f'Ocultar 100% empenhadas ({n_zeradas})</label>' if n_zeradas > 0 else '')
    return (f'<div class="tabpanel" id="{tid}" role="tabpanel"{disp_style}>'
            f'<div class="tbl-tools"><label class="visually-hidden" for="q-{tid}">Buscar</label>'
            f'<input type="search" id="q-{tid}" class="tbl-search" placeholder="Buscar por ação, PI, ND, aplicação ou palavras das NCs da célula…" oninput="bcmsSearch(this,\'{tid}\')">'
            f'{tgl_zero}'
            f'<button type="button" class="btn-excel" onclick="bcmsExportTable(this,\'{tid}\',\'creditos_exercicio_{tid}\')" title="Baixar dados em planilha formatada para Excel"><span class="btn-excel-ic">📊</span> Exportar Excel</button>'
            f'<span class="tbl-count" id="cnt-{tid}" data-unit="célula(s)" aria-live="polite">{len(celulas)} células ({n_com_saldo} com saldo)</span></div>'
            f'<div class="tbl-scroll"><table class="det"><thead><tr>{"".join(ths)}</tr></thead>'
            f'<tbody>{"".join(body)}</tbody>{tfoot}</table></div></div>')

# ---------------- página da unidade ----------------
def conteudo_unidade(res, hist, data_str, periodo, u, u_hist_items=None):
    if u_hist_items is None:
        u_hist_items = []
    ALVOS = _par(u); sfx = u["key"]
    tot = {k: sum(res[c][k] for c, _ in ALVOS) for k in ("prov", "conc", "cred", "emp", "liq", "pag", "n")}
    ger = obter_horario_brasilia().strftime("%d/%m/%Y às %H:%M")
    posicao = periodo if periodo else (data_str[8:10] + "/" + data_str[5:7] + "/" + data_str[0:4])

    delta_html = ""
    if len(hist) >= 2:
        dv = hist[-1]["total"]["cred"] - hist[-2]["total"]["cred"]
        if round(dv, 2) != 0:
            seta = "▲" if dv > 0 else "▼"
            cls = "up" if dv > 0 else "down"
            delta_html = f'<div class="delta {cls}"><span>{seta}</span> {esc(num(dv))} <small>vs. dia anterior</small></div>'
        else:
            delta_html = '<div class="delta flat">Sem variação vs. dia anterior</div>'
    else:
        delta_html = '<div class="delta flat">1º dia de histórico</div>'

    kpis = (kpi_tile("Provisão Recebida", brl(tot["prov"]), "", "prov") +
            kpi_tile("Empenhado", brl(tot["emp"]), f'{pct(tot["emp"],tot["prov"]):.1f}% do recebido', "emp") +
            kpi_tile("Liquidado", brl(tot["liq"]), f'{pct(tot["liq"],tot["emp"]):.1f}% do empenhado', "liq") +
            kpi_tile("Pago", brl(tot["pag"]), f'{pct(tot["pag"],tot["liq"]):.1f}% do liquidado', "pag"))

    cards_uasg = "".join(uasg_card(cod, res[cod]) for cod, _ in ALVOS)

    acao, nd, nd_nome = {}, {}, {}
    for cod, _ in ALVOS:
        for k, v in res[cod]["por_acao"].items(): acao[k] = acao.get(k, 0) + v
        for k, v in res[cod]["por_nd"].items(): nd[k] = nd.get(k, 0) + v
        nd_nome.update(res[cod]["nd_nome"])
    nd_lbl = {(f'{k} {nd_nome.get(k,"")[:18]}').strip(): v for k, v in nd.items()}
    ch_acao = svg_diverg(acao.items(), "Crédito Disponível por Ação (R$)")
    ch_nd = svg_diverg(nd_lbl.items(), "Crédito Disponível por Natureza de Despesa (R$)")
    funis = "".join(svg_funil(cod, res[cod]) for cod, _ in ALVOS)
    trend = svg_tendencia(hist)

    lin_idx = {}
    for cod, _ in ALVOS:
        for L in res[cod]["linhas"]:
            lin_idx.setdefault((cod, L["acao"], L["pi"], L["nd"]), []).append(L)
    celdata = {}
    cid_map = {}
    cid_seq = [0]
    def cid_for(uasg, c):
        key = (uasg, c["acao"], c["pi"], c["nd"])
        cid = cid_map.get(key)
        if cid is None:
            cid_seq[0] += 1
            cid = "%s_c%d" % (sfx, cid_seq[0])
            cid_map[key] = cid
            linhas_cel = lin_idx.get(key, [])
            ncs = []
            soma_centavos = 0.0
            prazos_positivos = []
            for L in linhas_cel:
                if not L.get("nc") or str(L["nc"]).strip() == '-9' or eh_nc_oculta(L.get("nc"), uasg):
                    continue
                v_nc = round(L.get("prov") or L.get("cred", 0.0), 2)
                op_nome = L["op"]
                if v_nc < 0 and abs(v_nc) < 1.00:
                    soma_centavos += v_nc
                    op_nome = "AJUSTE TÉCNICO DE CENTAVOS"
                obj_nc = (L.get("nc_origem", {}) or {}).get("obj") or L["obj"]
                p_nc = extrair_prazo_empenho(obj_nc)
                if v_nc > 0 and p_nc and p_nc.get("urgencia") in ("critica", "atencao", "normal"):
                    prazos_positivos.append(p_nc)
                ncs.append([L["nc"], op_nome, v_nc, obj_nc, L.get("emit", ""), L.get("dia", ""), p_nc])
            ncs.sort(key=lambda x: -x[2])

            prazo_urgente = None
            if c["cred"] > 0.005 and prazos_positivos:
                criticos = [p for p in prazos_positivos if p["urgencia"] == "critica"]
                atencao = [p for p in prazos_positivos if p["urgencia"] == "atencao"]
                normais = [p for p in prazos_positivos if p["urgencia"] == "normal"]
                if criticos:
                    prazo_urgente = criticos[0]
                elif atencao:
                    prazo_urgente = atencao[0]
                elif normais:
                    prazo_urgente = normais[0]
            c["prazo_urgente"] = prazo_urgente

            celdata[cid] = {"t": f'{c["acao"]} · PI {c["pi"]} · ND {c["nd"]}', "nome": c.get("nd_nome", ""),
                            "u": FONTE_CURTA.get(uasg, ""), "uasg": uasg,
                            "acao": c["acao"], "pi": c["pi"], "pinome": c.get("pi_nome", ""),
                            "nd": c["nd"], "ndnome": c.get("nd_nome", ""),
                            "r": round(c["aloc"], 2), "e": round(c["emp"], 2), "l": round(c.get("liq", 0.0), 2),
                            "p": round(c.get("pag", 0.0), 2), "d": round(c["cred"], 2),
                            "ajuste_centavos": round(soma_centavos, 2), "prazo_urgente": prazo_urgente, "ncs": ncs}
        c["cid"] = cid
        c["ncs_search"] = " ".join(
            f'{n[0]} {n[1]} {n[3]} {n[4]} {obter_extra_nc(n[0], n[4])}'
            for n in celdata[cid].get("ncs", [])
        )
        return cid
    def celulas_todas(cod):
        cl = [c for c in res[cod]["celulas"].values() if c["aloc"] > 0.005 or c["cred"] > 0.005]
        cl.sort(key=lambda x: (-x["cred"], -x["aloc"]))
        for c in cl:
            cid_for(cod, c)
        return cl
    def celulas_pos(cod):
        return [c for c in celulas_todas(cod) if c["cred"] > 0.005]
    cons_cel = []
    for cod, _ in ALVOS:
        for c in celulas_todas(cod):
            cons_cel.append({**c, "uasg": cod, "cid": cid_for(cod, c)})
    cons_cel.sort(key=lambda x: (-x["cred"], -x["aloc"]))
    ogu_c, fex_c = ALVOS[0][0], ALVOS[1][0]
    cel_ogu = celulas_todas(ogu_c)
    cel_fex = celulas_todas(fex_c)
    abas = (f'<button class="tab on" role="tab" aria-selected="true" tabindex="0" onclick="bcmsTab(this,\'tab-cons-{sfx}\')" onkeydown="bcmsTabKey(event,this)">Consolidado ({len(cons_cel)})</button>'
            f'<button class="tab" role="tab" aria-selected="false" tabindex="-1" onclick="bcmsTab(this,\'tab-{ogu_c}\')" onkeydown="bcmsTabKey(event,this)">{ogu_c} · OGU ({len(cel_ogu)})</button>'
            f'<button class="tab" role="tab" aria-selected="false" tabindex="-1" onclick="bcmsTab(this,\'tab-{fex_c}\')" onkeydown="bcmsTabKey(event,this)">{fex_c} · FEx ({len(cel_fex)})</button>')
    tabs = (tabela_html(f"tab-cons-{sfx}", cons_cel, True, True) +
            tabela_html(f"tab-{ogu_c}", cel_ogu, False, False) +
            tabela_html(f"tab-{fex_c}", cel_fex, False, False))

    movs = []
    for cod, _ in ALVOS:
        for L in res[cod]["linhas"]:
            if not L["nc"] or eh_nc_oculta(L["nc"], cod):
                continue
            try:
                dd, mm, yy = L.get("dia", "").split("/")
                dt = datetime.date(int(yy), int(mm), int(dd))
            except Exception:
                dt = None
            movs.append({**L, "uasg": cod, "dt": dt})
    ncdata = {}
    for i, m in enumerate(movs, 1):
        nid = "%s_n%d" % (sfx, i)
        m["nid"] = nid
        ncdata[nid] = {"nc": m["nc"], "u": FONTE_CURTA.get(m["uasg"], ""), "acao": m["acao"],
                       "pi": m["pi"], "nd": m["nd"], "ndn": m.get("nd_desc", ""), "op": m["op"],
                       "dia": m.get("dia", ""), "val": round(m["cred"], 2), "obj": m["obj"]}
    datas = sorted({m["dt"] for m in movs if m["dt"]}, reverse=True)
    max_date = datas[0] if datas else None
    fmt_d = lambda d: d.strftime("%d/%m/%Y") if d else "—"
    daily = sorted([m for m in movs if m["dt"] == max_date] if max_date else [], key=lambda x: x["cred"], reverse=True)
    rec_d = sum(m["cred"] for m in daily if m["cred"] > 0)
    red_d = sum(m["cred"] for m in daily if m["cred"] < 0)

    def _th(h, numc, sortable=True):
        cls = ' class="num"' if numc else ''
        if not sortable:
            return f'<th{cls}>{esc(h)}</th>'
        return (f'<th{cls} tabindex="0" role="button" aria-sort="none" onclick="bcmsSort(this)" '
                f'onkeydown="if(event.key===\'Enter\'||event.key===\' \'){{event.preventDefault();bcmsSort(this)}}">{esc(h)}<span class="sort"></span></th>')

    def mov_row(m):
        neg = ' cell-neg' if m["cred"] < 0 else ''
        org_m = m.get("nc_origem") or {}
        obj_m = org_m.get("obj") or m.get("obj") or ""
        extra_m = obter_extra_nc(m["nc"], m.get("emit", ""))
        search_m = f'{m["nc"]} {m["uasg"]} {FONTE_CURTA.get(m["uasg"],"")} {m["acao"]} {m.get("pi","")} {m.get("pi_nome","")} {m["nd"]} {m.get("nd_desc","")} {m["op"]} {m.get("emit","")} {m.get("obj","")} {org_m.get("nc","")} {org_m.get("obj","")} {extra_m}'
        op_title = f'{m["op"]} — {obj_m}' if obj_m else m["op"]
        sub_obj = f'<div style="font-size:0.74rem;color:var(--ink-muted);margin-top:2px;font-weight:400;">{esc(obj_m[:85]) + ("…" if len(obj_m) > 85 else "")}</div>' if obj_m else ''
        return (f'<tr class="cel-row" tabindex="0" role="button" data-nc="{esc(m["nid"])}" data-search="{esc(search_m)}" title="Detalhar a NC" '
                f'onclick="bcmsNC(this)" onkeydown="if(event.key===\'Enter\'||event.key===\' \'){{event.preventDefault();bcmsNC(this)}}">'
                f'<td class="mono2">{esc(m["nc"])}</td><td><span class="pill-fonte">{esc(FONTE_CURTA[m["uasg"]])}</span></td>'
                f'<td>{esc(m["acao"])}</td><td class="mono2">{esc(m["nd"])}</td>'
                f'<td class="obj" title="{esc(op_title)}" data-full-desc="{esc(op_title)}"><div>{esc(m["op"][:32])}</div>{sub_obj}</td>'
                f'<td class="num anchor{neg}" data-sort="{m["cred"]:.2f}">{esc(brl(m["cred"]))}<i class="chev" aria-hidden="true">›</i></td></tr>')

    def mov_tabela(tid, lst):
        if not lst:
            return '<p class="vazio">Sem movimentação de NC neste período.</p>'
        ths = _th("NC", False) + _th("Fonte", False) + _th("Ação", False) + _th("ND", False) + _th("Operação / Objeto", False) + _th("Valor", True)
        body = "".join(mov_row(m) for m in lst)
        return (f'<div class="tbl-tools"><label class="visually-hidden" for="q-{tid}">Buscar</label>'
                f'<input type="search" id="q-{tid}" class="tbl-search" placeholder="Buscar por NC, ação, PI, ND, operação ou palavras da descrição…" oninput="bcmsSearch(this,\'{tid}\')">'
                f'<button type="button" class="btn-excel" onclick="bcmsExportTable(this,\'{tid}\',\'movimentacao_{tid}\')" title="Baixar movimentação em Excel"><span class="btn-excel-ic">📊</span> Exportar Excel</button>'
                f'<span class="tbl-count" id="cnt-{tid}" data-unit="NC(s)" aria-live="polite">{len(lst)} NC(s)</span></div>'
                f'<div class="tbl-scroll" id="{tid}"><table class="det"><thead><tr>{ths}</tr></thead><tbody>{body}</tbody></table></div>')

    week_days = datas[:7]
    week_rows, tot_rec, tot_red, n_week = [], 0.0, 0.0, 0
    daydata = {}
    for idx, d in enumerate(week_days):
        dm = [m for m in movs if m["dt"] == d]
        rec = sum(m["cred"] for m in dm if m["cred"] > 0)
        red = sum(m["cred"] for m in dm if m["cred"] < 0)
        tot_rec += rec; tot_red += red; n_week += len(dm)
        dk = "%s_d%d" % (sfx, idx)
        daydata[dk] = {"d": fmt_d(d), "n": len(dm), "rec": round(rec, 2), "red": round(red, 2), "liq": round(rec + red, 2),
                       "ncs": sorted([[m["nc"], FONTE_CURTA[m["uasg"]], m["op"], round(m["cred"], 2), m["obj"]] for m in dm],
                                     key=lambda x: -x[3])}
        week_rows.append((d, len(dm), rec, red, rec + red, dk))

    def semana_tabela(rows):
        if not rows:
            return '<p class="vazio">Sem movimentação na última semana.</p>'
        heads = _th("Dia", False, False) + _th("Nº NC", True, False) + _th("Recebido (+)", True, False) + _th("Reduções (−)", True, False) + _th("Líquido", True, False)
        body = ""
        for d, n, rec, red, liq, dk in rows:
            body += (f'<tr class="cel-row" tabindex="0" role="button" data-day="{dk}" title="Ver as NCs deste dia" '
                     f'onclick="bcmsDay(this)" onkeydown="if(event.key===\'Enter\'||event.key===\' \'){{event.preventDefault();bcmsDay(this)}}">'
                     f'<td class="mono2">{fmt_d(d)}</td><td class="num">{n}</td>'
                     f'<td class="num col-pos">{esc(brl(rec))}</td><td class="num col-neg">{esc(brl(red))}</td>'
                     f'<td class="num anchor">{esc(brl(liq))}<i class="chev" aria-hidden="true">›</i></td></tr>')
        foot = (f'<tfoot><tr><td>TOTAL</td><td class="num">{n_week}</td>'
                f'<td class="num">{esc(brl(tot_rec))}</td><td class="num">{esc(brl(tot_red))}</td>'
                f'<td class="num anchor">{esc(brl(tot_rec + tot_red))}</td></tr></tfoot>')
        return f'<div class="tbl-scroll"><table class="det"><thead><tr>{heads}</tr></thead><tbody>{body}</tbody>{foot}</table></div>'

    asof = max_date or datetime.date.today()
    rec_por_cel = {}
    for cod, _ in ALVOS:
        for L in res[cod]["linhas"]:
            if eh_nc_oculta(L.get("nc"), cod):
                continue
            if L["cred"] > 0 and L.get("dia"):
                try:
                    dd, mm, yy = L["dia"].split("/"); dt = datetime.date(int(yy), int(mm), int(dd))
                except Exception:
                    dt = None
                if dt:
                    rec_por_cel.setdefault((cod, L["acao"], L["pi"], L["nd"]), []).append({**L, "dt": dt})

    emtela_ncs = []
    for cod, _ in ALVOS:
        for cl in celulas_pos(cod):
            recs = sorted(rec_por_cel.get((cod, cl["acao"], cl["pi"], cl["nd"]), []),
                          key=lambda L: L["dt"], reverse=True)
            restante = cl["cred"]
            for L in recs:
                if restante <= 0.005:
                    break
                val_nc = min(L["cred"], restante)
                restante -= val_nc
                dt = L["dt"]
                dias = (asof - dt).days if dt else None
                emtela_ncs.append({
                    "uasg": cod,
                    "fonte": FONTE_CURTA.get(cod, ""),
                    "nc": L.get("nc") or "(sem número)",
                    "acao": cl["acao"],
                    "pi": cl["pi"],
                    "pi_nome": cl.get("pi_nome", ""),
                    "nd": cl["nd"],
                    "nd_nome": cl.get("nd_nome", ""),
                    "obj": L.get("obj", "") or "(sem descrição)",
                    "op": L.get("op", ""),
                    "emit": L.get("emit", ""),
                    "dia": L.get("dia", ""),
                    "dt": dt,
                    "dias": dias,
                    "cred": val_nc,
                    "cid": cl.get("cid", ""),
                    "nd_de": L.get("nd_de", ""),
                    "nc_origem": L.get("nc_origem"),
                })
            if restante > 0.005:
                emtela_ncs.append({
                    "uasg": cod,
                    "fonte": FONTE_CURTA.get(cod, ""),
                    "nc": "(Saldo em tela)",
                    "acao": cl["acao"],
                    "pi": cl["pi"],
                    "pi_nome": cl.get("pi_nome", ""),
                    "nd": cl["nd"],
                    "nd_nome": cl.get("nd_nome", ""),
                    "obj": f"Saldo remanescente em tela da célula {cl['acao']} · PI {cl['pi']} · ND {cl['nd']}",
                    "op": "SALDO REMANESCENTE",
                    "emit": "",
                    "dia": "",
                    "dt": None,
                    "dias": None,
                    "cred": restante,
                    "cid": cl.get("cid", "")
                })

    emtela_ncs.sort(key=lambda x: (x["dias"] if x["dias"] is not None else -1, x["cred"]), reverse=True)
    # Dados por LINHA em tela (uma NC específica), para o detalhamento não misturar NCs
    # de objetos diferentes que apenas compartilham o mesmo PI.
    teladata = {}
    for _i, _c in enumerate(emtela_ncs, 1):
        _tid = "%s_t%d" % (sfx, _i)
        _c["tid"] = _tid
        _org = _c.get("nc_origem") or {}
        teladata[_tid] = {
            "nc": _c["nc"], "uasg": _c["uasg"], "u": _c.get("fonte", ""),
            "acao": _c["acao"], "pi": _c["pi"], "pinome": _c.get("pi_nome", ""),
            "nd": _c["nd"], "ndnome": _c.get("nd_nome", ""),
            "v": round(_c["cred"], 2), "dias": _c["dias"], "dia": _c.get("dia", ""),
            "obj": _c.get("obj", ""), "op": _c.get("op", ""), "emit": _c.get("emit", ""),
            "cid": _c.get("cid", ""), "nd_de": _c.get("nd_de", ""),
            "org": ({"nc": _org.get("nc", ""), "obj": _org.get("obj", ""), "dia": _org.get("dia", ""),
                     "emit": _org.get("emit", "")} if _org else None),
        }
    tot_emtela = sum(c["cred"] for c in emtela_ncs)
    idades = [c["dias"] for c in emtela_ncs if c["dias"] is not None]
    idade_media = round(sum(idades) / len(idades)) if idades else 0
    idade_max = max(idades) if idades else 0

    def et_row(c):
        pi_desc = c.get("pinome") or c.get("pi_nome") or ""
        nd_desc = c.get("ndnome") or c.get("nd_nome") or ""
        if pi_desc and ("CONSUMO" in nd_desc.upper() or "SERVICOS" in nd_desc.upper() or "APLICACOES" in nd_desc.upper() or "PERMANENTE" in nd_desc.upper()):
            aplic = f'{nd_desc} · {pi_desc}'
        else:
            aplic = nd_desc or pi_desc or "—"
        acao_nd = f'{c["acao"]} · {c["nd"]}'
        dias = c["dias"]
        if dias is None:
            dcls, dtxt, dsort = "badge-age age-none", "—", -1
        else:
            if dias > 60:
                dcls = "badge-age age-red"
            elif dias > 30:
                dcls = "badge-age age-amber"
            else:
                dcls = "badge-age age-green"
            dtxt = f'{dias}d'
            dsort = dias
        refd = c["dt"].strftime("%d/%m/%y") if c["dt"] else "—"
        cid = esc(c.get("cid", ""))
        # Troca de ND: a descrição própria ("MUDANÇA DE ND", "DETALHAMENTO…") não diz o objeto.
        # Mostra o objeto REAL da NC de origem, sinalizando a troca, mas preserva ambos para busca.
        org = c.get("nc_origem")
        own_obj = c.get("obj", "") or ""
        if org and org.get("obj"):
            org_obj = org["obj"]
            if own_obj and own_obj != org_obj and not _eh_troca_nd(own_obj):
                raw_desc_completa = f"{org_obj} [{own_obj}]"
            else:
                raw_desc_completa = org_obj
            desc_completa = esc(raw_desc_completa)
            selo = f'<span class="tag-nd" title="Crédito recebido por mudança de ND (de {esc(c.get("nd_de",""))} para {esc(c["nd"])}) — objeto herdado da NC de origem {esc(org["nc"])}">↪ ND {esc(c.get("nd_de",""))}</span> '
        else:
            raw_desc_completa = own_obj
            desc_completa = esc(raw_desc_completa)
            selo = ""
        desc_resumo = desc_completa[:118] + ("…" if len(desc_completa) > 118 else "")
        desc_resumo = selo + desc_resumo
        # nº curto da NC (o completo fica no title e no modal): "160504…2026NC401667" -> "NC 401667 · 160504"
        nc_full = str(c["nc"] or "")
        m_nc = re.search(r"NC(\d+)$", nc_full)
        if m_nc:
            nc_lbl = f'<span class="nc-num">NC {esc(m_nc.group(1))}</span> <span class="nc-ug">· {esc(nc_full[:6])}</span>'
        else:
            nc_lbl = f'<span class="nc-num">{esc(nc_full)}</span>'
        tid = esc(c.get("tid", ""))
        faixa = "none" if dias is None else ("r" if dias > 60 else ("a" if dias > 30 else "v"))
        extra_txt = obter_extra_nc(nc_full, c.get("emit", ""))
        search_blob = (
            f'{nc_full} {c.get("uasg","")} {c.get("fonte","")} {c.get("acao","")} '
            f'{c.get("pi","")} {c.get("pi_nome","")} {c.get("nd","")} {c.get("nd_nome","")} '
            f'{c.get("op","")} {c.get("emit","")} {c.get("dia","")} {own_obj} '
            f'{org.get("nc","") if org else ""} {org.get("obj","") if org else ""} '
            f'{c.get("nd_de","")} {extra_txt}'
        )
        return (f'<tr class="cel-row" tabindex="0" role="button" data-tela="{tid}" data-cel="{cid}" '
                f'data-fonte="{esc(c.get("fonte",""))}" data-acao="{esc(c["acao"])}" data-nd="{esc(c["nd"])}" '
                f'data-faixa="{faixa}" data-val="{c["cred"]:.2f}" data-search="{esc(search_blob)}" '
                f'title="Clique para ver o que está em tela desta NC" '
                f'onclick="bcmsTela(this)" onkeydown="if(event.key===\'Enter\'||event.key===\' \'){{event.preventDefault();bcmsTela(this)}}">'
                f'<td><span class="pill-fonte">{esc(c["fonte"])}</span></td>'
                f'<td class="mono2" title="{esc(nc_full)}">{nc_lbl}</td>'
                f'<td class="mono2">{esc(acao_nd)}</td>'
                f'<td class="obj" title="{desc_completa}" data-full-desc="{desc_completa}" data-selo-html="{esc(selo)}">{desc_resumo}</td>'
                f'<td class="mono2">{esc(refd)}</td>'
                f'<td class="num anchor" data-sort="{c["cred"]:.2f}">{esc(brl(c["cred"]))}</td>'
                f'<td class="num" data-sort="{dsort}"><span class="{dcls}">{dtxt}</span><i class="chev" aria-hidden="true">›</i></td></tr>')

    et_ths = (
        _th("Fonte", False) +
        _th("NC", False) +
        _th("Ação · ND", False) +
        _th("Descrição do objeto da NC", False) +
        _th("Recebido em", False) +
        _th("Crédito em Tela", True) +
        _th("Idade", True)
    )

    # opções dos filtros — só o que existe de fato nesta unidade
    _fontes = sorted({c.get("fonte", "") for c in emtela_ncs if c.get("fonte")})
    _acoes = sorted({c["acao"] for c in emtela_ncs if c["acao"]})
    _nds = sorted({c["nd"] for c in emtela_ncs if c["nd"]})
    _nd_lbl = {}
    for _c in emtela_ncs:
        if _c["nd"] and _c["nd"] not in _nd_lbl and _c.get("nd_nome"):
            _nd_lbl[_c["nd"]] = _c["nd_nome"]
    opt_fonte = '<option value="">Fonte: todas</option>' + "".join(
        f'<option value="{esc(_f)}">{esc(_f)}{" · OGU (Orçamento Geral da União)" if _f == "160" else (" · FEx (Fundo do Exército)" if _f == "167" else "")}</option>' for _f in _fontes)
    opt_acao = '<option value="">Ação: todas</option>' + "".join(
        f'<option value="{esc(_a)}">{esc(_a)}</option>' for _a in _acoes)
    opt_nd = '<option value="">ND: todas</option>' + "".join(
        f'<option value="{esc(_n)}">{esc(_n)}{esc(" — " + _nd_lbl[_n][:26]) if _nd_lbl.get(_n) else ""}</option>'
        for _n in _nds)
    _cb = "bcmsFiltra('%s')" % sfx
    _cbl = "bcmsLimpaFiltros('%s')" % sfx

    emtela_html = (
        '<section class="sec"><div class="eyebrow">Créditos em tela — por Nota de Crédito (NC)</div>'
        '<div class="et-head">'
        f'<div class="et-kpi et-hero"><span>Crédito Disponível em tela</span><b class="num">{esc(brl(tot_emtela))}</b></div>'
        f'<div class="et-kpi"><span>Notas de Crédito</span><b class="num">{len(emtela_ncs)}</b></div>'
        f'<div class="et-kpi"><span>Idade média</span><b class="num">{idade_media} <small class="et-unit">dias</small></b></div>'
        f'<div class="et-kpi"><span>Mais antigo</span><b class="num">{idade_max} <small class="et-unit">dias</small></b></div>'
        f'<div class="et-action"><button type="button" class="btn-excel btn-excel-lg" onclick="bcmsExportTable(this,\'tab-emtela-{sfx}\',\'creditos_em_tela_nc_{sfx}\')" title="Baixar relatório detalhado de créditos por NC em planilha Excel"><span class="btn-excel-ic">📥</span> Baixar Relatório NC em Excel</button></div>'
        f'<div class="et-meta">Posição {esc(posicao)}<br><span class="rh-delay">⏱ dados com ~24h de defasagem</span></div></div>'
        '<p class="sec-nota">Relação dos <b>créditos disponíveis por Nota de Crédito (NC)</b> com descrição completa do objeto e <b>dias em tela</b> (desde o lançamento da NC). '
        '<b>Clique em uma linha</b> para abrir a ficha completa. Legenda de idade: <span class="badge-age age-green">≤30d</span> recente · <span class="badge-age age-amber">31–60d</span> atenção · <span class="badge-age age-red">&gt;60d</span> crítico.</p>'
        f'<div class="tbl-tools"><label class="visually-hidden" for="q-tab-emtela-{sfx}">Buscar</label>'
        f'<input type="search" id="q-tab-emtela-{sfx}" class="tbl-search" placeholder="Buscar por NC, Ação, PI, ND ou qualquer palavra da descrição completa (com ou sem acento)…" oninput="{_cb}">'
        f'<button type="button" class="btn-excel" onclick="bcmsExportTable(this,\'tab-emtela-{sfx}\',\'creditos_em_tela_nc_{sfx}\')" title="Exporta exatamente as linhas visíveis, conforme os filtros aplicados"><span class="btn-excel-ic">📊</span> Exportar Excel</button>'
        f'<span class="tbl-count" id="cnt-tab-emtela-{sfx}" data-unit="NC(s) em tela" aria-live="polite">{len(emtela_ncs)} NC(s) em tela</span></div>'
        f'<div class="tbl-filtros" id="flt-{sfx}" role="group" aria-label="Filtros da lista de créditos em tela">'
        '<span class="flt-lbl">Filtrar:</span>'
        f'<select class="flt" id="f-fonte-{sfx}" aria-label="Filtrar por fonte" onchange="{_cb}">{opt_fonte}</select>'
        f'<select class="flt" id="f-acao-{sfx}" aria-label="Filtrar por ação de governo" onchange="{_cb}">{opt_acao}</select>'
        f'<select class="flt" id="f-nd-{sfx}" aria-label="Filtrar por natureza de despesa" onchange="{_cb}">{opt_nd}</select>'
        f'<select class="flt" id="f-idade-{sfx}" aria-label="Filtrar por idade em tela" onchange="{_cb}">'
        '<option value="">Idade: todas</option><option value="v">≤ 30 dias</option>'
        '<option value="a">31 a 60 dias</option><option value="r">&gt; 60 dias</option></select>'
        f'<button type="button" class="flt-limpa" onclick="{_cbl}" title="Limpar todos os filtros">✕ Limpar</button>'
        f'<span class="flt-resumo" id="flt-res-{sfx}" aria-live="polite"></span></div>'
        f'<div id="et-hist-bridge-{sfx}" class="et-hist-bridge" style="display:none" aria-live="polite"></div>'
        f'<div class="tbl-scroll" id="tab-emtela-{sfx}"><table class="det det-compact"><thead><tr>{et_ths}</tr></thead>'
        f'<tbody>{"".join(et_row(c) for c in emtela_ncs)}</tbody>'
        f'<tfoot><tr><td colspan="5">TOTAL · {len(emtela_ncs)} Nota(s) de Crédito em tela</td><td class="num anchor">{esc(brl(tot_emtela))}</td><td>—</td></tr></tfoot></table></div></section>'
    )

    resumo_html = (
        emtela_html
        + f'<section class="sec"><div class="eyebrow">Movimentação de NC — {fmt_d(max_date)} (dia anterior)</div>'
        f'<p class="sec-nota">Notas de crédito com lançamento em <b>{fmt_d(max_date)}</b> (último dia com movimento — dados com ~24h de defasagem): '
        f'<b>{len(daily)}</b> NC(s) · Recebido <b>{esc(brl(rec_d))}</b> · Reduções <b>{esc(brl(red_d))}</b> · Líquido <b>{esc(brl(rec_d + red_d))}</b>. '
        'Clique em uma NC para detalhá-la.</p>'
        + mov_tabela(f"mov-dia-{sfx}", daily) + '</section>'
        '<section class="sec"><div class="eyebrow">Resumo semanal — últimos 7 dias com movimentação</div>'
        '<p class="sec-nota">Movimentação de NC por dia: recebimentos (+), reduções/anulações (−) e líquido. <b>Clique em um dia</b> para ver as NCs daquele dia.</p>'
        + semana_tabela(week_rows) + '</section>'
    )

    conc_box = ""
    if tot.get("conc", 0.0) > 0.005:
        conc_box = (
            f'<span class="hero-eq-sign">−</span>'
            f'<div class="hero-eq-box"><span class="eq-tag">CONCEDIDO</span><span class="eq-val num">{esc(brl(tot["conc"]))}</span></div>'
        )

    hero_eq = (
        f'<div class="hero-eq-box"><span class="eq-tag">RECEBIDO</span><span class="eq-val num">{esc(brl(tot["prov"]))}</span></div>'
        f'{conc_box}'
        f'<span class="hero-eq-sign">−</span>'
        f'<div class="hero-eq-box"><span class="eq-tag">EMPENHADO</span><span class="eq-val num eq-emp">{esc(brl(tot["emp"]))}</span></div>'
        f'<span class="hero-eq-sign">=</span>'
        f'<div class="hero-eq-box eq-highlight"><span class="eq-tag">DISPONÍVEL</span><span class="eq-val num eq-disp">{esc(brl(tot["cred"]))}</span></div>'
    )
    # ---- Seção Histórico Completo da Unidade ----
    tot_u_ncs = len(set(x["nc"] for x in u_hist_items))
    tot_u_prov = sum(x["prov"] for x in u_hist_items)
    tot_u_emp  = sum(x["emp"]  for x in u_hist_items)
    tot_u_cred = sum(x["cred"] for x in u_hist_items)

    u_ptres_set = set(x["ptres"] for x in u_hist_items if x.get("ptres"))
    u_meses_set = set(x["mes"] for x in u_hist_items if x.get("mes"))
    opt_u_ptres = '<option value="">Ação: todas</option>' + "".join(
        f'<option value="{esc(p)}">{esc(p)}</option>' for p in sorted(u_ptres_set)
    )
    opt_u_meses = (
        '<option value="">Período: todos</option>'
        '<optgroup label="Trimestres">'
        '<option value="T1">1º Trimestre (Jan–Mar)</option>'
        '<option value="T2">2º Trimestre (Abr–Jun)</option>'
        '<option value="T3">3º Trimestre (Jul–Set)</option>'
        '<option value="T4">4º Trimestre (Out–Dez)</option>'
        '</optgroup>'
        '<optgroup label="Meses">'
        + "".join(f'<option value="{esc(m)}">{esc(m)}</option>' for m in sorted(u_meses_set, reverse=True))
        + '</optgroup>'
    )

    u_sigla = esc(u['sigla'])
    u_nome = esc(u['nome'])
    u_ogu = esc(str(u['ogu']))
    u_fex = esc(str(u['fex']))

    u_head_html = (
        f'<div class="et-head">'
        f'<div class="et-kpi et-hero"><span>Saldo Disponível</span><b class="num" id="kpi-uhist-cred-{sfx}">{esc(brl(tot_u_cred))}</b></div>'
        f'<div class="et-kpi"><span>Notas de Crédito</span><b class="num" id="kpi-uhist-total-{sfx}">{tot_u_ncs}</b></div>'
        f'<div class="et-kpi"><span>Provisão Recebida</span><b class="num" id="kpi-uhist-prov-{sfx}">{esc(brl(tot_u_prov))}</b></div>'
        f'<div class="et-kpi"><span>Total Empenhado</span><b class="num" id="kpi-uhist-emp-{sfx}">{esc(brl(tot_u_emp))}</b></div>'
        f'<div class="et-action"><button type="button" class="btn-excel btn-excel-lg" onclick="bcmsExportUHistExcel(\'{sfx}\',\'{u_sigla}\')" title="Baixar histórico completo de {u_sigla} em planilha Excel"><span class="btn-excel-ic">📥</span> Baixar Histórico em Excel</button></div>'
        f'<div class="et-meta">Posição {esc(posicao)}<br><span class="rh-delay">⏱ dados com ~24h de defasagem</span></div>'
        f'</div>'
    )

    u_tools_html = (
        f'<div class="tbl-tools">'
        f'<label class="visually-hidden" for="flt-uhist-busca-{sfx}">Buscar</label>'
        f'<input type="search" id="flt-uhist-busca-{sfx}" class="tbl-search" placeholder="Buscar por NC, Ação, ND, PI ou palavras na descrição completa…" oninput="bcmsFiltraUHist(\'{sfx}\')">'
        f'<button type="button" class="btn-excel" onclick="bcmsExportUHistExcel(\'{sfx}\',\'{u_sigla}\')" title="Exportar exatamente as linhas visíveis do histórico, conforme os filtros aplicados"><span class="btn-excel-ic">📊</span> Exportar Excel</button>'
        f'<span class="tbl-count" id="cnt-uhist-ncs-{sfx}" data-unit="NC(s) no histórico" aria-live="polite">{len(u_hist_items)} NC(s) no histórico</span>'
        f'</div>'
        f'<div class="tbl-filtros" id="flt-uhist-{sfx}" role="group" aria-label="Filtros do histórico de {u_sigla}">'
        f'<span class="flt-lbl">Filtrar:</span>'
        f'<select class="flt" id="flt-uhist-fonte-{sfx}" aria-label="Filtrar por fonte" onchange="bcmsFiltraUHist(\'{sfx}\')">'
        f'<option value="">Fonte: todas</option>'
        f'<option value="OGU">OGU (160 - Orçamento Geral da União)</option>'
        f'<option value="FEx">FEx (167 - Fundo do Exército)</option>'
        f'</select>'
        f'<select class="flt" id="flt-uhist-ptres-{sfx}" aria-label="Filtrar por ação de governo" onchange="bcmsFiltraUHist(\'{sfx}\')">{opt_u_ptres}</select>'
        f'<select class="flt" id="flt-uhist-periodo-{sfx}" aria-label="Filtrar por período" onchange="bcmsFiltraUHist(\'{sfx}\')">{opt_u_meses}</select>'
        f'<select class="flt" id="flt-uhist-faixa-{sfx}" aria-label="Filtrar por status do saldo" onchange="bcmsFiltraUHist(\'{sfx}\')">'
        f'<option value="">Status: todos</option>'
        f'<option value="saldo_pos">🟢 Com Saldo (&gt; R$ 0)</option>'
        f'<option value="parcial">🟡 Parcialmente Executadas</option>'
        f'<option value="zerada">⚪ Executadas / Zeradas</option>'
        f'<option value="canc">🔴 Anuladas / Canceladas</option>'
        f'</select>'
        f'<button type="button" class="flt-limpa" onclick="bcmsLimpaFiltrosUHist(\'{sfx}\')" title="Limpar todos os filtros">✕ Limpar</button>'
        f'<span class="flt-resumo" id="flt-uhist-res-{sfx}" aria-live="polite"></span>'
        f'</div>'
    )

    u_initial_rows = []
    for item in u_hist_items[:50]:
        status_cls = f"status-{item['status_slug']}"
        emit_nome_curto = (item["emit_nome"][:22] + "…") if len(item["emit_nome"]) > 22 else item["emit_nome"]
        desc_completa = item.get("obj", "")
        desc_resumo = desc_completa[:118] + ("…" if len(desc_completa) > 118 else "")
        nc_full = str(item["nc"] or "")
        m_nc = re.search(r"NC(\d+)$", nc_full)
        if m_nc:
            nc_lbl = f'<span class="nc-num">NC {esc(m_nc.group(1))}</span> <span class="nc-ug">· {esc(nc_full[:6])}</span>'
        else:
            nc_lbl = f'<span class="nc-num">{esc(nc_full)}</span>'
        acao_nd = f'{item["ptres"]} · {item["nd"]}' if item.get("ptres") and item.get("nd") else (item.get("ptres") or item.get("nd") or "—")

        u_initial_rows.append(
            f'<tr class="cel-row" data-hid="{item["hid"]}" tabindex="0" role="button" onclick="bcmsDetalheNC(\'{item["hid"]}\')" '
            f'title="Clique para abrir o detalhamento completo da NC {esc(nc_full)}" onkeydown="if(event.key===\'Enter\'||event.key===\' \'){{event.preventDefault();bcmsDetalheNC(\'{item["hid"]}\')}}">'
            f'<td><span class="pill-fonte">{esc(item["fonte"])}</span></td>'
            f'<td class="mono2" title="{esc(nc_full)}">{nc_lbl}</td>'
            f'<td class="mono2">{esc(acao_nd)}</td>'
            f'<td class="obj" title="{esc(desc_completa)}" data-full-desc="{esc(desc_completa)}">{esc(desc_resumo)}</td>'
            f'<td title="{esc(item["emit_nome"])}"><span class="ug-pill emit">{esc(item["emit_cod"])}</span> <small>{esc(emit_nome_curto)}</small></td>'
            f'<td class="mono2">{esc(item["dia"] or "—")}</td>'
            f'<td class="num" data-sort="{item["prov"]:.2f}">{esc(brl(item["prov"]))}</td>'
            f'<td class="num anchor" data-sort="{item["cred"]:.2f}">{esc(brl(item["cred"]))}</td>'
            f'<td class="num"><span class="pill-status {status_cls}">{esc(item["status"])}</span><i class="chev" aria-hidden="true">›</i></td>'
            f'</tr>'
        )

    u_pages = math.ceil(len(u_hist_items) / 50) if u_hist_items else 1
    u_table_html = (
        f'<div class="tbl-scroll" id="scroll-uhist-ncs-{sfx}">'
        f'<table class="det det-compact" id="tbl-uhist-ncs-{sfx}">'
        f'<thead>'
        f'<tr>'
        f'<th tabindex="0" role="button" aria-sort="none" onclick="bcmsSortUHist(\'fonte\', this, \'{sfx}\')" title="Ordenar por Fonte">Fonte <span class="sort"></span></th>'
        f'<th tabindex="0" role="button" aria-sort="none" onclick="bcmsSortUHist(\'nc\', this, \'{sfx}\')" title="Ordenar por Número da NC">NC <span class="sort"></span></th>'
        f'<th tabindex="0" role="button" aria-sort="none" onclick="bcmsSortUHist(\'ptres\', this, \'{sfx}\')" title="Ordenar por PTRES / Ação">Ação · ND <span class="sort"></span></th>'
        f'<th>Descrição do objeto da NC</th>'
        f'<th tabindex="0" role="button" aria-sort="none" onclick="bcmsSortUHist(\'emit\', this, \'{sfx}\')" title="Ordenar por UG Emitente">UG Emitente <span class="sort"></span></th>'
        f'<th tabindex="0" role="button" aria-sort="descending" onclick="bcmsSortUHist(\'dt\', this, \'{sfx}\')" title="Ordenar por Data">Recebido em <span class="sort">▼</span></th>'
        f'<th class="num" tabindex="0" role="button" aria-sort="none" onclick="bcmsSortUHist(\'prov\', this, \'{sfx}\')" title="Ordenar por Provisão Recebida">Provisão <span class="sort"></span></th>'
        f'<th class="num" tabindex="0" role="button" aria-sort="none" onclick="bcmsSortUHist(\'cred\', this, \'{sfx}\')" title="Ordenar por Saldo Disponível">Crédito Disp. <span class="sort"></span></th>'
        f'<th tabindex="0" role="button" aria-sort="none" onclick="bcmsSortUHist(\'status\', this, \'{sfx}\')" title="Ordenar por Status">Status <span class="sort"></span></th>'
        f'</tr>'
        f'</thead>'
        f'<tbody id="tbody-uhist-ncs-{sfx}">'
        f'{"".join(u_initial_rows)}'
        f'</tbody>'
        f'<tfoot>'
        f'<tr>'
        f'<td colspan="6" id="tf-uhist-label-{sfx}">TOTAL · {len(u_hist_items)} Nota(s) de Crédito no histórico</td>'
        f'<td class="num" id="tf-uhist-prov-{sfx}">{esc(brl(tot_u_prov))}</td>'
        f'<td class="num anchor" id="tf-uhist-cred-{sfx}">{esc(brl(tot_u_cred))}</td>'
        f'<td>—</td>'
        f'</tr>'
        f'</tfoot>'
        f'</table>'
        f'</div>'
        f'<div class="tbl-tools" style="margin-top:10px;justify-content:space-between;" id="paginacao-uhist-{sfx}">'
        f'<span class="pag-info" id="pag-info-uhist-{sfx}" style="font-size:0.8125rem;color:var(--ink-muted);font-weight:600;">'
        f'Página 1 de {u_pages} (Exibindo 1–{min(50, len(u_hist_items))} de {len(u_hist_items)} NCs)'
        f'</span>'
        f'<div style="display:flex;gap:8px;align-items:center;">'
        f'<button type="button" class="flt-limpa" id="btn-pag-uhist-ant-{sfx}" onclick="bcmsPaginaUHist(-1, \'{sfx}\')" disabled>‹ Anterior</button>'
        f'<button type="button" class="flt-limpa" id="btn-pag-uhist-prox-{sfx}" onclick="bcmsPaginaUHist(1, \'{sfx}\')"' + (' disabled' if u_pages <= 1 else '') + '>Próxima ›</button>'
        f'</div>'
        f'</div>'
    )

    historico_unidade_html = (
        f'<section class="sec">'
        f'<div class="eyebrow">Histórico Completo de Notas de Crédito — {u_sigla}</div>'
        f'{u_head_html}'
        f'<p class="sec-nota">Relação completa de todas as <b>Notas de Crédito (NC) recebidas</b> pela unidade <b>{u_nome} ({u_sigla})</b> no exercício corrente (UASGs {u_ogu} · OGU e {u_fex} · FEx). <b>Clique em uma linha</b> para abrir a ficha cadastral completa no modal de detalhamento.</p>'
        f'{u_tools_html}'
        f'{u_table_html}'
        f'</section>'
    )

    disp = "" if (u is UNIDADES[0]) else ' style="display:none"'
    frag = f"""<section class="unidade" data-key="{sfx}" data-sigla="{esc(u['sigla'])}"{disp}>
  <div class="toptabs" role="tablist" aria-label="Visões do painel">
    <button class="toptab on" role="tab" aria-selected="true" onclick="bcmsView(this,'resumo')">📋 Resumo Executivo & Créditos em Tela</button>
    <button class="toptab" role="tab" aria-selected="false" onclick="bcmsView(this,'completo')">📊 Detalhamento Completo & Gráficos</button>
    <button class="toptab" role="tab" aria-selected="false" onclick="bcmsView(this,'historico')">📜 Histórico Completo</button>
  </div>
  <div class="view-resumo">
  {resumo_html}
  </div>
  <div class="view-completo" style="display:none">
  <section class="hero">
    <div class="hero-l">
      <div class="eyebrow">Crédito Disponível · Consolidado {esc(u['sigla'])}</div>
      <div class="hero-num num">{esc(brl(tot["cred"]))}</div>
      <div class="hero-eq">{hero_eq}</div>
    </div>
    <div class="hero-r">
      {delta_html}
      {svg_util(tot["prov"], tot["emp"], tot["cred"])}
    </div>
  </section>

  <section class="sec">
    <div class="eyebrow">Composição Visual da Disponibilidade</div>
    <div class="card">{svg_waterfall(tot["prov"], tot["emp"], tot["cred"])}</div>
  </section>

  <section class="sec">
    <div class="eyebrow">Indicadores Globais de Execução</div>
    <div class="kpis">{kpis}</div>
  </section>

  <section class="sec">
    <div class="eyebrow">Desdobramento por Fonte de Recurso</div>
    <div class="grid2">{cards_uasg}</div>
  </section>

  <section class="sec">
    <div class="eyebrow">Distribuição do Crédito Disponível</div>
    <div class="grid2">{ch_acao}{ch_nd}</div>
  </section>

  <section class="sec">
    <div class="eyebrow">Estágios da Despesa por Fonte</div>
    <div class="grid2">{funis}</div>
  </section>

  <section class="sec">{trend}</section>

  <section class="sec">
    <div class="eyebrow">Crédito Disponível em tela — por célula orçamentária</div>
    <p class="sec-nota">Saldo <b>líquido</b> por célula (Ação · PI · ND): <b>Recebido (líq) − Empenhado = Crédito Disponível</b> em cada linha. "Recebido (líq)" já compensa alterações de ND, detalhamentos e anulações (a alteração <b>não é somada</b> com a NC original). Só aparecem células com saldo &gt; 0; a soma fecha com o total consolidado. <b>Clique em uma linha</b> para ver as notas de crédito da célula com a descrição completa.</p>
    <div class="tabs" role="tablist" aria-label="Crédito em tela por UASG">{abas}</div>
    {tabs}
  </section>
  </div>
  <div class="view-historico" style="display:none">
  {historico_unidade_html}
  </div>
</section>"""
    return frag, celdata, ncdata, daydata, teladata

# ---------------- módulo Ranking e Comparativo OMDS ----------------
def svg_comparativo_barras(u_stats, metric="cred", titulo="Crédito Disponível por Unidade (R$)"):
    itens = [(u["sigla"], u[metric], u["accent"]) for u in u_stats if round(u[metric], 2) != 0]
    itens.sort(key=lambda x: x[1], reverse=True)
    if not itens:
        return f'<div class="card chart"><div class="eyebrow">{esc(titulo)}</div><p class="vazio">Sem valores no período</p></div>'
    vmax = max(x[1] for x in itens) or 1
    labW, rh, pad = 110, 36, 12
    zx = labW + 10
    plotW = 440
    W = zx + plotW + 140
    H = pad * 2 + rh * len(itens)
    el = []
    for i, (sigla, val, accent) in enumerate(itens):
        y = pad + i * rh
        w = max(4, (val / vmax) * plotW)
        el.append(f'<text x="{labW-8}" y="{y+rh/2+4:.0f}" text-anchor="end" class="s-cat" style="font-weight:700">{esc(sigla)}</text>')
        el.append(f'<rect x="{zx}" y="{y+4}" width="{w:.1f}" height="{rh-8}" rx="4" style="fill:{accent}"><title>{esc(sigla)}: {esc(brl(val))}</title></rect>')
        el.append(f'<text x="{zx+w+8:.1f}" y="{y+rh/2+4:.0f}" class="s-num s-on2" style="font-weight:700">{esc(brl(val))}</text>')
    svg = f'<svg viewBox="0 0 {W} {H}" class="svg" role="img" aria-label="{esc(titulo)}">{"".join(el)}</svg>'
    return f'<div class="card chart"><div class="eyebrow">{esc(titulo)}</div>{svg}</div>'

def svg_comparativo_exec(u_stats, media_cmd):
    itens = [(u["sigla"], u["exec_pct"], u["accent"], u["prov"], u["emp"]) for u in u_stats]
    itens.sort(key=lambda x: x[1], reverse=True)
    labW, rh, pad = 110, 36, 12
    zx = labW + 10
    plotW = 440
    W = zx + plotW + 90
    H = pad * 2 + rh * len(itens) + 24
    el = []
    x_media = zx + (min(100.0, media_cmd) / 100.0) * plotW
    el.append(f'<line x1="{x_media:.1f}" y1="{pad-4}" x2="{x_media:.1f}" y2="{H-pad-16}" stroke="var(--gold)" stroke-width="2" stroke-dasharray="4 3"/>')
    el.append(f'<text x="{x_media:.1f}" y="{H-pad-2}" text-anchor="middle" font-size="11" font-weight="700" fill="var(--gold)">Média do Comando: {media_cmd:.1f}%</text>')
    for i, (sigla, pct_v, accent, prov, emp) in enumerate(itens):
        y = pad + i * rh
        w = max(4, (min(100.0, pct_v) / 100.0) * plotW)
        el.append(f'<text x="{labW-8}" y="{y+rh/2+4:.0f}" text-anchor="end" class="s-cat" style="font-weight:700">{esc(sigla)}</text>')
        el.append(f'<rect x="{zx}" y="{y+4}" width="{plotW}" height="{rh-8}" rx="4" fill="var(--track)"/>')
        el.append(f'<rect x="{zx}" y="{y+4}" width="{w:.1f}" height="{rh-8}" rx="4" style="fill:{accent}"><title>{esc(sigla)}: {pct_v:.1f}% empenhado ({esc(brl(emp))} de {esc(brl(prov))})</title></rect>')
        el.append(f'<text x="{zx+w+8:.1f}" y="{y+rh/2+4:.0f}" class="s-num" font-weight="700">{pct_v:.1f}%</text>')
    svg = f'<svg viewBox="0 0 {W} {H}" class="svg" role="img" aria-label="Taxa de Execução Orçamentária por OMDS">{"".join(el)}</svg>'
    return f'<div class="card chart"><div class="eyebrow">Taxa de Execução Orçamentária (% Empenhado / Recebido)</div>{svg}</div>'

def secao_comparativo_omds(res, hist, data_str, periodo):
    u_stats = []
    for u in UNIDADES:
        alvos_u = _par(u)
        tot_prov = sum(res[c]["prov"] for c, _ in alvos_u)
        tot_conc = sum(res[c]["conc"] for c, _ in alvos_u)
        tot_emp = sum(res[c]["emp"] for c, _ in alvos_u)
        tot_liq = sum(res[c]["liq"] for c, _ in alvos_u)
        tot_pag = sum(res[c]["pag"] for c, _ in alvos_u)
        tot_cred = sum(res[c]["cred"] for c, _ in alvos_u)
        n_cel = sum(len([c for c in res[cod]["celulas"].values() if c["cred"] > 0.005]) for cod, _ in alvos_u)
        exec_pct = pct(tot_emp, tot_prov)
        liq_pct = pct(tot_liq, tot_emp)
        pag_pct = pct(tot_pag, tot_liq)
        u_stats.append({
            "key": u["key"], "sigla": u["sigla"], "nome": u["nome"], "logo": u["logo"],
            "accent": u["accent"], "ogu": u["ogu"], "fex": u["fex"],
            "prov": tot_prov, "conc": tot_conc, "emp": tot_emp, "liq": tot_liq,
            "pag": tot_pag, "cred": tot_cred, "exec_pct": exec_pct,
            "liq_pct": liq_pct, "pag_pct": pag_pct, "n_cel": n_cel
        })
    
    cmd_prov = sum(x["prov"] for x in u_stats)
    cmd_emp = sum(x["emp"] for x in u_stats)
    cmd_liq = sum(x["liq"] for x in u_stats)
    cmd_pag = sum(x["pag"] for x in u_stats)
    cmd_cred = sum(x["cred"] for x in u_stats)
    cmd_n_cel = sum(x["n_cel"] for x in u_stats)
    cmd_exec_pct = pct(cmd_emp, cmd_prov)
    cmd_liq_pct = pct(cmd_liq, cmd_emp)
    cmd_pag_pct = pct(cmd_pag, cmd_liq)
    
    rank_exec = sorted(u_stats, key=lambda x: x["exec_pct"], reverse=True)
    
    podio_order = []
    if len(rank_exec) >= 2:
        podio_order.append((rank_exec[1], 2, "🥈 2º Lugar", "silver"))
    if len(rank_exec) >= 1:
        podio_order.append((rank_exec[0], 1, "🥇 1º Lugar", "gold"))
    if len(rank_exec) >= 3:
        podio_order.append((rank_exec[2], 3, "🥉 3º Lugar", "bronze"))
    
    podio_cards = []
    for u, pos, badge, cls in podio_order:
        podio_cards.append(
            f'<div class="podium-step podium-{cls}" onclick="trocaOMDSPorKey(\'{u["key"]}\')" title="Clique para abrir o painel detalhado de {esc(u["sigla"])}">'
            f'<div class="podium-badge">{badge}</div>'
            f'<div class="podium-avatar-wrap"><img src="assets/logos/{u["logo"]}" alt="{esc(u["sigla"])}" class="podium-logo" onerror="this.style.display=\'none\'"></div>'
            f'<div class="podium-sigla">{esc(u["sigla"])}</div>'
            f'<div class="podium-nome">{esc(u["nome"])}</div>'
            f'<div class="podium-stat-pill"><span class="stat-l">Execução</span><b class="stat-v num">{u["exec_pct"]:.1f}%</b></div>'
            f'<div class="podium-substat">Disponível: <span class="num">{esc(brl(u["cred"]))}</span></div>'
            f'<button type="button" class="podium-btn" onclick="event.stopPropagation();trocaOMDSPorKey(\'{u["key"]}\')">Acessar Unidade ›</button>'
            f'</div>'
        )
    
    kpis_cmd = (
        kpi_tile("Provisão Recebida (Comando)", brl(cmd_prov), "6 OMDS", "prov") +
        kpi_tile("Empenhado (Comando)", brl(cmd_emp), f"{cmd_exec_pct:.1f}% de execução", "emp") +
        kpi_tile("Liquidado (Comando)", brl(cmd_liq), f"{cmd_liq_pct:.1f}% do empenhado", "liq") +
        kpi_tile("Crédito Disponível", brl(cmd_cred), f"{cmd_n_cel} células ativas", "pag")
    )
    
    ch_cred = svg_comparativo_barras(u_stats, "cred", "Crédito Disponível por Unidade (R$)")
    ch_exec = svg_comparativo_exec(u_stats, cmd_exec_pct)
    
    def _th_r(h, numc):
        cls = ' class="num"' if numc else ''
        return (f'<th{cls} tabindex="0" role="button" aria-sort="none" onclick="bcmsSort(this)" '
                f'onkeydown="if(event.key===\'Enter\'||event.key===\' \'){{event.preventDefault();bcmsSort(this)}}">{esc(h)}<span class="sort"></span></th>')

    ths = (
        _th_r("Pos.", False) +
        _th_r("Organização Militar (OMDS)", False) +
        _th_r("UASGs", False) +
        _th_r("Provisão Recebida", True) +
        _th_r("Empenhado", True) +
        _th_r("% Execução", True) +
        _th_r("Crédito Disponível", True) +
        _th_r("Liquidado", True) +
        _th_r("% Liquidação", True) +
        _th_r("Pago", True) +
        _th_r("Células", True)
    )
    
    body_rows = []
    for pos, u in enumerate(rank_exec, 1):
        medalha = "🥇 1º" if pos == 1 else ("🥈 2º" if pos == 2 else ("🥉 3º" if pos == 3 else f"{pos}º"))
        bar_w = min(100.0, u["exec_pct"])
        body_rows.append(
            f'<tr class="cel-row" data-om="{esc(u["sigla"])}" tabindex="0" role="button" onclick="trocaOMDSPorKey(\'{u["key"]}\')" '
            f'title="Clique na linha para ir ao painel do {esc(u["sigla"])}" onkeydown="if(event.key===\'Enter\'||event.key===\' \'){{event.preventDefault();trocaOMDSPorKey(\'{u["key"]}\')}}">'
            f'<td class="mono2" style="font-weight:700">{medalha}</td>'
            f'<td><div class="tbl-om-cell"><img src="assets/logos/{u["logo"]}" alt="" class="tbl-om-logo" onerror="this.style.display=\'none\'"><b>{esc(u["sigla"])}</b> <span class="tbl-om-sub">{esc(u["nome"])}</span></div></td>'
            f'<td class="mono2">{esc(u["ogu"])} / {esc(u["fex"])}</td>'
            f'<td class="num" data-sort="{u["prov"]:.2f}">{esc(brl(u["prov"]))}</td>'
            f'<td class="num" data-sort="{u["emp"]:.2f}">{esc(brl(u["emp"]))}</td>'
            f'<td class="num" data-sort="{u["exec_pct"]:.2f}"><div class="tbl-pct-cell"><span style="font-weight:700">{u["exec_pct"]:.1f}%</span><div class="mini-track"><div class="mini-fill" style="width:{bar_w:.1f}%;background:{u["accent"]}"></div></div></div></td>'
            f'<td class="num anchor col-pos" data-sort="{u["cred"]:.2f}">{esc(brl(u["cred"]))}</td>'
            f'<td class="num" data-sort="{u["liq"]:.2f}">{esc(brl(u["liq"]))}</td>'
            f'<td class="num" data-sort="{u["liq_pct"]:.2f}">{u["liq_pct"]:.1f}%</td>'
            f'<td class="num" data-sort="{u["pag"]:.2f}">{esc(brl(u["pag"]))}</td>'
            f'<td class="num" data-sort="{u["n_cel"]}">{u["n_cel"]}<i class="chev" aria-hidden="true" style="margin-left:6px;">›</i></td>'
            f'</tr>'
        )
    
    tfoot_tbl = (
        f'<tfoot><tr>'
        f'<td colspan="3"><b>TOTAL CONSOLIDADO DO COMANDO (6 OMDS)</b></td>'
        f'<td class="num"><b>{esc(brl(cmd_prov))}</b></td>'
        f'<td class="num"><b>{esc(brl(cmd_emp))}</b></td>'
        f'<td class="num"><b>{cmd_exec_pct:.1f}%</b></td>'
        f'<td class="num anchor col-pos"><b>{esc(brl(cmd_cred))}</b></td>'
        f'<td class="num"><b>{esc(brl(cmd_liq))}</b></td>'
        f'<td class="num"><b>{cmd_liq_pct:.1f}%</b></td>'
        f'<td class="num"><b>{esc(brl(cmd_pag))}</b></td>'
        f'<td class="num"><b>{cmd_n_cel}</b></td>'
        f'</tr></tfoot>'
    )
    
    tabela_ranking_html = (
        f'<div class="tbl-tools">'
        f'<label class="visually-hidden" for="q-tab-ranking-det">Buscar</label>'
        f'<input type="search" id="q-tab-ranking-det" class="tbl-search" placeholder="Buscar no comparativo por OMDS, UASG..." oninput="bcmsSearch(this,\'tab-ranking-det\')">'
        f'<select class="flt" id="flt-rank-om" aria-label="Filtrar comparativo por Unidade" onchange="bcmsFiltraRankingOM(this)">'
        f'<option value="">Unidade: todas as OMDS</option>'
        f'<option value="BCMS">BCMS · Batalhão de Comando e Serviços</option>'
        f'<option value="Ba Ap Log">Ba Ap Log · Base de Apoio Logístico do Exército</option>'
        f'<option value="D C Mun">D C Mun · Depósito Central de Munição</option>'
        f'<option value="BMSA">BMSA · Batalhão de Manutenção e Suprimento de Aviação</option>'
        f'<option value="1º D Sup">1º D Sup · 1º Depósito de Suprimento</option>'
        f'<option value="ECT">ECT · Estabelecimento Central de Transportes</option>'
        f'</select>'
        f'<button type="button" class="btn-excel btn-excel-lg" onclick="bcmsExportTable(this,\'tab-ranking-det\',\'ranking_comparativo_omds\')" title="Baixar comparativo completo das OMDS em planilha formatada para Excel"><span class="btn-excel-ic">📊</span> Exportar Planilha Excel</button>'
        f'<span class="tbl-count" id="cnt-tab-ranking-det" data-unit="unidades" aria-live="polite">6 unidades</span>'
        f'</div>'
        f'<div class="tbl-scroll" id="tab-ranking-det"><table class="det"><thead><tr>{ths}</tr></thead><tbody>{"".join(body_rows)}</tbody>{tfoot_tbl}</table></div>'
    )
    
    cmd_conc = sum(x.get("conc", 0.0) for x in u_stats)
    conc_box_cmd = ""
    if cmd_conc > 0.005:
        conc_box_cmd = (
            f'<span class="hero-eq-sign">−</span>'
            f'<div class="hero-eq-box"><span class="eq-tag">CONCEDIDO TOTAL</span><span class="eq-val num">{esc(brl(cmd_conc))}</span></div>'
        )

    hero_eq_cmd = (
        f'<div class="hero-eq-box"><span class="eq-tag">PROVISÃO TOTAL</span><span class="eq-val num">{esc(brl(cmd_prov))}</span></div>'
        f'{conc_box_cmd}'
        f'<span class="hero-eq-sign">−</span>'
        f'<div class="hero-eq-box"><span class="eq-tag">EMPENHADO TOTAL</span><span class="eq-val num eq-emp">{esc(brl(cmd_emp))}</span></div>'
        f'<span class="hero-eq-sign">=</span>'
        f'<div class="hero-eq-box eq-highlight"><span class="eq-tag">DISPONÍVEL COMANDO</span><span class="eq-val num eq-disp">{esc(brl(cmd_cred))}</span></div>'
    )
    
    frag = f"""<section class="unidade unidade-ranking" data-key="RANKING" data-sigla="Comando" style="display:none">
  <div class="ranking-header-card">
    <div class="rh-tag">🏆 BENCHMARKING ORÇAMENTÁRIO & FINANCEIRO</div>
    <h2 class="rh-title">Ranking & Comparativo Consolidado das OMDS</h2>
    <p class="rh-desc">Visão executiva integrada das 6 Organizações Militares Diretamente Subordinadas da Base de Apoio Logístico do Exército. Acompanhe os indicadores de desempenho, taxa de execução orçamentária (% Empenhado) e créditos em tela.</p>
  </div>

  <section class="hero hero-cmd">
    <div class="hero-l">
      <div class="eyebrow">Crédito Disponível · Consolidado do Comando (6 OMDS)</div>
      <div class="hero-num num">{esc(brl(cmd_cred))}</div>
      <div class="hero-eq">{hero_eq_cmd}</div>
    </div>
    <div class="hero-r">
      <div class="delta flat">Consolidado das 12 UASGs (OGU + FEx)</div>
      {svg_util(cmd_prov, cmd_emp, cmd_cred)}
    </div>
  </section>

  <section class="sec">
    <div class="eyebrow">Indicadores Globais do Comando</div>
    <div class="kpis">{kpis_cmd}</div>
  </section>

  <section class="sec">
    <div class="eyebrow">🏆 Pódio de Eficiência Orçamentária (% Empenhado / Recebido)</div>
    <p class="sec-nota">Destaque para as organizações com maior percentual de execução das dotações orçamentárias recebidas no exercício. Clique em uma unidade para detalhar.</p>
    <div class="podium-wrap">{"".join(podio_cards)}</div>
  </section>

  <section class="sec">
    <div class="eyebrow">Comparativos Visuais entre as Unidades</div>
    <div class="grid2">{ch_exec}{ch_cred}</div>
  </section>

  <section class="sec">
    <div class="eyebrow">Tabela Comparativa e Benchmarking Completo</div>
    <p class="sec-nota">Relação completa de todas as OMDS com dados consolidados de OGU e FEx. Ordene por qualquer coluna ou clique no botão para exportar para Excel (.xlsx).</p>
    {tabela_ranking_html}
  </section>
</section>"""
    return frag

UG_NOMES_PADRAO = {
    "160238": "Base de Apoio Logístico do Exército",
    "167238": "Base de Apoio Logístico do Exército (FEx)",
    "160329": "Batalhão Central de Manutenção e Suprimento",
    "167329": "Batalhão Central de Manutenção e Suprimento (FEx)",
    "160246": "Depósito Central de Munição",
    "167246": "Depósito Central de Munição (FEx)",
    "160304": "BMSA",
    "167304": "BMSA (FEx)",
    "160307": "1º Depósito de Suprimento",
    "167307": "1º Depósito de Suprimento (FEx)",
    "160321": "ECT",
    "167321": "ECT (FEx)",
    "160070": "Comando Logístico (COLOG)",
    "160069": "D Abst - Diretoria de Abastecimento",
    "160068": "D Mat - Diretoria de Material",
    "160035": "Dep Prom / D Abst",
    "160525": "DCT - Depto de Ciência e Tecnologia",
    "160065": "EME - Estado-Maior do Exército",
}

# ---------------- nova aba: Histórico de Notas de Crédito ----------------
def secao_historico_ncs(res, hist, data_str, periodo):
    """Gera a aba consolidada 'Histórico de Notas de Crédito' do exercício corrente.
    
    Traz todas as NCs emitidas e recebidas pelas OMDS no ano com 4 KPIs analíticos no topo,
    segmentadores multicritério (Período, Fonte, PTRES, Faixa de Saldo, Busca) e grid interativo
    ordenável com detalhamento completo via modal flutuante.
    """
    posicao = periodo if periodo else (data_str[8:10] + "/" + data_str[5:7] + "/" + data_str[0:4])
    hoje = datetime.date.today()

    # 1. Agrupa recebimentos por célula orçamentária para atribuir saldo às NCs
    cel_recs = {}
    todas_ncs = {}

    for cod, d in res.items():
        om_sigla = d["nome"].split("·")[0].strip()
        fonte_tipo = "OGU" if cod.startswith("160") else "FEx"
        for L in d["linhas"]:
            nc = L.get("nc")
            if not nc or eh_nc_oculta(nc, cod):
                continue
            key = (nc, cod)
            if key not in todas_ncs:
                todas_ncs[key] = {
                    "nc": nc, "uasg": cod, "fav_nome": d["nome"], "om_sigla": om_sigla,
                    "fonte": fonte_tipo,
                    "emit": L.get("emit") or "",
                    "emit_nome": L.get("emit_nome") or "",
                    "dia": L.get("dia") or "",
                    "acao": L.get("acao") or "",
                    "pi": L.get("pi") or "",
                    "pi_nome": L.get("pi_nome") or "",
                    "nd": L.get("nd") or "",
                    "nd_desc": L.get("nd_desc") or "",
                    "op": L.get("op") or "",
                    "obj": L.get("obj") or "",
                    "objs": [],
                    "nds": [],
                    "pis": [],
                    "acoes": [],
                    "nc_origem": None,
                    "nd_de": "",
                    "prov": 0.0, "cred_calc": 0.0, "emp_calc": 0.0,
                    "liq": 0.0, "pag": 0.0, "conc": 0.0,
                    "linhas": []
                }
            it = todas_ncs[key]
            it["linhas"].append(L)
            # Provisão recebida descentralizada (não inflar com saldo de detalhamentos internos)
            val = L.get("prov", 0.0)
            it["prov"] += val
            it["liq"]  += L.get("liq", 0.0)
            it["pag"]  += L.get("pag", 0.0)
            it["conc"] += L.get("conc", 0.0)
            if not it["dia"] and L.get("dia"): it["dia"] = L["dia"]
            if L.get("obj") and L["obj"] not in it["objs"]:
                it["objs"].append(L["obj"])
            if not it["obj"] and L.get("obj"):
                it["obj"] = L["obj"]
            elif L.get("obj") and _eh_troca_nd(it["obj"]) and not _eh_troca_nd(L["obj"]):
                it["obj"] = L["obj"]
            if L.get("nd") and L["nd"] not in it["nds"]:
                it["nds"].append(L["nd"])
            if L.get("nd") and (not it["nd"] or (it["nd"].endswith("00") and not L["nd"].endswith("00")) or L.get("cred", 0.0) > 0):
                it["nd"] = L["nd"]
                if L.get("nd_desc"):
                    it["nd_desc"] = L["nd_desc"]
            if L.get("pi") and L["pi"] not in it["pis"]:
                it["pis"].append(L["pi"])
            if L.get("acao") and L["acao"] not in it["acoes"]:
                it["acoes"].append(L["acao"])
            if not it["emit"] and L.get("emit"): it["emit"] = L["emit"]
            if not it["emit_nome"] and L.get("emit_nome"): it["emit_nome"] = L["emit_nome"]
            if L.get("nc_origem") and not it["nc_origem"]:
                it["nc_origem"] = L["nc_origem"]
                it["nd_de"] = L.get("nd_de", "")

            cel_key = (cod, L.get("acao"), L.get("pi"), L.get("nd"))
            cel_recs.setdefault(cel_key, []).append((key, val, L.get("dia")))

    # 2. Atribui o saldo restante em tela das células para as NCs (ordem cronológica decrescente)
    for cod, d in res.items():
        for (acao, pi, nd), cel in d["celulas"].items():
            saldo_cel = cel["cred"]
            cel_key = (cod, acao, pi, nd)
            recs = cel_recs.get(cel_key, [])
            recs_sorted = sorted(recs, key=lambda x: _dt_br(x[2]) or datetime.date.min, reverse=True)
            restante = saldo_cel
            for idx_r, (nc_key, val_rec, _) in enumerate(recs_sorted):
                if restante <= 0.005:
                    break
                if idx_r == len(recs_sorted) - 1:
                    atribuido = restante
                else:
                    atribuido = min(val_rec, restante)
                todas_ncs[nc_key]["cred_calc"] += atribuido
                restante -= atribuido

    # 3. Formata itens e constrói dicionário HISTDATA
    hist_list = []
    histdata = {}
    ptres_set = set()
    meses_set = set()

    for idx, ((nc, cod), it) in enumerate(todas_ncs.items(), 1):
        hid = f"h_{idx}"
        dt = _dt_br(it["dia"])
        dt_iso = dt.isoformat() if dt else ""
        mes = f"{dt.month:02d}/{dt.year}" if dt else ""
        tri = f"T{(dt.month-1)//3 + 1}" if dt else ""
        if mes: meses_set.add(mes)
        if it["acao"]: ptres_set.add(it["acao"])

        dias = (hoje - dt).days if dt else None
        prov = it["prov"]
        cred = it["cred_calc"]
        emp = max(0.0, prov - cred)

        op_up = (it["op"] or "").upper()
        if "ANULA" in op_up or "CANCEL" in op_up or prov < -0.01:
            status = "Cancelada / Anulada"
            status_slug = "canc"
            faixa_saldo = "canc"
        elif cred <= 0.01 and emp > 0:
            status = "Totalmente Executada"
            status_slug = "exec"
            faixa_saldo = "zerada"
        elif emp > 0 and cred > 0.01:
            status = "Parcialmente Executada"
            status_slug = "parcial"
            faixa_saldo = "saldo_pos"
        elif emp == 0 and cred > 0.01:
            status = "Disponível"
            status_slug = "disp"
            faixa_saldo = "saldo_pos"
        else:
            status = "Sem Saldo / Zerada"
            status_slug = "zerada"
            faixa_saldo = "zerada"

        emit_cod = it["emit"]
        emit_nome = it["emit_nome"]
        if not emit_nome or emit_nome in ("-9", "NAO SE APLICA"):
            emit_nome = UG_NOMES_PADRAO.get(emit_cod, f"UG {emit_cod}" if emit_cod else "Não informado")

        org = it.get("nc_origem") or {}
        own_obj = it["obj"] or ""
        extra_txt = obter_extra_nc(nc, emit_cod)
        if org and org.get("obj"):
            org_obj = org["obj"]
            org_nc_short = org.get("nc", "")[-12:]
            if not own_obj or _eh_troca_nd(own_obj):
                display_obj = f"{org_obj} (↪ Ref. {org_nc_short}: {own_obj})" if own_obj else org_obj
            elif org_obj not in own_obj:
                display_obj = f"{own_obj} — Origem {org_nc_short}: {org_obj}"
            else:
                display_obj = own_obj
        else:
            display_obj = own_obj

        if (not display_obj or _eh_troca_nd(display_obj)) and extra_txt:
            display_obj = f"{display_obj} — {extra_txt}" if display_obj else extra_txt

        all_objs_str = " ".join(it.get("objs", []))
        all_nds_str = " ".join(it.get("nds", []))
        all_pis_str = " ".join(it.get("pis", []))
        all_acoes_str = " ".join(it.get("acoes", []))
        search_blob = (
            f"{nc} {it['dia']} {emit_cod} {emit_nome} {cod} {it['fav_nome']} {it['om_sigla']} "
            f"{it['fonte']} {it['acao']} {all_acoes_str} {it['pi']} {all_pis_str} {it['pi_nome']} "
            f"{it['nd']} {all_nds_str} {it['nd_desc']} {it['op']} {display_obj} {all_objs_str} "
            f"{org.get('nc','')} {org.get('obj','')} {it.get('nd_de','')} {extra_txt} {status}"
        )

        item_dict = {
            "hid": hid,
            "nc": nc,
            "dia": it["dia"],
            "dt": dt_iso,
            "mes": mes,
            "tri": tri,
            "dias": dias,
            "emit_cod": emit_cod,
            "emit_nome": emit_nome,
            "fav_cod": cod,
            "fav_nome": it["fav_nome"],
            "om_sigla": it["om_sigla"],
            "ptres": it["acao"],
            "acao": it["acao"],
            "acao_desc": f"Ação Governamental {it['acao']}" if it["acao"] else "",
            "fonte": it["fonte"],
            "nd": it["nd"],
            "nd_desc": it["nd_desc"],
            "pi": it["pi"],
            "pi_desc": it["pi_nome"],
            "op": it["op"] or "Descentralização de Crédito",
            "obj": display_obj or "(Sem descrição detalhada)",
            "nc_origem": ({"nc": org.get("nc", ""), "obj": org.get("obj", ""), "dia": org.get("dia", ""), "emit": org.get("emit", "")} if org else None),
            "nd_de": it.get("nd_de", ""),
            "search_blob": search_blob,
            "prov": round(prov, 2),
            "bloq": 0.0,
            "emp": round(emp, 2),
            "liq": round(it["liq"], 2),
            "pag": round(it["pag"], 2),
            "cred": round(cred, 2),
            "status": status,
            "status_slug": status_slug,
            "faixa_saldo": faixa_saldo,
            "ano": str(dt.year) if dt else "2026",
            "itens": [{
                "acao": L.get("acao", ""),
                "pi": L.get("pi", ""),
                "nd": L.get("nd", ""),
                "op": L.get("op", ""),
                "prov": round(L.get("prov", 0.0), 2),
                "emp": round(L.get("emp", 0.0), 2),
                "cred": round(L.get("cred", 0.0), 2),
                "val": round(L.get("prov") or L.get("cred", 0.0), 2),
            } for L in it["linhas"]] if len(it["linhas"]) > 1 else []
        }
        histdata[hid] = item_dict
        hist_list.append(item_dict)

    # Ordenação padrão: mais recentes primeiro (Data Decrescente)
    hist_list.sort(key=lambda x: (x["dt"] or "", x["cred"]), reverse=True)

    # Totais dos KPIs
    tot_distintas = len(set(x["nc"] for x in hist_list))
    tot_prov = sum(x["prov"] for x in hist_list)
    tot_emp  = sum(x["emp"]  for x in hist_list)
    tot_cred = sum(x["cred"] for x in hist_list)
    p_emp = (tot_emp / tot_prov * 100) if tot_prov else 0.0
    p_cred = (tot_cred / tot_prov * 100) if tot_prov else 0.0

    # Opções para os filtros
    opt_ptres = "".join(f'<option value="{esc(p)}">{esc(p)}</option>' for p in sorted(ptres_set))
    opt_meses = "".join(f'<option value="{esc(m)}">{esc(m)}</option>' for m in sorted(meses_set, reverse=True))

    kpis_html = (
        kpi_tile("Total de NCs Distintas", str(tot_distintas), f"{len(hist_list)} lançamentos no ano", "total", id_v="kpi-hist-total") +
        kpi_tile("Total Descentralizado", brl(tot_prov), "100% da provisão recebida", "prov", id_v="kpi-hist-prov") +
        kpi_tile("Total Empenhado", brl(tot_emp), f"{p_emp:.1f}% executado", "emp", id_v="kpi-hist-emp") +
        kpi_tile("Saldo Disponível", brl(tot_cred), f"{p_cred:.1f}% remanescente", "pag", id_v="kpi-hist-cred")
    )

    opt_ptres = '<option value="">Ação: todas</option>' + "".join(f'<option value="{esc(p)}">{esc(p)}</option>' for p in sorted(ptres_set))
    opt_meses = (
        '<option value="">Período: todos</option>'
        '<optgroup label="Trimestres">'
        '<option value="T1">1º Trimestre (Jan–Mar)</option>'
        '<option value="T2">2º Trimestre (Abr–Jun)</option>'
        '<option value="T3">3º Trimestre (Jul–Set)</option>'
        '<option value="T4">4º Trimestre (Out–Dez)</option>'
        '</optgroup>'
        '<optgroup label="Meses">'
        + "".join(f'<option value="{esc(m)}">{esc(m)}</option>' for m in sorted(meses_set, reverse=True))
        + '</optgroup>'
    )

    tools_hist_html = (
        f'<div class="tbl-tools">'
        f'<label class="visually-hidden" for="flt-hist-busca">Buscar</label>'
        f'<input type="search" id="flt-hist-busca" class="tbl-search" placeholder="Buscar por NC, Justificativa, UG, PTRES, ND ou PI…" oninput="bcmsFiltraHistorico()">'
        f'<button type="button" class="btn-excel btn-excel-lg" onclick="bcmsExportHistoricoExcel()" title="Baixar histórico consolidado das OMDS em planilha formatada para Excel"><span class="btn-excel-ic">📊</span> Exportar Histórico Completo (Excel)</button>'
        f'<span class="tbl-count" id="cnt-hist-ncs" data-unit="Notas de Crédito" aria-live="polite">Exibindo {len(hist_list)} de {len(hist_list)} Notas de Crédito ({tot_distintas} distintas)</span>'
        f'</div>'
        f'<div class="tbl-filtros" id="flt-hist" role="group" aria-label="Filtros do histórico consolidado">'
        f'<span class="flt-lbl">Filtrar:</span>'
        f'<select class="flt" id="flt-hist-om" aria-label="Filtrar por organização militar" onchange="bcmsFiltraHistorico()">'
        f'<option value="">Unidade: todas</option>'
        f'<optgroup label="Por Organização Militar (Consolidado)">'
        f'<option value="BCMS">BCMS · Batalhão de Comando e Serviços</option>'
        f'<option value="Ba Ap Log">Ba Ap Log · Base de Apoio Logístico do Exército</option>'
        f'<option value="D C Mun">D C Mun · Depósito Central de Munição</option>'
        f'<option value="BMSA">BMSA · Batalhão de Manutenção e Suprimento de Aviação</option>'
        f'<option value="1º D Sup">1º D Sup · 1º Depósito de Suprimento</option>'
        f'<option value="ECT">ECT · Estabelecimento Central de Transportes</option>'
        f'</optgroup>'
        f'<optgroup label="Por Unidade Gestora / Fonte">'
        f'<option value="160329">160329 · BCMS (OGU)</option>'
        f'<option value="167329">167329 · BCMS (FEx)</option>'
        f'<option value="160238">160238 · Ba Ap Log (OGU)</option>'
        f'<option value="167238">167238 · Ba Ap Log (FEx)</option>'
        f'<option value="160246">160246 · D C Mun (OGU)</option>'
        f'<option value="167246">167246 · D C Mun (FEx)</option>'
        f'<option value="160304">160304 · BMSA (OGU)</option>'
        f'<option value="167304">167304 · BMSA (FEx)</option>'
        f'<option value="160307">160307 · 1º D Sup (OGU)</option>'
        f'<option value="167307">167307 · 1º D Sup (FEx)</option>'
        f'<option value="160321">160321 · ECT (OGU)</option>'
        f'<option value="167321">167321 · ECT (FEx)</option>'
        f'</optgroup>'
        f'</select>'
        f'<select class="flt" id="flt-hist-fonte" aria-label="Filtrar por fonte" onchange="bcmsFiltraHistorico()">'
        f'<option value="">Fonte: todas</option>'
        f'<option value="OGU">OGU (160)</option>'
        f'<option value="FEx">FEx (167)</option>'
        f'</select>'
        f'<select class="flt" id="flt-hist-ptres" aria-label="Filtrar por ação de governo" onchange="bcmsFiltraHistorico()">{opt_ptres}</select>'
        f'<select class="flt" id="flt-hist-periodo" aria-label="Filtrar por período" onchange="bcmsFiltraHistorico()">{opt_meses}</select>'
        f'<select class="flt" id="flt-hist-faixa" aria-label="Filtrar por status do saldo" onchange="bcmsFiltraHistorico()">'
        f'<option value="">Status: todos</option>'
        f'<option value="saldo_pos">🟢 Com Saldo (&gt; R$ 0)</option>'
        f'<option value="parcial">🟡 Parcialmente Executadas</option>'
        f'<option value="zerada">⚪ Executadas / Zeradas</option>'
        f'<option value="canc">🔴 Anuladas / Canceladas</option>'
        f'</select>'
        f'<button type="button" class="flt-limpa" onclick="bcmsLimpaFiltrosHistorico()" title="Limpar todos os filtros">✕ Limpar</button>'
        f'<span class="flt-resumo" id="flt-hist-res" aria-live="polite"></span>'
        f'</div>'
    )

    initial_rows = []
    for item in hist_list[:50]:
        status_cls = f"status-{item['status_slug']}"
        emit_nome_curto = (item["emit_nome"][:22] + "…") if len(item["emit_nome"]) > 22 else item["emit_nome"]
        desc_completa = item.get("obj", "")
        desc_resumo = desc_completa[:118] + ("…" if len(desc_completa) > 118 else "")
        nc_full = str(item["nc"] or "")
        m_nc = re.search(r"NC(\d+)$", nc_full)
        if m_nc:
            nc_lbl = f'<span class="nc-num">NC {esc(m_nc.group(1))}</span> <span class="nc-ug">· {esc(nc_full[:6])}</span>'
        else:
            nc_lbl = f'<span class="nc-num">{esc(nc_full)}</span>'
        acao_nd = f'{item["ptres"]} · {item["nd"]}' if item.get("ptres") and item.get("nd") else (item.get("ptres") or item.get("nd") or "—")

        initial_rows.append(
            f'<tr class="cel-row" data-hid="{item["hid"]}" tabindex="0" role="button" onclick="bcmsDetalheNC(\'{item["hid"]}\')" '
            f'title="Clique para abrir o detalhamento completo da NC {esc(nc_full)}" onkeydown="if(event.key===\'Enter\'||event.key===\' \'){{event.preventDefault();bcmsDetalheNC(\'{item["hid"]}\')}}">'
            f'<td><span class="pill-fonte">{esc(item["fonte"])}</span></td>'
            f'<td class="mono2" title="{esc(nc_full)}">{nc_lbl}</td>'
            f'<td title="{esc(item["fav_nome"])}"><span class="ug-pill fav">{esc(item["fav_cod"])}</span> <b>{esc(item["om_sigla"])}</b></td>'
            f'<td class="mono2">{esc(acao_nd)}</td>'
            f'<td class="obj" title="{esc(desc_completa)}" data-full-desc="{esc(desc_completa)}">{esc(desc_resumo)}</td>'
            f'<td title="{esc(item["emit_nome"])}"><span class="ug-pill emit">{esc(item["emit_cod"])}</span> <small>{esc(emit_nome_curto)}</small></td>'
            f'<td class="mono2">{esc(item["dia"] or "—")}</td>'
            f'<td class="num" data-sort="{item["prov"]:.2f}">{esc(brl(item["prov"]))}</td>'
            f'<td class="num anchor" data-sort="{item["cred"]:.2f}">{esc(brl(item["cred"]))}</td>'
            f'<td class="num"><span class="pill-status {status_cls}">{esc(item["status"])}</span><i class="chev" aria-hidden="true">›</i></td>'
            f'</tr>'
        )

    tot_pages = math.ceil(len(hist_list)/50) if hist_list else 1
    table_hist_html = (
        f'<div class="tbl-scroll" id="scroll-hist-ncs">'
        f'<table class="det det-compact" id="tbl-historico-ncs">'
        f'<thead>'
        f'<tr>'
        f'<th tabindex="0" role="button" aria-sort="none" onclick="bcmsSortHistorico(\'fonte\', this)" title="Ordenar por Fonte">Fonte <span class="sort"></span></th>'
        f'<th tabindex="0" role="button" aria-sort="none" onclick="bcmsSortHistorico(\'nc\', this)" title="Ordenar por Número da NC">NC <span class="sort"></span></th>'
        f'<th tabindex="0" role="button" aria-sort="none" onclick="bcmsSortHistorico(\'fav\', this)" title="Ordenar por Unidade">Unidade (OMDS) <span class="sort"></span></th>'
        f'<th tabindex="0" role="button" aria-sort="none" onclick="bcmsSortHistorico(\'ptres\', this)" title="Ordenar por PTRES / Ação">Ação · ND <span class="sort"></span></th>'
        f'<th>Descrição do objeto da NC</th>'
        f'<th tabindex="0" role="button" aria-sort="none" onclick="bcmsSortHistorico(\'emit\', this)" title="Ordenar por UG Emitente">UG Emitente <span class="sort"></span></th>'
        f'<th tabindex="0" role="button" aria-sort="descending" onclick="bcmsSortHistorico(\'dt\', this)" title="Ordenar por Data">Recebido em <span class="sort">▼</span></th>'
        f'<th class="num" tabindex="0" role="button" aria-sort="none" onclick="bcmsSortHistorico(\'prov\', this)" title="Ordenar por Valor Original">Provisão <span class="sort"></span></th>'
        f'<th class="num" tabindex="0" role="button" aria-sort="none" onclick="bcmsSortHistorico(\'cred\', this)" title="Ordenar por Saldo Disponível">Crédito Disp. <span class="sort"></span></th>'
        f'<th tabindex="0" role="button" aria-sort="none" onclick="bcmsSortHistorico(\'status\', this)" title="Ordenar por Status">Status <span class="sort"></span></th>'
        f'</tr>'
        f'</thead>'
        f'<tbody id="tbody-hist-ncs">'
        f'{"".join(initial_rows)}'
        f'</tbody>'
        f'<tfoot>'
        f'<tr>'
        f'<td colspan="7" id="tf-hist-label">TOTAL · {len(hist_list)} Nota(s) de Crédito no histórico</td>'
        f'<td class="num" id="tf-hist-prov">{esc(brl(tot_prov))}</td>'
        f'<td class="num anchor" id="tf-hist-cred">{esc(brl(tot_cred))}</td>'
        f'<td>—</td>'
        f'</tr>'
        f'</tfoot>'
        f'</table>'
        f'</div>'
        f'<div class="tbl-tools" style="margin-top:10px;justify-content:space-between;" id="paginacao-hist">'
        f'<span class="pag-info" id="pag-info-txt" style="font-size:0.8125rem;color:var(--ink-muted);font-weight:600;">Página 1 de {tot_pages} (Exibindo 1–{min(50, len(hist_list))} de {len(hist_list)})</span>'
        f'<div style="display:flex;gap:8px;align-items:center;">'
        f'<button type="button" class="flt-limpa" id="btn-pag-ant" onclick="bcmsPaginaHistorico(-1)" disabled>‹ Anterior</button>'
        f'<button type="button" class="flt-limpa" id="btn-pag-prox" onclick="bcmsPaginaHistorico(1)"' + (' disabled' if tot_pages <= 1 else '') + '>Próxima ›</button>'
        f'</div>'
        f'</div>'
    )

    frag = f"""<section class="unidade unidade-hist" id="secao-HISTORICO" data-key="HISTORICO" style="display:none">
  <div class="ranking-header-card" style="border-top-color:var(--primary-600);">
    <div class="rh-tag" style="color:var(--primary);">EXERCÍCIO FINANCEIRO CORRENTE · PAINEL ANALÍTICO CONSOLIDADO</div>
    <h2 class="rh-title">📜 Histórico Consolidado de Notas de Crédito (NC)</h2>
    <p class="rh-desc">Repositório completo e rastreável de todas as Notas de Crédito recebidas no exercício pelas 6 OMDS da Base de Apoio Logístico do Exército. Pesquise por termos da justificativa, combine filtros por unidade, fonte e período, ou clique em qualquer linha para inspecionar o detalhamento cadastral e financeiro completo no modal.</p>
  </div>

  <section class="sec">
    <div class="eyebrow">Indicadores Globais de Notas de Crédito no Exercício</div>
    <div class="kpis">{kpis_html}</div>
  </section>

  <section class="sec">
    <div class="eyebrow">Base Completa de Notas de Crédito do Comando</div>
    <p class="sec-nota">Relação consolidada de <b>todas as Notas de Crédito</b> das 6 OMDS (12 UASGs de OGU e FEx). Utilize a busca rápida e os filtros seletivos para auditar lançamentos. <b>Clique em uma linha</b> para abrir a ficha completa.</p>
    {tools_hist_html}
    {table_hist_html}
  </section>
</section>"""

    histdata_payload = {
        "summary": {
            "total_distintas": tot_distintas,
            "tot_prov": round(tot_prov, 2),
            "tot_emp": round(tot_emp, 2),
            "tot_cred": round(tot_cred, 2),
            "p_emp": round(p_emp, 1),
            "p_cred": round(p_cred, 1),
        },
        "items": hist_list,
        "by_id": histdata,
    }
    return frag, histdata_payload

# ---------------- shell da página (multi-OMDS) ----------------
def montar_pagina(res, hist, data_str, periodo=None, alertas=None, empenhos_data=None, usando_cache=False, coleta=None):
    hist_frag, histdata = secao_historico_ncs(res, hist, data_str, periodo)

    frags, CEL, NCD, DAY, TELA = [], {}, {}, {}, {}
    for u in UNIDADES:
        hist_u = [{"data": h.get("data"),
                   "total": {"cred": round(h.get(u["ogu"], {}).get("cred", 0.0)
                                           + h.get(u["fex"], {}).get("cred", 0.0), 2)}}
                  for h in hist]
        u_hist_items = [it for it in histdata["items"] if it["fav_cod"] in (u["ogu"], u["fex"])]
        frag, cel, ncd, day, tela = conteudo_unidade(res, hist_u, data_str, periodo, u, u_hist_items)
        frags.append(frag); CEL.update(cel); NCD.update(ncd); DAY.update(day); TELA.update(tela)
    
    ranking_frag = secao_comparativo_omds(res, hist, data_str, periodo)
    frags.append(ranking_frag)
    frags.append(hist_frag)

    if empenhos_data:
        rastreio_frag = secao_rastreabilidade_empenhos(res, empenhos_data, histdata, data_str, periodo)
        frags.append(rastreio_frag)

    banner = ""
    if alertas:
        itens = "".join(f"<li>{esc(a)}</li>" for a in alertas)
        banner = f'<div class="banner" role="alert"><b>⚠ Verificação de Consistência:</b><ul>{itens}</ul></div>'
    omds = "".join(
        f'<button class="omds{" on" if i == 0 else ""}" data-key="{u["key"]}" aria-current="{"true" if i == 0 else "false"}" '
        f'title="{esc(u["nome"])}" onclick="trocaOMDS(this)">'
        f'<img src="assets/logos/{u["logo"]}" alt="" loading="lazy" onerror="this.style.display=\'none\'">'
        f'<span>{esc(u["sigla"])}</span></button>'
        for i, u in enumerate(UNIDADES))
    omds += (
        '<button class="omds omds-rank" data-key="RANKING" aria-current="false" '
        'title="Ranking e Comparativo entre todas as Unidades da Base de Apoio Logístico" onclick="trocaOMDS(this)">'
        '<span class="rank-icon" aria-hidden="true">🏆</span>'
        '<span>Ranking & Comparativo</span></button>'
    )
    omds += (
        '<button class="omds omds-hist" data-key="HISTORICO" aria-current="false" '
        'title="Histórico de Notas de Crédito emitidas e recebidas no Exercício" onclick="trocaOMDS(this)">'
        '<span class="hist-icon" aria-hidden="true">📜</span>'
        '<span>Histórico de NCs</span></button>'
    )
    omds += (
        '<button class="omds omds-rastreio" data-key="RASTREIO" aria-current="false" '
        'title="Rastreabilidade Completa: Crédito ➔ Empenho Emitido, Fornecedores e Contratações" onclick="trocaOMDS(this)">'
        '<span class="rastreio-icon" aria-hidden="true">🔗</span>'
        '<span>Crédito ➔ Empenho</span></button>'
    )
    ujs = json.dumps({u["key"]: {"sigla": u["sigla"], "nome": u["nome"], "ogu": u["ogu"], "fex": u["fex"],
                                 "logo": u["logo"], "accent": u["accent"]} for u in UNIDADES}, ensure_ascii=False)
    u0 = UNIDADES[0]
    posicao = periodo if periodo else (data_str[8:10] + "/" + data_str[5:7] + "/" + data_str[0:4])
    ger = obter_horario_brasilia().strftime("%d/%m/%Y às %H:%M")
    celdata_json = json.dumps(CEL, ensure_ascii=False).replace("</", "<\\/")
    ncdata_json = json.dumps(NCD, ensure_ascii=False).replace("</", "<\\/")
    daydata_json = json.dumps(DAY, ensure_ascii=False).replace("</", "<\\/")
    teladata_json = json.dumps(TELA, ensure_ascii=False).replace("</", "<\\/")
    histdata_json = json.dumps(histdata, ensure_ascii=False).replace("</", "<\\/")
    empenhosdata_json = json.dumps(empenhos_data, ensure_ascii=False).replace("</", "<\\/") if empenhos_data else "{}"
    
    # Salva dados atualizados em data/data.json e site/data/data.json
    res_totais = {
        cod: {
            "prov": round(d.get("prov", 0.0), 2),
            "conc": round(d.get("conc", 0.0), 2),
            "cred": round(d.get("cred", 0.0), 2),
            "emp": round(d.get("emp", 0.0), 2),
            "liq": round(d.get("liq", 0.0), 2),
            "pag": round(d.get("pag", 0.0), 2),
        }
        for cod, d in res.items()
    }
    full_data_payload = {
        "metadata": {
            "gerado_em": ger,
            "gerado_em_iso": datetime.datetime.now(datetime.timezone.utc).isoformat(),
            "periodo": posicao,
            "usando_cache": usando_cache,
            "data_coleta": (coleta or {}).get("data", ""),
            "data_coleta_hora": (coleta or {}).get("hora", ""),
            "data_coleta_fonte": (coleta or {}).get("fonte", ""),
        },
        "unidades": UNIDADES,
        "res_totais": res_totais,
        "celulas": CEL,
        "ncdata": NCD,
        "daydata": DAY,
        "teladata": TELA,
        "histdata": histdata,
        "empenhodata": empenhos_data or {}
    }
    for d_target in [os.path.join(DATA, "data.json"), os.path.join(SITE, "data", "data.json")]:
        try:
            os.makedirs(os.path.dirname(d_target), exist_ok=True)
            with open(d_target, "w", encoding="utf-8") as f_dtarget:
                json.dump(full_data_payload, f_dtarget, ensure_ascii=False)
        except Exception as _e_save:
            print("[AVISO] Falha ao gravar data.json:", _e_save)
    meta_json = json.dumps(full_data_payload["metadata"], ensure_ascii=False).replace("</", "<\\/")

    return f"""<!doctype html><html lang="pt-BR" style="--accent:{u0['accent']}"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0, viewport-fit=cover">
<meta name="color-scheme" content="light dark">
<meta name="description" content="Painel de Crédito Disponível das OMDS da Base de Apoio Logístico do Exército — SIAFI / Tesouro Gerencial">
<title>Crédito Disponível — OMDS Ba Ap Log Ex</title>
<link rel="preconnect" href="https://fonts.googleapis.com">
<link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
<link href="https://fonts.googleapis.com/css2?family=Inter:wght@300;400;500;600;700;800&family=JetBrains+Mono:wght@400;500;600;700&family=Newsreader:ital,opsz,wght@0,6..72,500;0,6..72,600;0,6..72,700;1,6..72,400&display=swap" rel="stylesheet">
<style>{CSS}
{CSS_RASTREIO}</style></head>
<body>
<div class="bcms-bar" aria-hidden="true"></div>
<header class="topbar">
  <div class="brand">
    <img class="brasao" id="emblema" src="assets/logos/{u0['logo']}" alt="Brasão {esc(u0['sigla'])}" loading="eager">
    <div><h1 id="uTitulo">Crédito Disponível — {esc(u0['sigla'])}</h1>
    <p class="subtitle"><span id="uNome">{esc(u0['nome'])}</span> · Tesouro Gerencial / SIAFI · <span id="uUasg">UASGs {u0['ogu']} (OGU) e {u0['fex']} (FEx)</span></p></div>
  </div>
  <div class="topbar-r">
    <div class="selo-wrap"><span class="selo"><span class="live-dot" aria-hidden="true"></span> Posição {esc(posicao)}</span><span class="selo-delay">⏱ dados com ~24h de defasagem</span></div>
    <button class="theme" id="themeBtn" aria-pressed="false" aria-label="Alternar tema claro/escuro" onclick="bcmsTheme()" title="Alternar tema">
      <svg viewBox="0 0 24 24" class="ic-sun" aria-hidden="true"><circle cx="12" cy="12" r="4.5" style="fill:currentColor"/><g style="stroke:currentColor;stroke-width:1.8;stroke-linecap:round"><path d="M12 2v2.5M12 19.5v2.5M2 12h2.5M19.5 12h2.5M4.93 4.93l1.77 1.77M17.3 17.3l1.77 1.77M19.07 4.93l-1.77 1.77M6.7 17.3l-1.77 1.77"/></g></svg>
      <svg viewBox="0 0 24 24" class="ic-moon" aria-hidden="true"><path d="M20 14.5A8 8 0 019.5 4 8 8 0 1020 14.5z" style="fill:currentColor"/></svg>
    </button>
  </div>
</header>
<nav class="omds-nav" aria-label="Trocar de organização militar">
  <div class="omds-nav-wrap">
    <button type="button" class="omds-scroll-btn omds-scroll-prev hidden" id="omdsScrollPrev" aria-label="Rolar para esquerda" onclick="bcmsScrollOMDS(-1)" title="Rolar para esquerda">
      <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.5" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><polyline points="15 18 9 12 15 6"/></svg>
    </button>
    <div class="omds-nav-in" id="omdsNavIn" onscroll="bcmsUpdateOMDSScrollButtons()">{omds}</div>
    <button type="button" class="omds-scroll-btn omds-scroll-next" id="omdsScrollNext" aria-label="Rolar para direita" onclick="bcmsScrollOMDS(1)" title="Rolar para direita">
      <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.5" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><polyline points="9 18 15 12 9 6"/></svg>
    </button>
  </div>
</nav>
<main class="wrap">
  {banner}
  {"".join(frags)}
</main>
<div class="modal" id="modal" role="dialog" aria-modal="true" aria-labelledby="modal-title" aria-hidden="true" onclick="if(event.target===this)bcmsCelClose()">
  <div class="modal-panel">
    <button class="modal-x" aria-label="Fechar" onclick="bcmsCelClose()">✕</button>
    <div id="modal-body"></div>
  </div>
</div>
<footer class="rodape">
  <p class="rodape-brand">⚙ Comando da Base de Apoio Logístico do Exército · OMDS Subordinadas</p>
  <p><b>Metodologia:</b> Crédito Disponível = Provisão Recebida − Provisão Concedida − Despesas Empenhadas (saldo líquido não empenhado no Tesouro Gerencial / SIAFI). O detalhe é o saldo real por célula orçamentária (Ação · PI · ND). A soma das células reconcilia com exatidão matemática com o total consolidado de cada OM.</p>
  <p>Fonte: CRÉDITO DISP.xlsx & EMPENHOS EMITIDOS (Google Drive / Tesouro Gerencial) · <b>⏱ Dados com defasagem de aproximadamente 24 horas.</b> · Painel atualizado em {esc(ger)}</p>
</footer>
<script>var RAW_METADATA={meta_json};var CELDATA={celdata_json};var NCDATA={ncdata_json};var DAYDATA={daydata_json};var TELADATA={teladata_json};var UNIDADES={ujs};var HISTDATA={histdata_json};var EMPENHODATA={empenhosdata_json};</script>
<script>{JS}
{JS_RASTREIO}</script>
</body></html>"""


# ============ CSS / JS (Constantes Sênior UI/UX) ============
CSS = r"""
/* ==========================================================================
   DESIGN TOKENS & MASTER UI/UX ARCHITECTURE (60fps GPU + WCAG 2.2 AAA)
   ========================================================================== */
*, *::before, *::after { box-sizing: border-box; margin: 0; padding: 0; }

:root {
  /* Escala Neutra HSL */
  --neutral-0:   #FFFFFF;
  --neutral-50:  #F8FAFC;
  --neutral-100: #F1F5F9;
  --neutral-200: #E2E8F0;
  --neutral-300: #CBD5E1;
  --neutral-400: #94A3B8;
  --neutral-500: #64748B;
  --neutral-600: #475569;
  --neutral-700: #334155;
  --neutral-800: #1E293B;
  --neutral-900: #0F172A;
  --neutral-950: #020617;

  /* Superfícies & Fundo */
  --bg:          var(--neutral-50);
  --bg-surface:  var(--neutral-0);
  --bg-elevated: var(--neutral-0);
  --bg-subtle:   var(--neutral-100);
  --surface:     var(--neutral-0);
  --surface-2:   var(--neutral-100);

  /* Tipografia & Textos */
  --ink:         var(--neutral-900);
  --ink-muted:   var(--neutral-500);
  --ink-soft:    var(--neutral-400);

  /* Bordas */
  --border:        var(--neutral-200);
  --border-strong: var(--neutral-300);
  --border-focus:  #2563EB;

  /* Cores de Marca & Primárias */
  --primary:        #1C4A73;
  --primary-strong: #143A5C;
  --primary-50:     #EFF6FF;
  --primary-600:    #2563EB;

  /* Cores Semânticas de Estado (WCAG AAA) */
  --success:        #059669;
  --success-strong: #047857;
  --success-main:   #059669;
  --success-bg:     #ECFDF5;
  --success-border: #A7F3D0;
  --hero-soft:      #F0FDF4;

  --warning:        #D97706;
  --warning-ink:    #92400E;
  --warning-main:   #D97706;
  --warning-bg:     #FFFBEB;
  --warning-border: #FDE68A;

  --danger:         #B91C1C;
  --danger-main:    #DC2626;
  --danger-bg:      #FEF2F2;
  --danger-border:  #FECACA;

  --gold:           #D99B26;
  --gold-bg:        #FFFDF5;
  --gold-border:    #FDE68A;
  --gold-dark:      #92400E;

  --focus:          #059669;
  --track:          #E2E8F0;

  /* Estágios Funil */
  --stg1: #1C4A73;
  --stg2: #3B82F6;
  --stg3: #10B981;

  /* Sombras Físicas em Camadas */
  --shadow-xs: 0 1px 2px rgba(15, 23, 42, 0.04);
  --shadow:    0 1px 3px rgba(15, 23, 42, 0.06), 0 1px 2px rgba(15, 23, 42, 0.04);
  --shadow-md: 0 4px 8px -2px rgba(15, 23, 42, 0.08), 0 2px 4px -2px rgba(15, 23, 42, 0.04);
  --shadow-h:  0 10px 20px -3px rgba(15, 23, 42, 0.10), 0 4px 6px -4px rgba(15, 23, 42, 0.05);
  --shadow-lg: 0 20px 25px -5px rgba(15, 23, 42, 0.10), 0 8px 10px -6px rgba(15, 23, 42, 0.04);

  /* Tipografia */
  --sans:  'Inter', -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif;
  --mono:  'JetBrains Mono', Consolas, monospace;
  --serif: 'Newsreader', Georgia, serif;

  /* Transições Spring */
  --ease-spring: cubic-bezier(0.16, 1, 0.3, 1);
  --ease-smooth: cubic-bezier(0.25, 1, 0.5, 1);

  /* Padrões Data Visualization Engineer (IBM Carbon + Tremor + Tufte) */
  --chart-grid:      rgba(15, 23, 42, 0.06);
  --chart-zero:      var(--neutral-400);
  --chart-axis:      var(--neutral-500);
  --chart-bar-hover: brightness(1.08);
}

/* --- Dark Mode Elegante (OLED + Baixa Fadiga Ocular) --- */
@media (prefers-color-scheme: dark) {
  :root:not([data-theme="light"]) {
    color-scheme: dark;
    --bg:          #090E17;
    --bg-surface:  #101926;
    --bg-elevated: #162234;
    --bg-subtle:   #1C2B40;
    --surface:     #101926;
    --surface-2:   #162234;

    --ink:         #F8FAFC;
    --ink-muted:   #94A3B8;
    --ink-soft:    #64748B;

    --border:        rgba(255, 255, 255, 0.08);
    --border-strong: rgba(255, 255, 255, 0.16);
    --border-focus:  #3B82F6;

    --primary:        #60A5FA;
    --primary-strong: #93C5FD;
    --primary-50:     #1E293B;
    --primary-600:    #3B82F6;

    --success:        #34D399;
    --success-strong: #34D399;
    --success-bg:     rgba(5, 150, 105, 0.15);
    --success-border: rgba(5, 150, 105, 0.35);
    --hero-soft:      rgba(5, 150, 105, 0.08);

    --warning:        #FBBF24;
    --warning-ink:    #FBBF24;
    --warning-main:   #F59E0B;
    --warning-bg:     rgba(217, 119, 6, 0.15);
    --warning-border: rgba(217, 119, 6, 0.35);

    --danger:         #F87171;
    --danger-main:    #EF4444;
    --danger-bg:      rgba(220, 38, 38, 0.15);
    --danger-border:  rgba(220, 38, 38, 0.35);

    --gold:           #F59E0B;
    --gold-bg:        rgba(217, 155, 38, 0.15);
    --gold-border:    rgba(217, 155, 38, 0.35);
    --gold-dark:      #FDE68A;

    --focus:          #34D399;
    --track:          #1E293B;

    --stg1: #60A5FA;
    --stg2: #93C5FD;
    --stg3: #34D399;

    --shadow-xs: none;
    --shadow:    0 2px 6px rgba(0, 0, 0, 0.4);
    --shadow-md: 0 4px 12px rgba(0, 0, 0, 0.5);
    --shadow-h:  0 10px 24px rgba(0, 0, 0, 0.6);
    --chart-grid: rgba(255, 255, 255, 0.06);
    --chart-zero: var(--neutral-500);
    --chart-axis: var(--neutral-400);
  }
}

:root[data-theme="dark"] {
  color-scheme: dark;
  --bg:          #090E17;
  --bg-surface:  #101926;
  --bg-elevated: #162234;
  --bg-subtle:   #1C2B40;
  --surface:     #101926;
  --surface-2:   #162234;

  --ink:         #F8FAFC;
  --ink-muted:   #94A3B8;
  --ink-soft:    #64748B;

  --border:        rgba(255, 255, 255, 0.08);
  --border-strong: rgba(255, 255, 255, 0.16);
  --border-focus:  #3B82F6;

  --primary:        #60A5FA;
  --primary-strong: #93C5FD;
  --primary-50:     #1E293B;
  --primary-600:    #3B82F6;

  --success:        #34D399;
  --success-strong: #34D399;
  --success-main:   #10B981;
  --success-bg:     rgba(5, 150, 105, 0.15);
  --success-border: rgba(5, 150, 105, 0.35);
  --hero-soft:      rgba(5, 150, 105, 0.08);

  --warning:        #FBBF24;
  --warning-ink:    #FBBF24;
  --warning-main:   #F59E0B;
  --warning-bg:     rgba(217, 119, 6, 0.15);
  --warning-border: rgba(217, 119, 6, 0.35);

  --danger:         #F87171;
  --danger-main:    #EF4444;
  --danger-bg:      rgba(220, 38, 38, 0.15);
  --danger-border:  rgba(220, 38, 38, 0.35);

  --gold:           #F59E0B;
  --gold-bg:        rgba(217, 155, 38, 0.15);
  --gold-border:    rgba(217, 155, 38, 0.35);
  --gold-dark:      #FDE68A;

  --focus:          #34D399;
  --track:          #1E293B;

  --stg1: #60A5FA;
  --stg2: #93C5FD;
  --stg3: #34D399;

  --shadow-xs: none;
  --shadow:    0 2px 6px rgba(0, 0, 0, 0.4);
  --shadow-md: 0 4px 12px rgba(0, 0, 0, 0.5);
  --shadow-h:  0 10px 24px rgba(0, 0, 0, 0.6);
  --chart-grid: rgba(255, 255, 255, 0.06);
  --chart-zero: var(--neutral-500);
  --chart-axis: var(--neutral-400);
}

:root[data-theme="light"] {
  color-scheme: light;
  --bg:          var(--neutral-50);
  --bg-surface:  var(--neutral-0);
  --bg-elevated: var(--neutral-0);
  --bg-subtle:   var(--neutral-100);
  --surface:     var(--neutral-0);
  --surface-2:   var(--neutral-100);
  --ink:         var(--neutral-900);
  --ink-muted:   var(--neutral-500);
  --border:        var(--neutral-200);
  --border-strong: var(--neutral-300);
  --hero-soft:      #F0FDF4;
  --chart-grid: rgba(15, 23, 42, 0.06);
  --chart-zero: var(--neutral-400);
  --chart-axis: var(--neutral-500);
}

html {
  transition: background-color .2s var(--ease-smooth), color .2s var(--ease-smooth);
  font-size: 16px;
  scroll-behavior: smooth;
}

body {
  background: var(--bg);
  color: var(--ink);
  font-family: var(--sans);
  font-size: 0.9375rem;
  line-height: 1.55;
  -webkit-font-smoothing: antialiased;
  -moz-osx-font-smoothing: grayscale;
}

.num {
  font-family: var(--mono);
  font-variant-numeric: tabular-nums lining-nums;
  font-feature-settings: "tnum" 1, "lnum" 1;
}

.visually-hidden {
  position: absolute;
  width: 1px; height: 1px;
  overflow: hidden;
  clip: rect(0 0 0 0);
}

.wrap {
  max-width: min(98vw, 1860px);
  margin: 0 auto;
  padding: 0 24px 64px;
}

.sec { margin-top: 36px; }
.eyebrow {
  font-size: 0.75rem;
  font-weight: 700;
  text-transform: uppercase;
  letter-spacing: 0.12em;
  color: var(--ink-muted);
  margin-bottom: 12px;
}

.sec-nota {
  font-size: 0.8125rem;
  color: var(--ink-muted);
  margin: -4px 0 16px;
  max-width: 960px;
  line-height: 1.6;
}
.sec-nota b { color: var(--ink); font-weight: 600; }

/* Botões Excel Profissionais */
.btn-excel {
  position: relative;
  display: inline-flex;
  align-items: center;
  gap: 8px;
  background: linear-gradient(135deg, #107C41 0%, #0B5E31 100%);
  color: #FFFFFF !important;
  border: 1px solid #0E6B38;
  border-radius: 8px;
  padding: 0 16px;
  min-height: 48px;
  font-family: var(--sans);
  font-size: 0.8125rem;
  font-weight: 600;
  cursor: pointer;
  box-shadow: 0 2px 4px rgba(16, 124, 65, 0.2);
  transition: transform .2s var(--ease-spring);
  white-space: nowrap;
}
.btn-excel::after {
  content: '';
  position: absolute; inset: -1px;
  border-radius: inherit;
  background: linear-gradient(135deg, #148C4A 0%, #0E733D 100%);
  box-shadow: 0 6px 14px rgba(16, 124, 65, 0.32);
  opacity: 0;
  pointer-events: none;
  transition: opacity .2s var(--ease-smooth);
}
.btn-excel:hover {
  transform: translateY(-2px);
}
.btn-excel:hover::after {
  opacity: 1;
}
.btn-excel:active {
  transform: translateY(0) scale(0.97);
}
.btn-excel:active::after {
  opacity: 0;
}
.btn-excel-ic { font-size: 1rem; line-height: 1; }
.btn-excel-lg { padding: 10px 20px; font-size: 0.875rem; border-radius: 10px; }

/* Abas de Topo (Segmented Control Fluido) */
.toptabs {
  display: flex;
  gap: 6px;
  margin: 24px 0 8px;
  background: var(--bg-subtle);
  border: 1px solid var(--border);
  border-radius: 12px;
  padding: 5px;
}
.toptab {
  flex: 1;
  background: transparent;
  border: none;
  color: var(--ink-muted);
  font-family: var(--sans);
  font-size: 0.875rem;
  font-weight: 600;
  padding: 10px 16px;
  min-height: 48px;
  border-radius: 8px;
  cursor: pointer;
  transition: color .2s var(--ease-out-expo), background-color .2s var(--ease-out-expo), box-shadow .2s var(--ease-spring);
}
.toptab.on {
  background: var(--bg-surface);
  color: var(--ink);
  box-shadow: var(--shadow-md);
  font-weight: 700;
}
.toptab:hover:not(.on) { color: var(--ink); background: rgba(0,0,0,0.03); }
:root[data-theme="dark"] .toptab:hover:not(.on) { background: rgba(255,255,255,0.04); }

/* Topbar & Header */
.bcms-bar {
  height: 4px;
  background: var(--accent, #DC2626);
  transition: background-color var(--tr-smooth, 250ms ease);
}
.topbar {
  position: sticky;
  top: 0;
  z-index: 40;
  background: color-mix(in srgb, var(--bg-surface) 88%, transparent);
  backdrop-filter: blur(14px);
  -webkit-backdrop-filter: blur(14px);
  border-bottom: 1px solid var(--border);
  padding: 16px 24px;
  display: flex;
  justify-content: space-between;
  align-items: center;
  gap: 16px;
}
.brand { display: flex; align-items: center; gap: 14px; }
.brasao {
  width: 48px;
  height: 48px;
  object-fit: contain;
  flex: none;
  filter: drop-shadow(0 2px 4px rgba(0, 0, 0, 0.12));
}
h1 {
  font-family: var(--serif);
  font-size: clamp(1.25rem, 1.1rem + 0.8vw, 1.75rem);
  font-weight: 700;
  letter-spacing: -0.01em;
  line-height: 1.15;
  color: var(--ink);
}
.subtitle {
  font-size: 0.78125rem;
  color: var(--ink-muted);
  margin-top: 3px;
}
.topbar-r { display: flex; align-items: center; gap: 12px; }
.selo-wrap { display: flex; flex-direction: column; align-items: flex-end; gap: 3px; }
.selo {
  display: inline-flex;
  align-items: center;
  gap: 6px;
  background: var(--bg-subtle);
  color: var(--ink-muted);
  border: 1px solid var(--border);
  border-radius: 999px;
  padding: 5px 12px;
  font-size: 0.78125rem;
  font-weight: 600;
  white-space: nowrap;
}
.live-dot {
  width: 7px;
  height: 7px;
  border-radius: 50%;
  background: var(--success);
  box-shadow: 0 0 8px var(--success);
}
.selo-delay { font-size: 0.6875rem; color: var(--warning-ink); font-weight: 600; white-space: nowrap; }

/* Botão Tema */
.theme {
  width: 48px;
  height: 48px;
  border: 1px solid var(--border);
  background: var(--bg-surface);
  border-radius: 9px;
  color: var(--ink-muted);
  cursor: pointer;
  display: grid;
  place-items: center;
  transition: border-color .2s var(--ease-out-expo), color .2s var(--ease-out-expo), transform .2s var(--ease-spring);
}
.theme:hover { border-color: var(--border-strong); color: var(--ink); transform: scale(1.05); }
.theme svg { width: 18px; height: 18px; }
.ic-moon { display: none; }
:root[data-theme="dark"] .ic-sun, html:not([data-theme]) .ic-sun { display: block; }
:root[data-theme="dark"] .ic-moon { display: block; }
:root[data-theme="dark"] .ic-sun { display: none; }
@media (prefers-color-scheme: dark) {
  html:not([data-theme]) .ic-sun { display: none; }
  html:not([data-theme]) .ic-moon { display: block; }
}

/* Barra de Navegação OMDS */
.omds-nav {
  background: var(--bg-surface);
  border-bottom: 1px solid var(--border);
  position: relative;
  z-index: 30;
}
.omds-nav-wrap {
  position: relative;
  max-width: min(98vw, 1860px);
  margin: 0 auto;
  display: flex;
  align-items: center;
}
.omds-nav-in {
  width: 100%;
  margin: 0 auto;
  padding: 10px 42px;
  display: flex;
  gap: 10px;
  overflow-x: auto;
  -webkit-overflow-scrolling: touch;
  scrollbar-width: none;
  -ms-overflow-style: none;
}
.omds-scroll-btn {
  position: absolute;
  top: 50%;
  transform: translateY(-50%);
  z-index: 35;
  width: 32px;
  height: 32px;
  min-height: 32px;
  padding: 0;
  border-radius: 50%;
  background: var(--bg-card, #1E293B);
  border: 1px solid var(--border-strong, rgba(255, 255, 255, 0.16));
  color: var(--ink, #F8FAFC);
  box-shadow: 0 2px 8px rgba(0, 0, 0, 0.35);
  display: flex;
  align-items: center;
  justify-content: center;
  cursor: pointer;
  transition: opacity .2s ease, transform .2s ease, background-color .2s ease;
  opacity: 0.88;
}
.omds-scroll-btn:hover {
  opacity: 1;
  background: var(--surface, #2D3748);
  transform: translateY(-50%) scale(1.08);
}
.omds-scroll-btn:active {
  transform: translateY(-50%) scale(0.95);
}
.omds-scroll-btn.hidden {
  opacity: 0;
  pointer-events: none;
}
.omds-scroll-prev { left: 6px; }
.omds-scroll-next { right: 6px; }
.omds-nav-in::-webkit-scrollbar {
  display: none;
  width: 0;
  height: 0;
}
.omds {
  flex: none;
  display: inline-flex;
  align-items: center;
  gap: 8px;
  padding: 7px 15px 7px 9px;
  min-height: 48px;
  border: 1px solid var(--border);
  border-radius: 999px;
  background: var(--bg-subtle);
  color: var(--ink-muted);
  font-family: var(--sans);
  font-size: 0.8125rem;
  font-weight: 700;
  cursor: pointer;
  white-space: nowrap;
  transition: transform .2s var(--ease-spring), border-color .2s var(--ease-out-expo), color .2s var(--ease-out-expo), background-color .2s var(--ease-out-expo);
}
.omds img { width: 22px; height: 22px; object-fit: contain; flex: none; }
.omds:hover { border-color: var(--border-strong); color: var(--ink); transform: translateY(-1px); }
.omds.on {
  color: #FFFFFF;
  background: var(--accent, #CE2B2B);
  border-color: var(--accent, #CE2B2B);
  box-shadow: 0 4px 12px color-mix(in srgb, var(--accent, #CE2B2B) 40%, transparent);
}
.omds.on img { filter: drop-shadow(0 0 2px rgba(255,255,255,0.7)); }

.omds-rank {
  background: linear-gradient(135deg, var(--bg-subtle) 0%, var(--gold-bg) 100%);
  border-color: var(--gold-border);
  color: var(--gold-dark);
}
.omds-rank.on {
  background: linear-gradient(135deg, #D99B26 0%, #B47810 100%) !important;
  border-color: #B47810 !important;
  color: #FFFFFF !important;
  box-shadow: 0 4px 14px rgba(217, 155, 38, 0.45);
}
.rank-icon { font-size: 0.9375rem; }

/* Cards & Superfícies */
.card {
  position: relative;
  background: var(--bg-surface);
  border: 1px solid var(--border);
  border-radius: 14px;
  padding: 20px;
  box-shadow: var(--shadow);
  transition: border-color .2s var(--ease-out-expo);
}
.card:hover { border-color: var(--border-strong); }

/* Hero Card Moderno */
.hero {
  margin-top: 24px;
  background: var(--hero-soft);
  border: 1px solid var(--border);
  border-left: 5px solid var(--success);
  border-radius: 16px;
  padding: 24px 28px;
  display: grid;
  grid-template-columns: 1.35fr 1fr;
  gap: 28px;
  align-items: center;
  box-shadow: var(--shadow-md);
}
.hero-cmd {
  border-left-color: var(--gold);
  background: var(--gold-bg);
}
.hero-num {
  font-size: clamp(2.2rem, 1.8rem + 2vw, 3.25rem);
  font-weight: 800;
  letter-spacing: -0.025em;
  color: var(--success-strong);
  line-height: 1.05;
  margin: 6px 0 16px;
}
.hero-cmd .hero-num { color: var(--gold-dark); }

.hero-eq {
  display: flex;
  flex-wrap: wrap;
  align-items: center;
  gap: 8px;
}
.hero-eq-box {
  background: var(--bg-surface);
  border: 1px solid var(--border);
  border-radius: 8px;
  padding: 6px 12px;
  display: flex;
  flex-direction: column;
  gap: 2px;
  box-shadow: var(--shadow-xs);
}
.hero-eq-box .eq-tag {
  font-size: 0.625rem;
  font-weight: 700;
  text-transform: uppercase;
  letter-spacing: 0.08em;
  color: var(--ink-muted);
}
.hero-eq-box .eq-val {
  font-size: 0.9375rem;
  font-weight: 700;
  color: var(--ink);
}
.hero-eq-box.eq-highlight {
  border-color: var(--success-border);
  background: var(--success-bg);
}
.hero-eq-box.eq-highlight .eq-val { color: var(--success-strong); }
.hero-eq-sign {
  font-size: 1.25rem;
  font-weight: 300;
  color: var(--ink-muted);
  padding: 0 2px;
}

.delta {
  display: inline-flex;
  align-items: center;
  gap: 6px;
  font-size: 0.8125rem;
  font-weight: 600;
  margin-bottom: 12px;
  padding: 4px 12px;
  border-radius: 999px;
  background: var(--bg-subtle);
  border: 1px solid var(--border);
}
.delta.up { color: var(--success-strong); }
.delta.down { color: var(--danger); }
.delta.flat { color: var(--ink-muted); }
.delta small { font-weight: 400; color: var(--ink-muted); }

/* KPIs Grid */
.kpis {
  display: grid;
  grid-template-columns: repeat(4, 1fr);
  gap: 16px;
}
.kpi {
  position: relative;
  background: var(--bg-surface);
  border: 1px solid var(--border);
  border-left: 4px solid var(--border);
  border-radius: 12px;
  padding: 16px 18px;
  box-shadow: var(--shadow);
  display: flex;
  flex-direction: column;
  justify-content: space-between;
  transition: transform .2s var(--ease-spring);
}
.kpi::after {
  content: '';
  position: absolute;
  inset: -1px;
  border-radius: inherit;
  box-shadow: var(--shadow-md);
  opacity: 0;
  pointer-events: none;
  transition: opacity .2s var(--ease-out-expo);
}
.kpi:hover { transform: translateY(-2px); }
.kpi:hover::after { opacity: 1; }
.kpi-total { border-left-color: #6366F1; }
.kpi-prov { border-left-color: var(--primary-600); }
.kpi-emp  { border-left-color: var(--warning-main); }
.kpi-liq  { border-left-color: var(--stg2); }
.kpi-pag  { border-left-color: var(--success); }
.kpi-l {
  font-size: 0.75rem;
  font-weight: 700;
  letter-spacing: 0.05em;
  color: var(--ink-muted);
  text-transform: uppercase;
}
.kpi-v {
  font-family: var(--mono);
  font-variant-numeric: tabular-nums lining-nums;
  font-feature-settings: "tnum" 1, "lnum" 1;
  font-size: 1.5rem;
  font-weight: 700;
  margin: 6px 0;
  color: var(--ink);
  letter-spacing: -0.015em;
}
.chip {
  display: inline-flex;
  align-items: center;
  gap: 4px;
  font-size: 0.6875rem;
  font-weight: 600;
  color: var(--ink-muted);
  background: var(--bg-subtle);
  border: 1px solid var(--border);
  border-radius: 999px;
  padding: 2px 8px;
  width: fit-content;
  letter-spacing: 0.02em;
}

/* Grids */
.grid2 { display: grid; grid-template-columns: 1fr 1fr; gap: 18px; }

/* Cards de UASG */
.uasg { display: flex; flex-direction: column; gap: 10px; }
.uasg-h { display: flex; align-items: center; gap: 10px; flex-wrap: wrap; }
.uasg-cod { font-size: 1rem; font-weight: 700; }
.uasg-nome { font-size: 0.8125rem; color: var(--ink-muted); }
.uasg-disp { display: flex; justify-content: space-between; align-items: baseline; margin-top: 4px; }
.uasg-disp-l { font-size: 0.75rem; font-weight: 600; text-transform: uppercase; color: var(--ink-muted); }
.uasg-disp-v { font-size: 1.375rem; font-weight: 800; color: var(--success-strong); }
.uasg-eq { font-size: 0.78125rem; color: var(--ink-muted); }
.uasg-eq i { font-style: normal; color: var(--warning-ink); font-weight: 600; }
.uasg-exec { margin-top: 4px; }
.exec-l { display: flex; justify-content: space-between; font-size: 0.75rem; color: var(--ink-muted); margin-bottom: 5px; font-weight: 600; }
.exec-track { height: 8px; background: var(--track); border-radius: 999px; overflow: hidden; }
.exec-fill { height: 100%; background: var(--primary-600); border-radius: 999px; }

/* Módulo Créditos em Tela por NC */
.et-head {
  display: flex;
  flex-wrap: wrap;
  gap: 14px;
  align-items: stretch;
  margin-bottom: 16px;
}
.et-kpi {
  background: var(--bg-surface);
  border: 1px solid var(--border);
  border-radius: 12px;
  padding: 14px 18px;
  display: flex;
  flex-direction: column;
  gap: 3px;
  min-width: 140px;
  box-shadow: var(--shadow);
  transition: transform .2s var(--ease-spring), border-color .2s ease;
}
.et-kpi:hover { transform: translateY(-2px); border-color: var(--border-strong); }
.et-kpi span { font-size: 0.6875rem; font-weight: 700; text-transform: uppercase; letter-spacing: 0.06em; color: var(--ink-muted); }
.et-kpi b { font-size: 1.25rem; font-weight: 700; color: var(--ink); display: flex; align-items: baseline; }
.et-unit { font-size: 0.8125rem; font-weight: 500; font-family: var(--sans); color: var(--ink-muted); margin-left: 5px; }
.et-hero { background: var(--hero-soft); border-left: 4px solid var(--success); }
.et-hero b { font-size: 1.5rem; color: var(--success-strong); }
.et-action { display: flex; align-items: center; }
.et-meta { margin-left: auto; align-self: center; font-size: 0.75rem; color: var(--ink-muted); text-align: right; line-height: 1.5; }

/* Badges de Idade de Crédito (Semáforo) */
.badge-age {
  display: inline-block;
  padding: 2px 8px;
  border-radius: 6px;
  font-size: 0.75rem;
  font-weight: 700;
  font-family: var(--mono);
}
.age-green { background: var(--success-bg); color: var(--success-strong); border: 1px solid var(--success-border); }
.age-amber { background: var(--warning-bg); color: var(--warning-ink); border: 1px solid var(--warning-border); }
.age-red   { background: var(--danger-bg);  color: var(--danger);       border: 1px solid var(--danger-border); }
.age-none  { color: var(--ink-muted); }

/* Pílula de Fonte (160 / 167) */
.pill-fonte {
  display: inline-block;
  font-size: 0.6875rem;
  font-weight: 700;
  font-family: var(--mono);
  color: var(--primary);
  background: var(--bg-subtle);
  border: 1px solid var(--border-strong);
  border-radius: 5px;
  padding: 1px 7px;
}

/* Tabelas e Ferramentas */
.tabs {
  display: flex;
  gap: 6px;
  border-bottom: 1px solid var(--border);
  margin-bottom: 16px;
  overflow-x: auto;
}
.tab {
  background: none;
  border: none;
  border-bottom: 2px solid transparent;
  color: var(--ink-muted);
  font-family: var(--sans);
  font-size: 0.8125rem;
  font-weight: 600;
  padding: 10px 16px;
  cursor: pointer;
  white-space: nowrap;
  transition: transform .2s var(--ease-out-expo), color .2s var(--ease-out-expo), background-color .2s var(--ease-out-expo), border-color .2s var(--ease-out-expo);
}
.tab.on { color: var(--success-strong); border-bottom-color: var(--success); font-weight: 700; }
.tab:hover:not(.on) { color: var(--ink); }

.tbl-tools {
  display: flex;
  align-items: center;
  gap: 12px;
  margin-bottom: 12px;
  flex-wrap: wrap;
}
.tbl-search {
  flex: 1;
  min-width: 240px;
  background: var(--bg-surface);
  border: 1px solid var(--border);
  border-radius: 10px;
  padding: 10px 14px;
  color: var(--ink);
  font-family: var(--sans);
  font-size: 0.875rem;
  box-shadow: var(--shadow-xs);
  transition: border-color .2s var(--ease-out-expo), box-shadow .2s var(--ease-out-expo);
}
.tbl-search:focus {
  outline: 2px solid var(--border-focus);
  outline-offset: 1px;
  border-color: var(--border-focus);
}
.tbl-count { font-size: 0.78125rem; color: var(--ink-muted); margin-left: auto; font-weight: 500; }
.toggle-zero {
  display: inline-flex;
  align-items: center;
  gap: 6px;
  font-size: 0.8125rem;
  font-weight: 600;
  color: var(--ink-muted);
  cursor: pointer;
  user-select: none;
  padding: 6px 10px;
  border-radius: 8px;
  background: var(--bg-subtle);
  border: 1px solid var(--border);
  transition: all .2s var(--ease-out-expo);
  white-space: nowrap;
}
.toggle-zero:hover {
  background: var(--bg-surface);
  color: var(--ink);
  border-color: var(--border-strong);
}
.toggle-zero input[type="checkbox"] {
  width: 15px;
  height: 15px;
  accent-color: var(--primary, #2563EB);
  cursor: pointer;
}
.pill-100 {
  display: inline-block;
  font-size: 10px;
  font-weight: 700;
  padding: 2px 7px;
  border-radius: 999px;
  background: rgba(148, 163, 184, 0.16);
  color: var(--ink-muted, #64748b);
  border: 1px solid rgba(148, 163, 184, 0.25);
  margin-right: 6px;
  letter-spacing: 0.02em;
  text-transform: uppercase;
}
.cel-zerada {
  opacity: 0.82;
  transition: opacity .15s;
}
.cel-zerada:hover {
  opacity: 1;
}
.tbl-scroll {
  overflow-x: auto;
  border: 1px solid var(--border);
  border-radius: 14px;
  background: var(--bg-surface);
  box-shadow: var(--shadow);
  transition: box-shadow .15s ease;
}
/* Indicador de rolagem horizontal: sombra interna nas bordas quando ha
   mais colunas fora da area visivel (essencial em telas estreitas). */
.tbl-scroll.can-scroll-left  { box-shadow: var(--shadow), inset 14px 0 12px -12px rgba(0,0,0,.22); }
.tbl-scroll.can-scroll-right { box-shadow: var(--shadow), inset -14px 0 12px -12px rgba(0,0,0,.22); }
.tbl-scroll.can-scroll-left.can-scroll-right {
  box-shadow: var(--shadow), inset 14px 0 12px -12px rgba(0,0,0,.22), inset -14px 0 12px -12px rgba(0,0,0,.22);
}
@media (max-width: 720px) {
  .tbl-scroll.can-scroll-right::before {
    content: "\21D4  arraste a tabela para o lado para ver mais colunas";
    display: block;
    font-size: 0.6875rem;
    font-weight: 600;
    color: var(--ink-soft);
    background: var(--bg-surface);
    padding: 6px 12px;
    border-bottom: 1px dashed var(--border);
  }
}

table.det { border-collapse: collapse; width: 100%; font-size: 0.875rem; }
.det th {
  position: sticky;
  top: 0;
  z-index: 10;
  background: var(--bg-subtle);
  color: var(--ink-muted);
  font-size: 0.6875rem;
  font-weight: 700;
  text-transform: uppercase;
  letter-spacing: 0.06em;
  text-align: left;
  padding: 12px 14px;
  cursor: pointer;
  white-space: nowrap;
  border-bottom: 1px solid var(--border);
  user-select: none;
}
.det th.num, .det td.num { text-align: right; }
.det th .sort { display: inline-block; width: 12px; color: var(--success); }
.det td {
  padding: 10px 14px;
  border-bottom: 1px solid var(--border);
  color: var(--ink);
}
.det td.num { font-weight: 500; }
.det td.anchor, .det th.anchor, .det tfoot td.anchor {
  font-weight: 700;
  color: var(--success);
}
:root[data-theme="dark"] .det td.anchor,
:root[data-theme="dark"] .det tfoot td.anchor {
  color: #34D399;
}
.det tbody tr:hover { background: var(--bg-subtle); }
.det .obj { max-width: 360px; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; color: var(--ink-muted); }
/* [COMPACTA] lista de NC: linhas mais baixas e mais texto útil visível.
   Reduz padding/fonte (46px -> ~32px por linha) e devolve à descrição o espaço
   liberado pelo nº curto da NC. */
.det-compact td { padding: 5px 10px; line-height: 1.35; }
.det-compact th { padding: 8px 10px; }
.det-compact tfoot td { padding: 8px 10px; }
.det-compact .obj { max-width: 560px; color: var(--ink); }
.det-compact .mono2 { font-size: 0.78125rem; }
.det-compact .badge-age { padding: 1px 7px; font-size: 0.6875rem; }
.det-compact .pill-fonte { padding: 1px 7px; font-size: 0.6875rem; }
.nc-num { font-weight: 700; letter-spacing: .01em; }
.nc-ug { color: var(--ink-muted); font-weight: 500; }
/* selo de crédito vindo de mudança de ND (objeto herdado da NC de origem) */
.tag-nd {
  display: inline-block; padding: 0 6px; margin-right: 5px; border-radius: 5px;
  background: var(--warning-bg, rgba(181,130,43,.14)); color: var(--warning-ink, #8A631C);
  font-size: 0.6875rem; font-weight: 700; white-space: nowrap; vertical-align: 1px;
}
/* ---- barra de filtros da lista em tela ---- */
.tbl-filtros {
  display: flex; flex-wrap: wrap; align-items: center; gap: 8px;
  padding: 10px 12px; margin-bottom: 10px; border-radius: 10px;
  background: var(--surface-2); border: 1px solid var(--border);
}
.flt-lbl { font-size: 0.75rem; font-weight: 700; text-transform: uppercase; letter-spacing: .06em; color: var(--ink-muted); }
.flt {
  font-family: inherit; font-size: 0.8125rem; color: var(--ink);
  background: var(--surface); border: 1px solid var(--border-strong);
  border-radius: 8px; padding: 6px 10px; max-width: 240px; cursor: pointer;
}
.flt:focus-visible { outline: 2px solid var(--focus); outline-offset: 1px; }

/* Contraste estrito e compatibilidade para dropdowns/selects em tema escuro e claro */
select, .flt, .hist-select {
  color-scheme: light dark;
}
.flt option, .flt optgroup,
.hist-select option, .hist-select optgroup,
select option, select optgroup {
  background-color: var(--bg-surface);
  color: var(--ink);
}
:root[data-theme="dark"] select,
:root[data-theme="dark"] select option,
:root[data-theme="dark"] select optgroup,
:root[data-theme="dark"] .flt,
:root[data-theme="dark"] .flt option,
:root[data-theme="dark"] .flt optgroup,
:root[data-theme="dark"] .hist-select,
:root[data-theme="dark"] .hist-select option,
:root[data-theme="dark"] .hist-select optgroup,
:root:not([data-theme="light"]) select,
:root:not([data-theme="light"]) select option,
:root:not([data-theme="light"]) select optgroup,
:root:not([data-theme="light"]) .flt,
:root:not([data-theme="light"]) .flt option,
:root:not([data-theme="light"]) .flt optgroup,
:root:not([data-theme="light"]) .hist-select,
:root:not([data-theme="light"]) .hist-select option,
:root:not([data-theme="light"]) .hist-select optgroup {
  color-scheme: dark !important;
  background-color: #101926 !important;
  color: #F8FAFC !important;
}
:root[data-theme="light"] select,
:root[data-theme="light"] select option,
:root[data-theme="light"] select optgroup,
:root[data-theme="light"] .flt,
:root[data-theme="light"] .flt option,
:root[data-theme="light"] .flt optgroup,
:root[data-theme="light"] .hist-select,
:root[data-theme="light"] .hist-select option,
:root[data-theme="light"] .hist-select optgroup {
  color-scheme: light !important;
  background-color: #FFFFFF !important;
  color: #0F172A !important;
}
select option:checked, .flt option:checked, .hist-select option:checked {
  background-color: #2563EB !important;
  color: #FFFFFF !important;
}
.flt-limpa {
  font-family: inherit; font-size: 0.75rem; font-weight: 600; color: var(--ink-muted);
  background: transparent; border: 1px solid var(--border-strong); border-radius: 8px;
  padding: 6px 10px; cursor: pointer;
}
.flt-limpa:hover { color: var(--danger); border-color: var(--danger); }
.flt-limpa:disabled, .btn-pag:disabled { opacity: 0.4; cursor: not-allowed; pointer-events: none; }
.flt-resumo { font-size: 0.8125rem; color: var(--ink-muted); font-weight: 600; }
.flt-resumo.on { color: var(--primary); }
@media (max-width: 640px) { .flt { flex: 1 1 100%; max-width: none; } }
/* ---- modal por etapas do crédito ---- */
.m-etapas { display: flex; flex-wrap: wrap; gap: 6px; margin: 14px 0 4px; border-bottom: 1px solid var(--border); padding-bottom: 10px; }
.m-etapa {
  border: 1px solid var(--border); background: var(--bg-subtle); color: var(--ink-muted);
  border-radius: 999px; padding: 6px 14px; font-size: 0.8125rem; font-weight: 600;
  cursor: pointer; transition: transform .2s var(--ease-out-expo), color .2s var(--ease-out-expo), background-color .2s var(--ease-out-expo), border-color .2s var(--ease-out-expo); font-family: inherit;
}
.m-etapa:hover { color: var(--ink); border-color: var(--border-strong); }
.m-etapa.on { background: var(--primary); border-color: var(--primary); color: #fff; }
.m-etapa-body { padding-top: 14px; }
.m-tela-card {
  display: flex; flex-direction: column; gap: 4px; padding: 18px 20px; border-radius: 14px;
  background: var(--hero-soft, rgba(15,122,90,.10)); border: 1px solid var(--success, #0F7A5A);
}
.m-tela-lbl { font-size: 0.75rem; font-weight: 700; text-transform: uppercase; letter-spacing: .06em; color: var(--success-strong, #0B5E45); }
.m-tela-val { font-size: 2rem; font-weight: 800; line-height: 1.1; font-variant-numeric: tabular-nums; color: var(--ink); }
.m-tela-meta { font-size: 0.8125rem; color: var(--ink-muted); }
.m-org { margin-top: 14px; border: 1px dashed var(--warning, #B5822B); border-radius: 12px; overflow: hidden; }
.m-org-h { padding: 8px 14px; background: var(--warning-bg, rgba(181,130,43,.12)); font-size: 0.8125rem; color: var(--warning-ink, #8A631C); }
.m-org-b { padding: 10px 14px; }
.m-org-b span { font-size: 0.75rem; color: var(--ink-muted); }
.m-org-b p { margin-top: 4px; font-size: 0.875rem; color: var(--ink); }
.m-nc-desc.big { font-size: 0.9375rem; line-height: 1.5; color: var(--ink); }
.m-nc-esta { border-color: var(--primary); box-shadow: 0 0 0 1px var(--primary) inset; }
.m-nc-tag { font-style: normal; font-size: 0.625rem; font-weight: 700; text-transform: uppercase;
  background: var(--primary); color: #fff; padding: 1px 6px; border-radius: 4px; margin-left: 6px; }
.m-barra { margin: 14px 0 4px; }
.m-barra-t { display: flex; justify-content: space-between; font-size: 0.8125rem; margin-bottom: 5px; color: var(--ink-muted); }
.m-barra-t b { color: var(--ink); font-variant-numeric: tabular-nums; }
.m-barra-track { height: 10px; border-radius: 999px; background: var(--track, #E4E8EF); overflow: hidden; }
.m-barra-fill { height: 100%; border-radius: 999px; background: var(--success, #0F7A5A); }
.det .mono2 { font-size: 0.8125rem; color: var(--ink-muted); }
.cell-neg { color: var(--danger); background: var(--danger-bg); }
.det tfoot td { padding: 12px 14px; font-weight: 700; background: var(--bg-subtle); border-top: 2px solid var(--border-strong); }
.cel-row {
  cursor: pointer;
  transition: background-color .15s ease, transform .15s ease;
}
.cel-row:hover {
  background-color: var(--primary-50, rgba(37, 99, 235, 0.05)) !important;
}
:root[data-theme="dark"] .cel-row:hover {
  background-color: rgba(59, 130, 246, 0.12) !important;
}
.cel-row:focus-visible {
  outline: 2px solid var(--primary-600, #2563EB);
  outline-offset: -2px;
}
.cel-row .chev {
  display: inline-block;
  float: right;
  margin-left: 8px;
  color: var(--ink-soft);
  font-weight: 600;
  font-style: normal;
  font-size: 0.95rem;
  line-height: 1;
  transition: transform .18s cubic-bezier(0.16, 1, 0.3, 1), color .18s ease;
}
.cel-row:hover .chev {
  color: var(--success);
  transform: translateX(3px);
}

/* Pódio & Benchmarking (Ranking OMDS) */
.ranking-header-card {
  margin-top: 24px;
  padding: 26px 30px;
  background: var(--bg-surface);
  border: 1px solid var(--border);
  border-top: 5px solid var(--gold);
  border-radius: 16px;
  box-shadow: var(--shadow-md);
}
.rh-tag { font-size: 0.6875rem; font-weight: 800; letter-spacing: 0.14em; color: var(--gold-dark); margin-bottom: 6px; }
.rh-title { font-family: var(--serif); font-size: clamp(1.4rem, 1.2rem + 1vw, 2rem); font-weight: 700; margin-bottom: 8px; line-height: 1.2; }
.rh-desc { font-size: 0.875rem; color: var(--ink-muted); max-width: 900px; line-height: 1.6; }

.podium-wrap {
  display: grid;
  grid-template-columns: repeat(3, 1fr);
  gap: 20px;
  margin-top: 18px;
  align-items: end;
}
.podium-step {
  position: relative;
  background: var(--bg-surface);
  border: 1px solid var(--border);
  border-radius: 16px;
  padding: 24px 20px 20px;
  text-align: center;
  cursor: pointer;
  box-shadow: var(--shadow);
  transition: opacity .25s var(--ease-out-expo), transform .25s var(--ease-spring);
  display: flex;
  flex-direction: column;
  align-items: center;
}
.podium-step:hover {
  transform: translateY(-6px);
  box-shadow: var(--shadow-h);
  border-color: var(--border-strong);
}
.podium-gold {
  border-top: 6px solid #F59E0B;
  background: linear-gradient(to bottom, var(--gold-bg), var(--bg-surface));
  order: 2;
  padding-top: 32px;
  margin-bottom: 16px;
}
.podium-silver {
  border-top: 6px solid #94A3B8;
  background: linear-gradient(to bottom, var(--bg-subtle), var(--bg-surface));
  order: 1;
}
.podium-bronze {
  border-top: 6px solid #CD7F32;
  background: linear-gradient(to bottom, color-mix(in srgb, #CD7F32 8%, var(--bg-surface)), var(--bg-surface));
  order: 3;
}
.podium-badge {
  display: inline-block;
  font-size: 0.75rem;
  font-weight: 800;
  padding: 4px 14px;
  border-radius: 999px;
  background: var(--bg-subtle);
  border: 1px solid var(--border);
  margin-bottom: 14px;
}
.podium-gold .podium-badge { background: #FFF5D6; color: #855A00; border-color: #F0D070; }
:root[data-theme="dark"] .podium-gold .podium-badge { background: #3B2C08; color: #F0D070; border-color: #6E5110; }

.podium-avatar-wrap {
  width: 68px;
  height: 68px;
  border-radius: 50%;
  background: var(--bg-surface);
  border: 2px solid var(--border);
  display: flex;
  align-items: center;
  justify-content: center;
  margin-bottom: 12px;
  overflow: hidden;
  padding: 6px;
  box-shadow: var(--shadow-xs);
}
.podium-gold .podium-avatar-wrap {
  width: 80px;
  height: 80px;
  border-color: #F59E0B;
  box-shadow: 0 0 20px rgba(245, 158, 11, 0.35);
}
.podium-logo { width: 100%; height: 100%; object-fit: contain; }
.podium-sigla { font-size: 1.1875rem; font-weight: 800; letter-spacing: -0.01em; margin-bottom: 2px; }
.podium-nome { font-size: 0.75rem; color: var(--ink-muted); margin-bottom: 16px; max-width: 210px; line-height: 1.35; height: 32px; overflow: hidden; }
.podium-stat-pill {
  background: var(--bg-subtle);
  border: 1px solid var(--border);
  border-radius: 10px;
  padding: 10px 16px;
  width: 100%;
  display: flex;
  justify-content: space-between;
  align-items: center;
  margin-bottom: 10px;
}
.podium-stat-pill .stat-l { font-size: 0.6875rem; text-transform: uppercase; color: var(--ink-muted); font-weight: 700; }
.podium-stat-pill .stat-v { font-size: 1.125rem; font-weight: 800; color: var(--success-strong); }
.podium-substat { font-size: 0.75rem; color: var(--ink-muted); margin-bottom: 16px; }
.podium-btn {
  background: var(--bg-subtle);
  border: 1px solid var(--border);
  border-radius: 8px;
  padding: 8px 14px;
  font-family: var(--sans);
  font-size: 0.75rem;
  font-weight: 700;
  color: var(--primary);
  cursor: pointer;
  transition: transform .2s var(--ease-out-expo), background-color .2s var(--ease-out-expo);
  width: 100%;
}
.podium-btn:hover { background: var(--primary); color: #FFFFFF; border-color: var(--primary); }

/* Tabela Comparativa */
.tbl-om-cell { display: flex; align-items: center; gap: 10px; }
.tbl-om-logo { width: 28px; height: 28px; object-fit: contain; flex: none; }
.tbl-om-sub { font-size: 0.75rem; color: var(--ink-muted); font-weight: 400; display: block; }
.tbl-pct-cell { display: flex; align-items: center; gap: 8px; justify-content: flex-end; }
.mini-track { width: 64px; height: 6px; background: var(--track); border-radius: 3px; overflow: hidden; }
.mini-fill { height: 100%; border-radius: 3px; }
.tbl-action-btn {
  background: var(--bg-subtle);
  border: 1px solid var(--border);
  border-radius: 6px;
  padding: 5px 10px;
  font-size: 0.75rem;
  font-weight: 700;
  color: var(--primary);
  cursor: pointer;
}
.tbl-action-btn:hover { background: var(--primary); color: #FFFFFF; }

/* SVG Classes — Padrão Tufte & Data-to-Ink Ratio */
.svg { width: 100%; height: auto; display: block; shape-rendering: geometricPrecision; text-rendering: optimizeLegibility; }
.s-lbl { font-size: 11px; font-weight: 700; letter-spacing: 0.06em; fill: var(--ink-muted); text-transform: uppercase; }
.s-seg { font-size: 11px; fill: var(--warning-ink); font-weight: 600; font-family: var(--mono); font-variant-numeric: tabular-nums; }
.s-seg-ok { fill: var(--success-strong); }
.s-brk { stroke: var(--border-strong); stroke-width: 1; }
.s-cat { font-size: 12px; fill: var(--ink-muted); }
.s-cat-ok { fill: var(--success-strong); font-weight: 600; }
.s-val { font-size: 13px; font-weight: 700; font-family: var(--mono); font-variant-numeric: tabular-nums; }
.s-on { fill: #FFFFFF; }
.s-ok { fill: var(--success-strong); }
.s-warn { fill: var(--warning-ink); }
.s-on2 { fill: var(--ink); }
.s-num { font-size: 11px; font-weight: 600; font-family: var(--mono); font-variant-numeric: tabular-nums; }
.s-neg { fill: var(--danger); }
.s-conn { stroke: var(--border-strong); stroke-width: 1; stroke-dasharray: 4 3; }
.s-zero { stroke: var(--chart-zero, var(--border-strong)); stroke-width: 1.5; }
.s-grid { stroke: var(--chart-grid, var(--border)); stroke-width: 1; }
.s-ax { font-size: 11px; fill: var(--ink-muted); font-family: var(--mono); font-variant-numeric: tabular-nums; }
.s-line { fill: none; stroke: var(--success); stroke-width: 2.5; stroke-linecap: round; stroke-linejoin: round; }
.s-area { fill: var(--success); opacity: .12; }
.s-dot { fill: var(--success); }
.s-conv { font-size: 10.5px; fill: var(--ink-muted); font-family: var(--mono); font-variant-numeric: tabular-nums; }

/* Modal Drill-Down (Física Spring + Backdrop Blur) */
.modal {
  position: fixed;
  inset: 0;
  z-index: 9999;
  background: rgba(3, 7, 18, 0.78);
  backdrop-filter: blur(14px);
  -webkit-backdrop-filter: blur(14px);
  display: none;
  align-items: center;
  justify-content: center;
  padding: 20px;
  overflow-y: auto;
}
.modal.open { display: flex; }
.modal-panel {
  position: relative;
  background: var(--bg-surface);
  border: 1px solid var(--border-strong);
  border-radius: 20px;
  box-shadow: 0 30px 70px -15px rgba(0, 0, 0, 0.7), 0 0 0 1px rgba(255, 255, 255, 0.08);
  max-width: min(96vw, 1140px);
  width: 100%;
  max-height: calc(100vh - 40px);
  max-height: calc(100dvh - 40px);
  margin: auto;
  display: flex;
  flex-direction: column;
  min-height: 0;
  overflow: hidden;
  animation: modalPopIn .24s cubic-bezier(0.16, 1, 0.3, 1);
}
@keyframes modalPopIn {
  from { opacity: 0; transform: scale(0.96) translateY(12px); }
  to   { opacity: 1; transform: scale(1) translateY(0); }
}
.modal-x {
  position: absolute;
  top: 16px;
  right: 18px;
  width: 36px;
  height: 36px;
  border: 1px solid var(--border);
  background: var(--bg-subtle);
  border-radius: 10px;
  color: var(--ink-muted);
  cursor: pointer;
  font-size: 15px;
  line-height: 1;
  display: grid;
  place-items: center;
  transition: all .2s ease;
  z-index: 20;
}
.modal-x:hover {
  background: var(--danger-bg);
  color: var(--danger);
  border-color: var(--danger-border);
  transform: scale(1.08);
}
#modal-body {
  overflow-y: auto;
  overscroll-behavior: contain;
  min-height: 0;
  padding: 0;
}
#modal-body h3 { font-size: 1.25rem; font-weight: 700; margin-bottom: 4px; padding-right: 44px; }
.m-sub { font-size: 0.8125rem; color: var(--ink-muted); margin-bottom: 16px; }
.m-ficha {
  display: flex;
  flex-wrap: wrap;
  gap: 10px 20px;
  margin: 4px 0 16px;
  padding: 14px 16px;
  background: var(--bg-subtle);
  border: 1px solid var(--border);
  border-radius: 12px;
}
.m-ficha span { display: flex; flex-direction: column; gap: 2px; font-size: 0.6875rem; text-transform: uppercase; letter-spacing: 0.05em; color: var(--ink-muted); min-width: 120px; }
.m-ficha span.wide { flex-basis: 100%; }
.m-ficha b { font-size: 0.875rem; font-weight: 600; color: var(--ink); text-transform: none; }
.m-kpis { display: flex; gap: 10px; flex-wrap: wrap; margin-bottom: 16px; }
.m-kpis span {
  flex: 1;
  min-width: 120px;
  display: flex;
  flex-direction: column;
  gap: 2px;
  font-size: 0.6875rem;
  color: var(--ink-muted);
  text-transform: uppercase;
  letter-spacing: 0.04em;
  background: var(--bg-subtle);
  border: 1px solid var(--border);
  border-radius: 10px;
  padding: 10px 12px;
}
.m-kpis b { font-size: 1.125rem; font-weight: 700; color: var(--ink); font-family: var(--mono); }
.m-kpis .ok b { color: var(--success-strong); }
.m-kpis .ok { border-left: 3px solid var(--success); }
.m-formula { font-size: 0.75rem; color: var(--ink-muted); margin: -8px 0 16px; font-style: italic; }
.m-ncs-h { font-size: 0.75rem; font-weight: 700; text-transform: uppercase; letter-spacing: 0.08em; color: var(--ink-muted); margin-bottom: 10px; }
.m-ncs { display: flex; flex-direction: column; gap: 10px; max-height: 46vh; overflow-y: auto; }
.m-nc { border: 1px solid var(--border); border-radius: 12px; padding: 12px 14px; background: var(--bg-surface); }
.m-nc-h { display: flex; justify-content: space-between; align-items: baseline; gap: 12px; }
.m-nc-num { font-weight: 700; font-size: 0.875rem; font-family: var(--mono); }
.m-nc-val { font-weight: 700; font-size: 0.875rem; color: var(--success-strong); white-space: nowrap; font-family: var(--mono); }
.m-nc-val.neg { color: var(--danger); }
.m-nc-op { font-size: 0.6875rem; text-transform: uppercase; letter-spacing: 0.04em; color: var(--ink-muted); margin-top: 4px; }
.m-nc-desc { font-size: 0.8125rem; color: var(--ink); margin-top: 6px; line-height: 1.55; white-space: pre-wrap; word-break: break-word; }

/* Toast Feedback */
.toast {
  position: fixed;
  bottom: 28px;
  right: 28px;
  background: var(--neutral-900);
  color: #FFFFFF;
  padding: 14px 22px;
  border-radius: 12px;
  box-shadow: var(--shadow-lg);
  font-size: 0.875rem;
  font-weight: 600;
  display: flex;
  align-items: center;
  gap: 12px;
  z-index: 9999;
  opacity: 0;
  transform: translateY(16px);
  transition: opacity .25s var(--ease-out-expo), transform .25s var(--ease-spring);
  pointer-events: none;
  border: 1px solid rgba(255, 255, 255, 0.15);
}
:root[data-theme="dark"] .toast { background: var(--bg-elevated); color: var(--ink); border-color: var(--border-strong); }
.toast.show { opacity: 1; transform: translateY(0); }
.toast-ic { font-size: 1.125rem; }

/* Banner de Alerta */
.banner {
  background: var(--danger-bg);
  border: 1px solid var(--danger-border);
  border-radius: 12px;
  padding: 14px 18px;
  margin-top: 20px;
  font-size: 0.8125rem;
  color: var(--danger);
}
.banner ul { margin: 6px 0 0 20px; }

/* Rodapé */
.rodape {
  max-width: min(98vw, 1860px);
  margin: 48px auto 0;
  padding: 24px;
  border-top: 1px solid var(--border);
  color: var(--ink-muted);
  font-size: 0.75rem;
  line-height: 1.7;
}
.rodape b { color: var(--ink); }
.rodape-brand { color: var(--gold-dark); font-weight: 700; font-size: 0.8125rem; letter-spacing: 0.02em; margin-bottom: 8px; }

/* Acessibilidade & Estados de Foco */
:focus-visible { outline: 2px solid var(--border-focus); outline-offset: 2px; border-radius: 6px; }
@media (prefers-reduced-motion: reduce) {
  *, *::before, *::after { transition: none !important; animation: none !important; }
}

/* Responsividade Mobile-First */
@media (max-width: 1023px) {
  .grid2 { grid-template-columns: 1fr; }
  .hero { grid-template-columns: 1fr; }
  .podium-wrap { grid-template-columns: 1fr; gap: 14px; }
  .podium-gold { order: 1; margin-bottom: 0; padding-top: 24px; }
  .podium-silver { order: 2; }
  .podium-bronze { order: 3; }
  .kpis { grid-template-columns: repeat(2, 1fr); }
}

@media (max-width: 640px) {
  body {
    padding-bottom: env(safe-area-inset-bottom, 0px);
  }
  .wrap {
    padding-left: max(14px, env(safe-area-inset-left, 14px));
    padding-right: max(14px, env(safe-area-inset-right, 14px));
    padding-bottom: max(48px, env(safe-area-inset-bottom, 48px));
  }
  .topbar {
    padding: 12px max(14px, env(safe-area-inset-left, 14px));
    flex-direction: column;
    align-items: stretch;
    gap: 12px;
  }
  .topbar .brand {
    gap: 10px;
  }
  .topbar .brand .brasao {
    width: 40px;
    height: 40px;
  }
  .topbar-r {
    display: flex;
    justify-content: space-between;
    align-items: center;
    width: 100%;
  }
  .selo-wrap {
    flex-direction: column;
    align-items: flex-start;
    gap: 2px;
  }
  h1 { font-size: 1.25rem; }
  .subtitle { display: none; }
  .hero-num { font-size: 2.2rem; }
  .kpis { grid-template-columns: 1fr; gap: 10px; }
  .kpi { padding: 12px 14px; }
  .kpi-v { font-size: 1.25rem; }

  /* Prevenção estrita de zoom indesejado no iOS Safari */
  input, select, .flt, .hist-select {
    font-size: 16px !important;
    min-height: 44px;
  }
  .tbl-filtros {
    padding: 8px 10px;
    gap: 6px;
  }
  .flt {
    width: 100%;
    max-width: none;
  }
  .flt-limpa {
    min-height: 44px;
    width: 100%;
    text-align: center;
  }

  /* Tabela sticky com elevação suave */
  .det th:first-child {
    position: sticky;
    left: 0;
    top: 0;
    z-index: 15;
    background: var(--bg-subtle);
    box-shadow: 2px 0 4px rgba(0, 0, 0, 0.08);
  }
  .det td:first-child, .det td.mono2 {
    position: sticky;
    left: 0;
    z-index: 4;
    background: var(--bg-surface);
    box-shadow: 2px 0 4px rgba(0, 0, 0, 0.08);
  }

  /* Modal em telas pequenas */
  .modal {
    padding: 8px;
  }
  .modal-panel {
    border-radius: 14px;
    max-height: calc(100dvh - 16px);
  }
  .modal-x {
    width: 44px;
    height: 44px;
    top: 10px;
    right: 10px;
  }
  .hist-header-card {
    padding: 16px 14px;
  }
  .hist-kpis {
    grid-template-columns: 1fr;
    gap: 10px;
  }
  .m-fin-grid, .m-class-grid {
    grid-template-columns: 1fr;
  }
}

/* ==========================================================================
   ESTILOS PARA A ABA: HISTÓRICO DE NOTAS DE CRÉDITO E MODAL EXPANDIDO
   ========================================================================== */
.omds-hist {
  background: var(--bg-subtle);
  border-color: var(--primary-600);
}
.omds-hist.on {
  background: linear-gradient(135deg, #1C4A73 0%, #2563EB 100%);
  color: #fff;
  border-color: #2563EB;
}
.omds-hist.on span { color: #fff; }
.hist-icon { font-size: 1.25rem; }

.hist-header-card {
  margin-top: 24px;
  padding: 26px 30px;
  background: var(--bg-surface);
  border: 1px solid var(--border);
  border-top: 5px solid var(--primary-600);
  border-radius: 16px;
  box-shadow: var(--shadow-md);
}

.hist-kpis {
  display: grid;
  grid-template-columns: repeat(auto-fit, minmax(240px, 1fr));
  gap: 16px;
  margin-top: 22px;
}
.hist-kpi {
  background: var(--bg-surface);
  border: 1px solid var(--border);
  border-radius: 14px;
  padding: 18px 20px;
  box-shadow: var(--shadow-sm);
  transition: transform .2s ease, box-shadow .2s ease;
  display: flex;
  flex-direction: column;
  gap: 6px;
  border-left: 4px solid var(--primary-600);
}
.hist-kpi:hover {
  transform: translateY(-2px);
  box-shadow: var(--shadow-md);
}
.hist-kpi.kpi-total { border-left-color: #6366F1; }
.hist-kpi.kpi-prov  { border-left-color: #2563EB; }
.hist-kpi.kpi-emp   { border-left-color: #D97706; }
.hist-kpi.kpi-saldo { border-left-color: #059669; }
.hist-kpi-lbl { font-size: 0.75rem; font-weight: 700; text-transform: uppercase; letter-spacing: .05em; color: var(--ink-muted); }
.hist-kpi-val { font-size: 1.625rem; font-weight: 800; color: var(--ink); font-family: var(--serif); line-height: 1.2; }
.hist-kpi-sub { font-size: 0.8125rem; color: var(--ink-muted); display: flex; align-items: center; gap: 6px; }
.kpi-dot { width: 8px; height: 8px; border-radius: 50%; display: inline-block; }
.dot-indigo { background: #6366F1; }
.dot-blue   { background: #2563EB; }
.dot-amber  { background: #D97706; }
.dot-green  { background: #059669; }

.hist-filters-card {
  margin-top: 14px;
  margin-bottom: 20px;
  background: var(--bg-surface);
  border: 1px solid var(--border);
  border-radius: 14px;
  padding: 20px;
  box-shadow: var(--shadow-sm);
}
.hist-filters-grid {
  display: grid;
  grid-template-columns: repeat(auto-fit, minmax(180px, 1fr));
  gap: 14px;
  align-items: end;
}
.hist-filter-group { display: flex; flex-direction: column; gap: 6px; }
.hist-filter-group label { font-size: 0.75rem; font-weight: 700; text-transform: uppercase; letter-spacing: .05em; color: var(--ink-muted); }
.hist-select, .hist-input {
  padding: 9px 12px;
  border-radius: 8px;
  border: 1px solid var(--border-strong);
  background: var(--bg);
  color: var(--ink);
  font-family: var(--sans);
  font-size: 0.875rem;
  width: 100%;
  transition: border-color .15s ease, box-shadow .15s ease;
}
.hist-select:focus, .hist-input:focus {
  outline: none;
  border-color: var(--border-focus);
  box-shadow: 0 0 0 3px rgba(37,99,235,0.15);
}
.hist-toolbar-actions {
  display: flex;
  gap: 10px;
  flex-wrap: wrap;
  align-items: center;
  margin-top: 16px;
  padding-top: 16px;
  border-top: 1px solid var(--border);
  justify-content: space-between;
}
.hist-actions-l { display: flex; align-items: center; gap: 12px; flex-wrap: wrap; }
.hist-actions-r { display: flex; align-items: center; gap: 10px; }
.btn-clear-flt {
  background: var(--bg-subtle);
  border: 1px solid var(--border-strong);
  color: var(--ink-muted);
  border-radius: 8px;
  padding: 7px 14px;
  font-size: 0.8125rem;
  font-weight: 600;
  cursor: pointer;
  transition: all .15s ease;
}
.btn-clear-flt:hover {
  background: var(--bg-surface);
  color: var(--danger);
  border-color: var(--danger-border);
}
.hist-count-badge { font-size: 0.8125rem; font-weight: 600; color: var(--ink-muted); }

/* Tabela e Badges */
.det-hist .nc-tag { color: var(--primary-600); font-family: var(--mono); letter-spacing: 0.02em; }
.ug-pill {
  display: inline-block;
  padding: 1px 6px;
  border-radius: 4px;
  font-family: var(--mono);
  font-size: 0.75rem;
  font-weight: 600;
  margin-right: 4px;
}
.ug-pill.emit { background: var(--bg-subtle); border: 1px solid var(--border); color: var(--ink); }
.ug-pill.fav  { background: var(--primary-50); border: 1px solid rgba(37,99,235,0.2); color: var(--primary-600); }

.pill-status {
  display: inline-flex;
  align-items: center;
  gap: 5px;
  padding: 3px 10px;
  border-radius: 999px;
  font-size: 0.75rem;
  font-weight: 700;
  white-space: nowrap;
}
.status-disp    { background: #ECFDF5; color: #065F46; border: 1px solid #A7F3D0; }
.status-parcial { background: #FFFBEB; color: #92400E; border: 1px solid #FDE68A; }
.status-exec    { background: #F1F5F9; color: #475569; border: 1px solid #CBD5E1; }
.status-canc    { background: #FEF2F2; color: #991B1B; border: 1px solid #FECACA; }
.status-zerada  { background: #F8FAFC; color: #64748B; border: 1px solid #E2E8F0; }

:root[data-theme="dark"] .status-disp    { background: #064E3B; color: #A7F3D0; border-color: #047857; }
:root[data-theme="dark"] .status-parcial { background: #78350F; color: #FDE68A; border-color: #B45309; }
:root[data-theme="dark"] .status-exec    { background: #1E293B; color: #94A3B8; border-color: #334155; }
:root[data-theme="dark"] .status-canc    { background: #7F1D1D; color: #FECACA; border-color: #B91C1C; }
:root[data-theme="dark"] .status-zerada  { background: #0F172A; color: #64748B; border-color: #1E293B; }

/* Paginação */
.hist-pagination {
  display: flex;
  justify-content: space-between;
  align-items: center;
  padding: 14px 18px;
  background: var(--bg-surface);
  border: 1px solid var(--border);
  border-top: none;
  border-radius: 0 0 14px 14px;
  flex-wrap: wrap;
  gap: 10px;
}
.pag-info { font-size: 0.8125rem; color: var(--ink-muted); }
.pag-btns { display: flex; gap: 8px; }
.btn-pag {
  background: var(--bg-surface);
  border: 1px solid var(--border-strong);
  border-radius: 6px;
  padding: 6px 14px;
  font-size: 0.8125rem;
  font-weight: 600;
  cursor: pointer;
  color: var(--ink);
  transition: all .15s ease;
}
.btn-pag:hover:not(:disabled) {
  background: var(--primary-50);
  border-color: var(--primary-600);
  color: var(--primary-600);
}
.btn-pag:disabled {
  opacity: 0.45;
  cursor: not-allowed;
}

/* ==========================================================================
   EXECUTIVE MILITARY MODAL DESIGN (High-Fidelity FinTech & Defense Analytics)
   ========================================================================== */
.m-accent-bar {
  height: 5px;
  width: 100%;
  background: linear-gradient(90deg, #10B981 0%, #059669 35%, #2563EB 75%, #8B5CF6 100%);
}
.m-content-wrap {
  padding: 24px 28px 28px 28px;
}
.m-header-v2 {
  margin-bottom: 20px;
  padding-bottom: 18px;
  border-bottom: 1px solid var(--border);
}
.m-header-meta-row {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 12px;
  margin-bottom: 10px;
  flex-wrap: wrap;
}
.m-badge-op {
  display: inline-flex;
  align-items: center;
  gap: 6px;
  padding: 4px 10px;
  border-radius: 999px;
  font-size: 0.6875rem;
  font-weight: 800;
  letter-spacing: 0.08em;
  text-transform: uppercase;
  background: rgba(16, 185, 129, 0.12);
  color: #34D399;
  border: 1px solid rgba(16, 185, 129, 0.3);
}
.m-badge-status-lg {
  display: inline-flex;
  align-items: center;
  gap: 6px;
  padding: 5px 12px;
  border-radius: 999px;
  font-size: 0.75rem;
  font-weight: 700;
}
.m-badge-status-lg.status-ok {
  background: rgba(16, 185, 129, 0.15);
  color: #34D399;
  border: 1px solid rgba(16, 185, 129, 0.35);
  box-shadow: 0 0 12px rgba(16, 185, 129, 0.2);
}
.m-badge-status-lg.status-warn {
  background: rgba(245, 158, 11, 0.15);
  color: #FBBF24;
  border: 1px solid rgba(245, 158, 11, 0.35);
}
.m-badge-status-lg.status-info {
  background: rgba(59, 130, 246, 0.15);
  color: #93C5FD;
  border: 1px solid rgba(59, 130, 246, 0.35);
}
.m-title-row {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 16px;
  flex-wrap: wrap;
}
.m-nc-code-block h3 {
  font-family: 'JetBrains Mono', monospace;
  font-size: 1.35rem;
  font-weight: 800;
  letter-spacing: -0.02em;
  color: var(--ink);
  margin: 0;
  word-break: break-all;
}
.m-sub-meta {
  display: flex;
  align-items: center;
  gap: 8px;
  margin-top: 8px;
  flex-wrap: wrap;
}
.m-meta-chip {
  display: inline-flex;
  align-items: center;
  gap: 5px;
  padding: 3px 9px;
  border-radius: 6px;
  background: var(--bg-subtle);
  border: 1px solid var(--border);
  font-size: 0.75rem;
  color: var(--ink-muted);
  font-weight: 600;
}
.m-fin-section {
  margin-bottom: 22px;
}
.m-fin-grid {
  display: grid;
  grid-template-columns: repeat(auto-fit, minmax(175px, 1fr));
  gap: 12px;
  margin-bottom: 12px;
}
.m-fin-card {
  background: var(--bg-subtle);
  border: 1px solid var(--border);
  border-radius: 12px;
  padding: 14px 16px;
  display: flex;
  flex-direction: column;
  gap: 4px;
  position: relative;
  transition: transform .15s ease, border-color .15s ease;
}
.m-fin-card:hover {
  transform: translateY(-2px);
  border-color: var(--border-strong);
}
.m-fin-card.hero-saldo {
  background: linear-gradient(135deg, rgba(16, 185, 129, 0.14) 0%, rgba(5, 150, 105, 0.05) 100%);
  border: 1.5px solid rgba(16, 185, 129, 0.45);
  box-shadow: 0 4px 20px rgba(16, 185, 129, 0.15);
}
.m-fin-label {
  font-size: 0.6875rem;
  font-weight: 800;
  text-transform: uppercase;
  letter-spacing: 0.06em;
  color: var(--ink-muted);
}
.m-fin-val {
  font-family: 'Inter', sans-serif;
  font-size: 1.15rem;
  font-weight: 700;
  color: var(--ink);
  font-variant-numeric: tabular-nums;
}
.m-fin-val.col-prov { color: var(--primary-600); }
.m-fin-val.col-emp  { color: var(--warning-ink); }
.m-fin-val-hero {
  font-family: 'Newsreader', Georgia, serif;
  font-size: 1.45rem;
  font-weight: 800;
  color: #34D399;
  font-variant-numeric: tabular-nums;
}
.m-fin-sub {
  font-size: 0.725rem;
  color: var(--ink-muted);
}
.m-fin-tag-hero {
  display: inline-flex;
  align-items: center;
  font-size: 0.725rem;
  font-weight: 700;
  color: #34D399;
}
.m-pipeline-card {
  background: var(--bg-subtle);
  border: 1px solid var(--border);
  border-radius: 12px;
  padding: 14px 18px;
}
.m-pipeline-header {
  font-size: 0.75rem;
  font-weight: 700;
  text-transform: uppercase;
  letter-spacing: 0.06em;
  color: var(--ink-muted);
  margin-bottom: 12px;
}
.m-stages-grid {
  display: grid;
  grid-template-columns: repeat(auto-fit, minmax(200px, 1fr));
  gap: 16px;
}
.m-stage-item {
  display: flex;
  flex-direction: column;
  gap: 5px;
}
.m-stage-header {
  display: flex;
  justify-content: space-between;
  align-items: center;
  font-size: 0.75rem;
  color: var(--ink-muted);
}
.m-stage-header b {
  color: var(--ink);
  font-weight: 700;
  font-variant-numeric: tabular-nums;
}
.m-progress-track {
  height: 7px;
  background: var(--track);
  border-radius: 999px;
  overflow: hidden;
}
.m-progress-bar {
  height: 100%;
  border-radius: 999px;
  transition: width .3s ease;
}
.m-progress-bar.bar-emp { background: linear-gradient(90deg, #F59E0B, #FBBF24); }
.m-progress-bar.bar-liq { background: linear-gradient(90deg, #3B82F6, #60A5FA); }
.m-progress-bar.bar-pag { background: linear-gradient(90deg, #10B981, #34D399); }
.m-stage-sub {
  font-size: 0.7rem;
  color: var(--ink-soft);
  font-variant-numeric: tabular-nums;
}
.m-route-grid {
  display: grid;
  grid-template-columns: 1fr 40px 1fr;
  align-items: center;
  gap: 12px;
  margin-bottom: 20px;
}
@media (max-width: 680px) {
  .m-route-grid { grid-template-columns: 1fr; }
  .m-route-arrow { transform: rotate(90deg); margin: 6px auto; }
}
.m-route-card {
  background: var(--bg-subtle);
  border: 1px solid var(--border);
  border-radius: 12px;
  padding: 14px 16px;
  display: flex;
  flex-direction: column;
  gap: 4px;
}
.m-route-badge {
  font-size: 0.6875rem;
  font-weight: 800;
  text-transform: uppercase;
  letter-spacing: 0.06em;
  color: var(--ink-muted);
  margin-bottom: 2px;
}
.m-route-title {
  font-size: 0.875rem;
  font-weight: 700;
  color: var(--ink);
  display: flex;
  align-items: center;
  gap: 8px;
  flex-wrap: wrap;
}
.m-route-desc {
  font-size: 0.75rem;
  color: var(--ink-muted);
}
.m-route-arrow {
  display: flex;
  align-items: center;
  justify-content: center;
  color: var(--primary-600);
  font-size: 1.25rem;
  font-weight: 700;
}
.m-class-grid {
  display: grid;
  grid-template-columns: repeat(auto-fit, minmax(180px, 1fr));
  gap: 12px;
  margin-bottom: 20px;
}
.m-class-card {
  background: var(--bg-subtle);
  border: 1px solid var(--border);
  border-radius: 12px;
  padding: 12px 14px;
  display: flex;
  flex-direction: column;
  gap: 4px;
}
.m-class-label {
  font-size: 0.6875rem;
  font-weight: 800;
  text-transform: uppercase;
  letter-spacing: 0.06em;
  color: var(--ink-muted);
}
.m-class-code {
  font-family: 'JetBrains Mono', monospace;
  font-size: 0.95rem;
  font-weight: 700;
  color: var(--ink);
}
.m-class-desc {
  font-size: 0.75rem;
  color: var(--ink-muted);
  line-height: 1.35;
}
.m-justif-card {
  background: var(--bg-subtle);
  border: 1px solid var(--border);
  border-left: 4px solid var(--success-main);
  border-radius: 12px;
  padding: 16px 18px;
  margin-bottom: 22px;
}
.m-justif-header {
  display: flex;
  align-items: center;
  justify-content: space-between;
  margin-bottom: 8px;
}
.m-justif-title {
  font-size: 0.75rem;
  font-weight: 800;
  text-transform: uppercase;
  letter-spacing: 0.06em;
  color: var(--ink-muted);
}
.m-justif-body {
  font-size: 0.8125rem;
  line-height: 1.6;
  color: var(--ink);
  white-space: pre-wrap;
  word-break: break-word;
  max-height: 200px;
  overflow-y: auto;
  font-family: 'Inter', sans-serif;
}
.m-footer-actions-v2 {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 12px;
  padding-top: 16px;
  border-top: 1px solid var(--border);
  flex-wrap: wrap;
}
.m-btn-pill {
  display: inline-flex;
  align-items: center;
  gap: 7px;
  padding: 9px 18px;
  border-radius: 10px;
  font-size: 0.8125rem;
  font-weight: 600;
  cursor: pointer;
  transition: all .2s ease;
  border: 1px solid var(--border-strong);
  background: var(--bg-surface);
  color: var(--ink);
}
.m-btn-pill:hover {
  background: var(--bg-subtle);
  border-color: var(--primary-600);
  transform: translateY(-1px);
}
.m-btn-pill.primary {
  background: var(--primary-600);
  color: #FFFFFF;
  border-color: var(--primary-600);
  box-shadow: 0 4px 12px rgba(37, 99, 235, 0.25);
}
.m-btn-pill.primary:hover {
  background: var(--primary-strong);
  box-shadow: 0 6px 16px rgba(37, 99, 235, 0.35);
}

.btn-copy-nc, .btn-goto-hist {
  padding: 8px 16px;
  border-radius: 8px;
  font-size: 0.8125rem;
  font-weight: 600;
  cursor: pointer;
  display: inline-flex;
  align-items: center;
  gap: 6px;
  border: 1px solid var(--border-strong);
  background: var(--bg-surface);
  color: var(--ink);
  transition: background .15s ease, border-color .15s ease;
}
.btn-copy-nc:hover, .btn-goto-hist:hover {
  background: var(--bg-subtle);
  border-color: var(--primary-600);
  color: var(--primary-600);
}
.btn-goto-hist {
  background: var(--primary-50);
  color: var(--primary-600);
  border-color: rgba(37,99,235,0.3);
}
mark.search-hl {
  background: rgba(245, 158, 11, 0.28);
  color: inherit;
  font-weight: 700;
  padding: 0 3px;
  border-radius: 4px;
  box-shadow: inset 0 -1px 0 rgba(217, 119, 6, 0.5);
}
.et-hist-bridge {
  margin: 8px 0 12px;
  padding: 12px 16px;
  border-radius: 10px;
  background: var(--bg-subtle);
  border: 1px solid var(--border-strong);
  border-left: 4px solid var(--primary-600);
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 12px;
  flex-wrap: wrap;
  font-size: 0.8125rem;
  color: var(--ink);
}
.et-hist-bridge-actions {
  display: flex;
  gap: 8px;
  flex-wrap: wrap;
}
.et-hist-bridge-btn {
  padding: 6px 12px;
  border-radius: 8px;
  font-size: 0.78rem;
  font-weight: 600;
  cursor: pointer;
  border: 1px solid var(--primary-600);
  background: var(--bg-surface);
  color: var(--primary-600);
  transition: all .15s ease;
}
.et-hist-bridge-btn:hover {
  background: var(--primary-600);
  color: #FFFFFF;
}
"""

JS = r"""
(function(){
  var s=localStorage.getItem('bcms-theme');
  if(s){ document.documentElement.setAttribute('data-theme',s); }
})();

/* ==========================================================================
   MOTOR DE BUSCA INTELIGENTE (Normalização NFD + Abreviações Militares/SIAFI
   + Busca Multi-Palavra + Snippet com Destaque Automático além de 118 chars)
   ========================================================================== */
var BCMS_SYNONYMS = {
  'aquisicao': ['aqs', 'aq', 'compra', 'fornecimento', 'obtencao'],
  'armario': ['armarios', 'armario', 'confeccao', 'fabricacao', 'marcenaria', 'madeira', 'compensado', 'insumos'],
  'confeccao': ['fabricacao', 'producao', 'armarios', 'insumos', 'montagem'],
  'blindado': ['bld', 'vbmtp', 'vbc', 'guarani', 'leopard', 'm113', 'motomecaniz', 'e5mbpdrdege'],
  'manutencao': ['mnt', 'manut', 'conservacao', 'reparo', 'recuperacao'],
  'viatura': ['vtr', 'vtne', 'vtp', 'vbr', 'veiculo', 'veiculos', 'viaturas', 'automovel', 'caminhao', 'marrua', 'hilux', 'ambulancia'],
  'veiculo': ['vtr', 'vtne', 'vtp', 'vbr', 'viatura', 'viaturas', 'veiculos', 'automovel', 'caminhao', 'marrua', 'hilux'],
  'servico': ['sv', 'serv', 'servicos', 'prestacao'],
  'transporte': ['trnp', 'transp', 'frete', 'locomocao', 'remocao', 'deslocamento', ' bagagem'],
  'passagem': ['psg', 'passagens', 'bilhete', 'aerea', 'rodoviaria'],
  'diaria': ['di', 'diarias', 'deslocamento'],
  'suprimento': ['sup', 'supr', 'abastecimento'],
  'equipamento': ['eqp', 'equip', 'equipamentos', 'permanente', 'material'],
  'alimentacao': ['almt', 'alim', 'rancho', 'qr', 'qs', 'etapa', 'generos', 'viveres'],
  'combustivel': ['comb', 'lubrificante', 'oleo', 'diesel', 'gasolina'],
  'embarcacao': ['emb', 'fluvial', 'lancha', 'barco', 'empurrador', 'balsa', 'popa'],
  'blindado': ['bld', 'vbmtp', 'vbc', 'guarani', 'leopard', 'm113'],
  'armamento': ['armt', 'municao', 'mun', 'fuzil', 'pistola', 'tiro'],
  'pagamento': ['pgto', 'pg', 'pag', 'quitacao', 'liquidacao'],
  'recolhimento': ['rclh', 'devolucao', 'anulacao', 'cancelamento', 'estorno'],
  'indenizacao': ['ind', 'indeniz', 'restituicao', 'ressarcimento'],
  'obra': ['obras', 'instalacoes', 'reforma', 'adequacao', 'engenharia', 'pavilhao', 'telhado'],
  'hospitalar': ['hosp', 'medico', 'odontologico', 'laboratorial', 'oncologico', 'farmaceutico', 'saude', 'hmab', 'hce'],
  'eletrica': ['eletrico', 'energia', 'gerador', 'transformador', 'subestacao', 'iluminacao', 'climatizacao', 'condicionado'],
  'agua': ['esgoto', 'saneamento', 'cedae', 'aegea', 'aguas']
};

function bcmsNormText(s){
  if(!s) return '';
  var str = String(s);
  if(typeof str.normalize === 'function'){
    str = str.normalize('NFD').replace(/[\u0300-\u036f]/g, '');
  }
  return str.toLowerCase()
    .replace(/[º°ª]/g, ' ')
    .replace(/[,.;:()\[\]\/\\\-_'"“”‘’]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

function bcmsExpandToken(tk){
  var alts = [tk];
  if(!tk || tk.length < 2) return alts;
  // Se digitou "nc401667", adiciona também "401667"
  var mNc = tk.match(/^nc(\d{3,})$/);
  if(mNc) alts.push(mNc[1]);
  for(var key in BCMS_SYNONYMS){
    if(!Object.prototype.hasOwnProperty.call(BCMS_SYNONYMS, key)) continue;
    var syns = BCMS_SYNONYMS[key];
    var hitKey = (key === tk) || (tk.length >= 4 && key.indexOf(tk) === 0);
    var hitSyn = false;
    for(var i = 0; i < syns.length; i++){
      if(syns[i] === tk){ hitSyn = true; break; }
    }
    if(hitKey || hitSyn){
      if(alts.indexOf(key) === -1) alts.push(key);
      for(var j = 0; j < syns.length; j++){
        if(alts.indexOf(syns[j]) === -1) alts.push(syns[j]);
      }
    }
  }
  return alts;
}

function bcmsTokenMatchesHaystack(hayNorm, hayWords, tk){
  if(!tk) return true;
  if(tk === 'nc' && hayNorm.indexOf('nc') !== -1) return true;
  var alts = bcmsExpandToken(tk);
  for(var i = 0; i < alts.length; i++){
    var alt = alts[i].trim();
    if(!alt) continue;
    if(alt.length <= 3 && alt !== tk){
      // Abreviações curtas expandidas (ex: sv, di, aq, pg, qr, vtr) exigem palavra inteira
      if(hayWords.indexOf(alt) !== -1) return true;
    } else {
      if(hayNorm.indexOf(alt) !== -1) return true;
    }
  }
  return false;
}

function bcmsMatchQuery(haystackRaw, queryRaw){
  if(!queryRaw) return true;
  var qNorm = bcmsNormText(queryRaw);
  if(!qNorm) return true;
  var hayNorm = bcmsNormText(haystackRaw);
  if(!hayNorm) return false;
  if(hayNorm.indexOf(qNorm) !== -1) return true;
  var tokens = qNorm.split(' ');
  var hayWords = hayNorm.split(' ');
  for(var i = 0; i < tokens.length; i++){
    if(!bcmsTokenMatchesHaystack(hayNorm, hayWords, tokens[i])) return false;
  }
  return true;
}

function bcmsFoldChar(ch){
  if(typeof ch.normalize === 'function'){
    return ch.normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase();
  }
  return ch.toLowerCase();
}

function bcmsSmartSnippet(fullDesc, queryRaw, maxLen, seloHtml){
  var prefix = seloHtml || '';
  var raw = String(fullDesc || '');
  var limit = maxLen || 118;
  if(!queryRaw || !queryRaw.trim()){
    var base = raw.length > limit ? (raw.substring(0, limit) + '…') : raw;
    return prefix + bcmsEsc(base);
  }
  var qNorm = bcmsNormText(queryRaw);
  if(!qNorm){
    var base2 = raw.length > limit ? (raw.substring(0, limit) + '…') : raw;
    return prefix + bcmsEsc(base2);
  }

  // Constrói string normalizada char-a-char alinhada aos índices de `raw`
  var folded = '';
  for(var c = 0; c < raw.length; c++){
    var fc = bcmsFoldChar(raw.charAt(c));
    folded += (fc.length === 1 ? fc : ' ');
  }

  var tokens = qNorm.split(' ').filter(function(t){ return t && t !== 'nc'; });
  var terms = [];
  for(var t = 0; t < tokens.length; t++){
    var exp = bcmsExpandToken(tokens[t]);
    for(var e = 0; e < exp.length; e++){
      var term = exp[e].trim();
      if(term && term.length >= 2 && terms.indexOf(term) === -1){
        terms.push(term);
      }
    }
  }

  var firstHit = -1;
  var firstLen = 0;
  for(var k = 0; k < terms.length; k++){
    var tm = terms[k];
    var pos = folded.indexOf(tm);
    while(pos !== -1){
      var isShortSyn = (tm.length <= 3 && tokens.indexOf(tm) === -1);
      var boundaryOk = true;
      if(isShortSyn){
        var prevC = pos > 0 ? folded.charAt(pos - 1) : ' ';
        var nextC = (pos + tm.length < folded.length) ? folded.charAt(pos + tm.length) : ' ';
        if(/[a-z0-9]/.test(prevC) || /[a-z0-9]/.test(nextC)) boundaryOk = false;
      }
      if(boundaryOk){
        if(firstHit === -1 || pos < firstHit){
          firstHit = pos;
          firstLen = tm.length;
        }
        break;
      }
      pos = folded.indexOf(tm, pos + 1);
    }
  }

  var snippet = '';
  if(firstHit === -1 || firstHit + firstLen <= limit){
    snippet = raw.length > limit ? (raw.substring(0, limit) + '…') : raw;
  } else {
    // O termo pesquisado está APÓS o caractere 118! Mostra o início + janela centrada no termo encontrado
    var head = raw.substring(0, 34).trim();
    var winHalf = Math.floor((limit - 40) / 2);
    var wStart = Math.max(35, firstHit - winHalf);
    var wEnd = Math.min(raw.length, wStart + (limit - 38));
    snippet = head + ' … ' + raw.substring(wStart, wEnd) + (wEnd < raw.length ? '…' : '');
  }

  // Aplica highlight seguro nos termos encontrados dentro do snippet
  var snipFolded = '';
  for(var sc = 0; sc < snippet.length; sc++){
    var sfc = bcmsFoldChar(snippet.charAt(sc));
    snipFolded += (sfc.length === 1 ? sfc : ' ');
  }
  var mask = new Array(snippet.length);
  for(var m = 0; m < snippet.length; m++) mask[m] = false;
  for(var tkIdx = 0; tkIdx < terms.length; tkIdx++){
    var tm2 = terms[tkIdx];
    var p2 = snipFolded.indexOf(tm2);
    while(p2 !== -1){
      var shortSyn2 = (tm2.length <= 3 && tokens.indexOf(tm2) === -1);
      var bOk2 = true;
      if(shortSyn2){
        var pv = p2 > 0 ? snipFolded.charAt(p2 - 1) : ' ';
        var nx = (p2 + tm2.length < snipFolded.length) ? snipFolded.charAt(p2 + tm2.length) : ' ';
        if(/[a-z0-9]/.test(pv) || /[a-z0-9]/.test(nx)) bOk2 = false;
      }
      if(bOk2){
        for(var u = p2; u < p2 + tm2.length && u < mask.length; u++) mask[u] = true;
      }
      p2 = snipFolded.indexOf(tm2, p2 + 1);
    }
  }

  var out = '';
  var inMark = false;
  for(var idx = 0; idx < snippet.length; idx++){
    if(mask[idx] && !inMark){ out += '<mark class="search-hl">'; inMark = true; }
    else if(!mask[idx] && inMark){ out += '</mark>'; inMark = false; }
    out += bcmsEsc(snippet.charAt(idx));
  }
  if(inMark) out += '</mark>';
  return prefix + out;
}

function bcmsAbrirUHistComBusca(sfx, q){
  var sec = document.querySelector('.unidade[data-key="' + sfx + '"]');
  if(!sec) return;
  var btns = sec.querySelectorAll('.toptab');
  if(btns && btns.length >= 3){
    bcmsView(btns[2], 'historico');
  }
  var inp = document.getElementById('flt-uhist-busca-' + sfx);
  if(inp){
    inp.value = q || '';
    bcmsFiltraUHist(sfx);
  }
}

function bcmsAbrirHistGeralComBusca(q){
  trocaOMDSPorKey('HISTORICO');
  var elOm = document.getElementById('flt-hist-om');
  if(elOm) elOm.value = '';
  var inp = document.getElementById('flt-hist-busca');
  if(inp){
    inp.value = q || '';
    bcmsFiltraHistorico();
  }
}

function bcmsTheme(){
  var h=document.documentElement;
  var cur=h.getAttribute('data-theme');
  var dark=cur?cur==='dark':window.matchMedia('(prefers-color-scheme:dark)').matches;
  var next=dark?'light':'dark';
  h.setAttribute('data-theme',next);
  localStorage.setItem('bcms-theme',next);
  var btn=document.getElementById('themeBtn');
  if(btn) btn.setAttribute('aria-pressed',next==='dark');
}

function bcmsTab(btn,id){
  var list=btn.parentNode.querySelectorAll('.tab');
  list.forEach(function(b){b.classList.remove('on');b.setAttribute('aria-selected','false');b.tabIndex=-1;});
  btn.classList.add('on');btn.setAttribute('aria-selected','true');btn.tabIndex=0;
  (btn.closest('.unidade')||document).querySelectorAll('.tabpanel').forEach(function(p){p.style.display='none';});
  var target=document.getElementById(id);
  if(target) target.style.display='block';
}

function bcmsTabKey(e,btn){
  var t=Array.prototype.slice.call(btn.parentNode.querySelectorAll('.tab'));
  var i=t.indexOf(btn);
  if(e.key==='ArrowRight'){e.preventDefault();t[(i+1)%t.length].focus();t[(i+1)%t.length].click();}
  else if(e.key==='ArrowLeft'){e.preventDefault();t[(i-1+t.length)%t.length].focus();t[(i-1+t.length)%t.length].click();}
}

function bcmsView(btn,which){
  var m=btn.closest('.unidade')||document;
  btn.parentNode.querySelectorAll('.toptab').forEach(function(b){b.classList.remove('on');b.setAttribute('aria-selected','false');});
  btn.classList.add('on');btn.setAttribute('aria-selected','true');
  var vr=m.querySelector('.view-resumo');if(vr)vr.style.display=which==='resumo'?'':'none';
  var vc=m.querySelector('.view-completo');if(vc)vc.style.display=which==='completo'?'':'none';
  var vh=m.querySelector('.view-historico');if(vh)vh.style.display=which==='historico'?'':'none';
  if(which==='historico'){
    var sfx=m.getAttribute('data-key');
    if(sfx && typeof bcmsInitUHist === 'function'){
      bcmsInitUHist(sfx);
    }
  }
  window.scrollTo({top:0,behavior:'smooth'});
}

function trocaOMDS(btn){
  var key=btn.getAttribute('data-key');
  document.querySelectorAll('.omds-nav .omds').forEach(function(b){b.classList.remove('on');b.setAttribute('aria-current','false');});
  btn.classList.add('on');btn.setAttribute('aria-current','true');
  document.querySelectorAll('.unidade').forEach(function(s){s.style.display=(s.getAttribute('data-key')===key)?'':'none';});
  if(key==='HISTORICO'){
    document.documentElement.style.setProperty('--accent','#1C4A73');
    var em=document.getElementById('emblema');if(em){em.src='assets/logos/BAAPLOG.png';em.alt='Brasão Base de Apoio Logístico';}
    var t=document.getElementById('uTitulo');if(t)t.textContent='Histórico de Notas de Crédito — Exercício 2026';
    var n=document.getElementById('uNome');if(n)n.textContent='Base de Apoio Logístico do Exército — Registro Geral de NCs';
    var uu=document.getElementById('uUasg');if(uu)uu.textContent='Consolidado de todas as Notas de Crédito Emitidas e Recebidas no Exercício';
    try{document.title='Histórico de Notas de Crédito — Exercício 2026';}catch(e){}
    if(!HIST_INITIALIZED){
      bcmsInitHistorico();
    }
  } else if(key==='RANKING'){
    document.documentElement.style.setProperty('--accent','#D99B26');
    var em=document.getElementById('emblema');if(em){em.src='assets/logos/BAAPLOG.png';em.alt='Brasão Base de Apoio Logístico';}
    var t=document.getElementById('uTitulo');if(t)t.textContent='Crédito Disponível — Ranking & Comparativo OMDS';
    var n=document.getElementById('uNome');if(n)n.textContent='Base de Apoio Logístico do Exército';
    var uu=document.getElementById('uUasg');if(uu)uu.textContent='Consolidado das 6 Organizações Militares Diretamente Subordinadas';
    try{document.title='Crédito Disponível — Ranking & Comparativo OMDS';}catch(e){}
  } else if(key==='RASTREIO'){
    document.documentElement.style.setProperty('--accent','#059669');
    var em=document.getElementById('emblema');if(em){em.src='assets/logos/BAAPLOG.png';em.alt='Brasão Base de Apoio Logístico';}
    var t=document.getElementById('uTitulo');if(t)t.textContent='Controle Orçamentário: Crédito ➔ Empenho';
    var n=document.getElementById('uNome');if(n)n.textContent='Base de Apoio Logístico do Exército e OMDS · Execução e Fornecedores';
    var uu=document.getElementById('uUasg');if(uu)uu.textContent='Rastreabilidade Integral: Descentralizações, Empenhos Emitidos e Contratos';
    try{document.title='Crédito ➔ Empenho · Ba Ap Log Ex';}catch(e){}
    if(!RASTREIO_INITIALIZED){
      bcmsInitRastreio();
    }
  } else {
    var u=UNIDADES[key];if(!u)return;
    document.documentElement.style.setProperty('--accent',u.accent);
    var em=document.getElementById('emblema');if(em){em.src='assets/logos/'+u.logo;em.alt='Brasão '+u.sigla;}
    var t=document.getElementById('uTitulo');if(t)t.textContent='Crédito Disponível — '+u.sigla;
    var n=document.getElementById('uNome');if(n)n.textContent=u.nome;
    var uu=document.getElementById('uUasg');if(uu)uu.textContent='UASGs '+u.ogu+' (OGU) e '+u.fex+' (FEx)';
    try{document.title='Crédito Disponível — '+u.sigla;}catch(e){}
  }
  try{localStorage.setItem('bcms-omds',key);}catch(e){}
  window.scrollTo({top:0,behavior:'smooth'});
}

function trocaOMDSPorKey(key){
  var btn=document.querySelector('.omds-nav .omds[data-key="'+key+'"]');
  if(btn){btn.click();window.scrollTo({top:0,behavior:'smooth'});}
}

(function(){
  try{
    var k=localStorage.getItem('bcms-omds');
    if(k){
      var b=document.querySelector('.omds-nav .omds[data-key="'+k+'"]');
      if(b&&!b.classList.contains('on')) b.click();
    }
  }catch(e){}
  setTimeout(function(){
    if(typeof HISTDATA !== 'undefined' && HISTDATA && HISTDATA.items && !HIST_INITIALIZED){
      bcmsInitHistorico();
    }
  }, 100);
})();


function bcmsScrollOMDS(direction) {
  var el = document.getElementById('omdsNavIn') || document.querySelector('.omds-nav-in');
  if (!el) return;
  var step = Math.max(220, Math.floor(el.clientWidth * 0.65));
  el.scrollBy({ left: direction * step, behavior: 'smooth' });
}

function bcmsUpdateOMDSScrollButtons() {
  var el = document.getElementById('omdsNavIn') || document.querySelector('.omds-nav-in');
  var prev = document.getElementById('omdsScrollPrev');
  var next = document.getElementById('omdsScrollNext');
  if (!el || !prev || !next) return;
  var maxScroll = el.scrollWidth - el.clientWidth;
  if (maxScroll <= 8) {
    prev.classList.add('hidden');
    next.classList.add('hidden');
    return;
  }
  if (el.scrollLeft <= 8) {
    prev.classList.add('hidden');
  } else {
    prev.classList.remove('hidden');
  }
  if (el.scrollLeft >= maxScroll - 8) {
    next.classList.add('hidden');
  } else {
    next.classList.remove('hidden');
  }
}
window.addEventListener('resize', bcmsUpdateOMDSScrollButtons);
document.addEventListener('DOMContentLoaded', function() {
  setTimeout(bcmsUpdateOMDSScrollButtons, 150);
});

function bcmsSearch(inp,tid){
  var q=(inp.value||'').trim();
  var container=document.getElementById(tid);
  if(!container)return;
  var tb=container.querySelector('tbody');
  if(!tb)return;
  var rows=tb.querySelectorAll('tr');
  var chkZero = document.getElementById('chk-zero-' + tid);
  if(q.length >= 3 && chkZero && chkZero.checked){
    chkZero.checked = false;
  }
  var hideZero = chkZero ? chkZero.checked : false;
  var selRankOM = (tid === 'tab-ranking-det') ? document.getElementById('flt-rank-om') : null;
  var fRankOM = (selRankOM && selRankOM.value) ? selRankOM.value.trim() : '';
  var n=0, totAloc=0, totEmp=0, totLiq=0, totCred=0;
  rows.forEach(function(r){
    var cr = parseFloat(r.getAttribute('data-cred') || '0');
    if(hideZero && cr <= 0.005){
      r.style.display='none';
      return;
    }
    if(fRankOM && (r.getAttribute('data-om') || '') !== fRankOM){
      r.style.display='none';
      return;
    }
    var hay = (r.getAttribute('data-search') || '') + ' ' + r.textContent;
    var ok = bcmsMatchQuery(hay, q);
    r.style.display=ok?'':'none';
    if(ok){
      n++;
      var cells = r.querySelectorAll('td.num');
      if(cells.length >= 4){
        totAloc += parseFloat(cells[0].getAttribute('data-sort') || '0') || 0;
        totEmp += parseFloat(cells[1].getAttribute('data-sort') || '0') || 0;
        totLiq += parseFloat(cells[2].getAttribute('data-sort') || '0') || 0;
        totCred += parseFloat(cells[3].getAttribute('data-sort') || (cr + '')) || 0;
      }
    }
  });
  var cnt=document.getElementById('cnt-'+tid);
  if(cnt){
    var u=cnt.getAttribute('data-unit')||'linha(s)';
    cnt.textContent=n+' '+u;
  }
  var tfLbl = document.getElementById('tf-lbl-' + tid);
  if(tfLbl){
    tfLbl.textContent = ((q || hideZero) ? 'FILTRADO · ' : 'TOTAL · ') + n + ' célula(s)' + (hideZero ? ' com saldo disponível' : ' orçamentária(s)');
    var tfAloc = document.getElementById('tf-aloc-' + tid);
    if(tfAloc) tfAloc.textContent = bcmsBRL(totAloc);
    var tfEmp = document.getElementById('tf-emp-' + tid);
    if(tfEmp) tfEmp.textContent = bcmsBRL(totEmp);
    var tfLiq = document.getElementById('tf-liq-' + tid);
    if(tfLiq) tfLiq.textContent = bcmsBRL(totLiq);
    var tfCred = document.getElementById('tf-cred-' + tid);
    if(tfCred) tfCred.textContent = bcmsBRL(totCred);
  }
}

function bcmsFiltraRankingOM(sel){
  var om = (sel && sel.value) ? sel.value.trim() : '';
  var tab = document.getElementById('tab-ranking-det');
  if(!tab) return;
  var qInput = document.getElementById('q-tab-ranking-det');
  var q = qInput ? qInput.value.trim() : '';
  var rows = tab.querySelectorAll('tbody tr');
  var visCount = 0;
  rows.forEach(function(r){
    var rOm = r.getAttribute('data-om') || '';
    var matchOm = !om || rOm === om;
    var matchQ = !q || bcmsMatchQuery(r.textContent, q);
    if(matchOm && matchQ){
      r.style.display = '';
      visCount++;
    } else {
      r.style.display = 'none';
    }
  });
  var cnt = document.getElementById('cnt-tab-ranking-det');
  if(cnt){
    cnt.textContent = visCount + ' de 6 unidades';
  }
}

function bcmsToggleZero(chk, tid){
  var panel = document.getElementById(tid);
  if(!panel) return;
  var qInput = document.getElementById('q-' + tid);
  var q = qInput ? qInput.value.trim() : '';
  var rows = panel.querySelectorAll('tbody tr.cel-row');
  var hide = chk.checked;
  var totAloc = 0, totEmp = 0, totLiq = 0, totCred = 0, visCount = 0;
  rows.forEach(function(r){
    var cr = parseFloat(r.getAttribute('data-cred') || '0');
    var hay = (r.getAttribute('data-search') || '') + ' ' + r.textContent;
    var matchSearch = !q || bcmsMatchQuery(hay, q);
    if((hide && cr <= 0.005) || !matchSearch){
      r.style.display = 'none';
    } else {
      r.style.display = '';
      visCount++;
      var cells = r.querySelectorAll('td.num');
      if(cells.length >= 4){
        totAloc += parseFloat(cells[0].getAttribute('data-sort') || '0');
        totEmp += parseFloat(cells[1].getAttribute('data-sort') || '0');
        totLiq += parseFloat(cells[2].getAttribute('data-sort') || '0');
        totCred += parseFloat(cells[3].getAttribute('data-sort') || (cr + ''));
      } else if(cells.length === 3){
        totAloc += parseFloat(cells[0].getAttribute('data-sort') || '0');
        totEmp += parseFloat(cells[1].getAttribute('data-sort') || '0');
        totCred += parseFloat(cells[2].getAttribute('data-sort') || (cr + ''));
      }
    }
  });
  var cnt = document.getElementById('cnt-' + tid);
  if(cnt){
    cnt.textContent = visCount + ' célula(s)' + (hide ? ' (com saldo)' : '');
  }
  var tfLbl = document.getElementById('tf-lbl-' + tid);
  if(tfLbl){
    tfLbl.textContent = ((q || hide) ? 'FILTRADO · ' : 'TOTAL · ') + visCount + ' célula(s)' + (hide ? ' com saldo disponível' : ' orçamentária(s)');
  }
  var tfAloc = document.getElementById('tf-aloc-' + tid);
  if(tfAloc) tfAloc.textContent = bcmsBRL(totAloc);
  var tfEmp = document.getElementById('tf-emp-' + tid);
  if(tfEmp) tfEmp.textContent = bcmsBRL(totEmp);
  var tfLiq = document.getElementById('tf-liq-' + tid);
  if(tfLiq) tfLiq.textContent = bcmsBRL(totLiq);
  var tfCred = document.getElementById('tf-cred-' + tid);
  if(tfCred) tfCred.textContent = bcmsBRL(totCred);
}

function bcmsNC(row){
  var ncKey=row.getAttribute('data-nc');
  var d=NCDATA[ncKey];
  if(!d)return;
  if(typeof HISTDATA !== 'undefined' && HISTDATA && HISTDATA.items){
    for(var i=0; i<HISTDATA.items.length; i++){
      if(HISTDATA.items[i].nc === d.nc || HISTDATA.items[i].hid === ncKey){
        bcmsDetalheNC(HISTDATA.items[i].hid);
        return;
      }
    }
  }
  var neg=d.val<0;
  var h='<div class="m-accent-bar" style="background:linear-gradient(90deg, #3B82F6 0%, #2563EB 50%, #10B981 100%);"></div>';
  h+='<div class="m-content-wrap">';
  h+='<div class="m-header-v2">';
  h+='  <div class="m-header-meta-row">';
  h+='    <span class="m-badge-op">📋 NOTA DE CRÉDITO AVULSA</span>';
  h+='    <span class="m-badge-status-lg '+(neg?'status-warn':'status-ok')+'">'+(neg?'DEDUÇÃO / ESTORNO':'CRÉDITO DISPONIBILIZADO')+'</span>';
  h+='  </div>';
  h+='  <div class="m-title-row" style="padding-right:48px;">';
  h+='    <div class="m-nc-code-block">';
  h+='      <h3 id="modal-title">NC '+bcmsEsc(d.nc)+'</h3>';
  h+='      <div class="m-sub-meta">';
  h+='        <span class="m-meta-chip">UASG <b>'+bcmsEsc(d.u||'—')+'</b></span>';
  h+='        <span class="m-meta-chip">Ação <b>'+bcmsEsc(d.acao||'—')+'</b></span>';
  h+='        <span class="m-meta-chip">PI <b>'+bcmsEsc(d.pi||'—')+'</b></span>';
  h+='        <span class="m-meta-chip">ND <b>'+bcmsEsc(d.nd||'—')+'</b></span>';
  h+='      </div>';
  h+='    </div>';
  h+='  </div>';
  h+='</div>';
  h+='<div class="m-fin-section">';
  h+='  <div class="m-fin-grid">';
  h+='    <div class="m-fin-card">';
  h+='      <span class="m-fin-label">Data de Emissão</span>';
  h+='      <span class="m-fin-val">'+bcmsEsc(d.dia||'—')+'</span>';
  h+='      <span class="m-fin-sub">Registro SIAFI</span>';
  h+='    </div>';
  h+='    <div class="m-fin-card">';
  h+='      <span class="m-fin-label">Tipo de Operação</span>';
  h+='      <span class="m-fin-val col-prov">'+bcmsEsc(d.op||'—')+'</span>';
  h+='      <span class="m-fin-sub">Classificação Contábil</span>';
  h+='    </div>';
  h+='    <div class="m-fin-card hero-saldo">';
  h+='      <span class="m-fin-label">Valor do Lançamento</span>';
  h+='      <span class="m-fin-val-hero '+(neg?'col-emp':'')+'">'+bcmsBRL(d.val)+'</span>';
  h+='      <span class="m-fin-tag-hero">'+(neg?'⚠️ Débito / Redução':'✓ Crédito Integrado')+'</span>';
  h+='    </div>';
  h+='  </div>';
  h+='</div>';
  h+='<div class="m-justif-card" style="margin-bottom:20px;">';
  h+='  <div class="m-justif-header">';
  h+='    <span class="m-justif-title">📝 Descrição Completa do Lançamento</span>';
  h+='    <button type="button" class="m-btn-pill" data-copy="'+bcmsEsc(d.obj||'')+'" onclick="bcmsCopiarTexto(this)">📋 Copiar</button>';
  h+='  </div>';
  h+='  <div class="m-justif-body">'+bcmsEsc(d.obj||'(sem descrição)')+'</div>';
  h+='</div>';
  h+='<div class="m-footer-actions-v2">';
  h+='  <span class="m-footer-meta">SIAFI / Tesouro Gerencial · Dados Oficiais</span>';
  h+='  <button type="button" class="m-btn-pill primary" onclick="bcmsCelClose()">Fechar Janela ✕</button>';
  h+='</div>';
  h+='</div>';
  document.getElementById('modal-body').innerHTML=h;
  var m=document.getElementById('modal');
  m.classList.add('open');
  m.setAttribute('aria-hidden','false');
  var x=document.querySelector('.modal-x');
  if(x) x.focus();
}

function bcmsSort(th){
  var table=th.closest('table');
  var idx=Array.prototype.indexOf.call(th.parentNode.children,th);
  var dir=th.getAttribute('aria-sort')==='ascending'?'descending':'ascending';
  th.parentNode.querySelectorAll('th').forEach(function(h){h.setAttribute('aria-sort','none');h.querySelector('.sort').textContent='';});
  th.setAttribute('aria-sort',dir);
  th.querySelector('.sort').textContent=dir==='ascending'?' ▲':' ▼';
  var tb=table.querySelector('tbody');
  var rows=Array.prototype.slice.call(tb.querySelectorAll('tr'));
  rows.sort(function(a,b){
    var ca=a.children[idx], cb=b.children[idx];
    var da=ca.getAttribute('data-sort'), db=cb.getAttribute('data-sort');
    var va,vb;
    if(da!==null&&db!==null){va=parseFloat(da);vb=parseFloat(db);}
    else{va=ca.textContent.trim().toLowerCase();vb=cb.textContent.trim().toLowerCase();}
    if(va<vb)return dir==='ascending'?-1:1;
    if(va>vb)return dir==='ascending'?1:-1;
    return 0;
  });
  rows.forEach(function(r){tb.appendChild(r);});
}

function bcmsEsc(s){return String(s==null?'':s).replace(/[&<>"]/g,function(c){return {'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c];});}
function bcmsEscXml(s){return String(s==null?'':s).replace(/[&<>"']/g,function(c){return {'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&apos;'}[c];});}
function bcmsBRL(v){
  if(v === null || typeof v === 'undefined' || isNaN(v)) return 'R$ 0,00';
  var num = Number(v);
  if(Math.abs(num) < 0.005) return 'R$ 0,00';
  var neg = num < 0;
  var s = Math.abs(num).toFixed(2).split('.');
  var i = s[0].replace(/\B(?=(\d{3})+(?!\d))/g, '.');
  return (neg ? '−R$ ' : 'R$ ') + i + ',' + s[1];
}

function bcmsToast(msg){
  var old=document.getElementById('bcms-toast');if(old)old.remove();
  var t=document.createElement('div');t.id='bcms-toast';t.className='toast';
  t.innerHTML='<span class="toast-ic">✨</span><span>'+bcmsEsc(msg)+'</span>';
  document.body.appendChild(t);
  setTimeout(function(){t.classList.add('show');},10);
  setTimeout(function(){t.classList.remove('show');setTimeout(function(){if(t.parentNode)t.remove();},300);},3500);
}

/* ---- Filtros combinados da lista "em tela" (Fonte + Ação + ND + Idade + busca).
   O botão Exportar Excel usa exatamente o que sobra visível aqui. ---- */
function bcmsFiltra(sfx){
  var tid='tab-emtela-'+sfx;
  var cont=document.getElementById(tid); if(!cont) return;
  var tb=cont.querySelector('tbody'); if(!tb) return;
  var v=function(id){var e=document.getElementById(id+'-'+sfx); return e?e.value:'';};
  var q=(v('q-tab-emtela')||'').trim();
  var fFonte=v('f-fonte'), fAcao=v('f-acao'), fNd=v('f-nd'), fId=v('f-idade');
  var n=0, soma=0;
  tb.querySelectorAll('tr').forEach(function(r){
    var ok=true;
    var tdObj = r.querySelector('td.obj');
    var fullDesc = tdObj ? (tdObj.getAttribute('data-full-desc') || tdObj.getAttribute('title') || '') : '';
    var seloHtml = tdObj ? (tdObj.getAttribute('data-selo-html') || '') : '';
    if(fFonte && r.getAttribute('data-fonte')!==fFonte) ok=false;
    if(ok&&fAcao && r.getAttribute('data-acao')!==fAcao) ok=false;
    if(ok&&fNd && r.getAttribute('data-nd')!==fNd) ok=false;
    if(ok&&fId && r.getAttribute('data-faixa')!==fId) ok=false;
    if(ok&&q){
      var hay = (r.getAttribute('data-search') || '') + ' ' + fullDesc + ' ' + r.textContent;
      if(!bcmsMatchQuery(hay, q)) ok=false;
    }
    r.style.display=ok?'':'none';
    if(ok){
      n++;
      soma+=parseFloat(r.getAttribute('data-val')||'0')||0;
      if(tdObj && fullDesc){
        tdObj.innerHTML = bcmsSmartSnippet(fullDesc, q, 118, seloHtml);
      }
    } else if(tdObj && fullDesc && !q){
      tdObj.innerHTML = bcmsSmartSnippet(fullDesc, '', 118, seloHtml);
    }
  });
  var cnt=document.getElementById('cnt-'+tid);
  if(cnt){var u=cnt.getAttribute('data-unit')||'linha(s)'; cnt.textContent=n+' '+u;}
  /* rodapé passa a refletir o subconjunto filtrado */
  var tf=cont.querySelector('tfoot tr');
  if(tf){
    var tds=tf.querySelectorAll('td');
    var ativo=!!(fFonte||fAcao||fNd||fId||q);
    if(tds.length){tds[0].textContent=(ativo?'FILTRADO · ':'TOTAL · ')+n+' Nota(s) de Crédito em tela';}
    if(tds.length>1){tds[tds.length-2].textContent=bcmsBRL(soma);}
  }
  var res=document.getElementById('flt-res-'+sfx);
  if(res){
    var pk=[];
    if(fFonte)pk.push('Fonte '+fFonte);
    if(fAcao)pk.push('Ação '+fAcao);
    if(fNd)pk.push('ND '+fNd);
    if(fId)pk.push({v:'≤30d',a:'31–60d',r:'>60d'}[fId]||fId);
    if(q)pk.push('“'+q+'”');
    res.textContent=pk.length?(pk.join(' · ')+' — '+bcmsBRL(soma)):'';
    res.className='flt-resumo'+(pk.length?' on':'');
  }
  /* Ponte com o Histórico Completo (quando a NC buscada já foi 100% empenhada/recolhida ou é de outra OMDS) */
  var bridge = document.getElementById('et-hist-bridge-' + sfx);
  if(bridge){
    if(q && q.length >= 2 && typeof HISTDATA !== 'undefined' && HISTDATA && HISTDATA.items){
      var uInfo = (typeof UNIDADES !== 'undefined' && UNIDADES[sfx]) ? UNIDADES[sfx] : null;
      var unitExecCount = 0;
      var unitAllCount = 0;
      var otherOmCount = 0;
      for(var hi = 0; hi < HISTDATA.items.length; hi++){
        var hIt = HISTDATA.items[hi];
        var hHay = hIt.search_blob || (hIt.nc + ' ' + hIt.obj + ' ' + hIt.pi + ' ' + hIt.nd + ' ' + hIt.emit_nome);
        if(bcmsMatchQuery(hHay, q)){
          var isThisUnit = uInfo && (hIt.fav_cod === uInfo.ogu || hIt.fav_cod === uInfo.fex);
          if(isThisUnit){
            unitAllCount++;
            if(hIt.cred <= 0.01) unitExecCount++;
          } else {
            otherOmCount++;
          }
        }
      }
      if((n === 0 && (unitAllCount > 0 || otherOmCount > 0)) || (unitExecCount > 0)){
        var qEscJs = bcmsEsc(q).replace(/'/g, "\\'");
        var msgParts = [];
        var btnParts = [];
        if(unitExecCount > 0){
          msgParts.push('<b>' + unitExecCount + ' NC(s) já executada(s)/zerada(s)</b> no Histórico de <b>' + (uInfo ? bcmsEsc(uInfo.sigla) : sfx) + '</b>');
          btnParts.push('<button type="button" class="et-hist-bridge-btn" onclick="bcmsAbrirUHistComBusca(\'' + sfx + '\',\'' + qEscJs + '\')">📜 Ver no Histórico da Unidade (' + unitAllCount + ')</button>');
        } else if(unitAllCount > 0 && n === 0){
          msgParts.push('<b>' + unitAllCount + ' NC(s)</b> no Histórico de <b>' + (uInfo ? bcmsEsc(uInfo.sigla) : sfx) + '</b>');
          btnParts.push('<button type="button" class="et-hist-bridge-btn" onclick="bcmsAbrirUHistComBusca(\'' + sfx + '\',\'' + qEscJs + '\')">📜 Ver no Histórico da Unidade (' + unitAllCount + ')</button>');
        }
        if(otherOmCount > 0){
          msgParts.push('<b>' + otherOmCount + ' NC(s)</b> em outras OMDS do Comando');
          btnParts.push('<button type="button" class="et-hist-bridge-btn" onclick="bcmsAbrirHistGeralComBusca(\'' + qEscJs + '\')">🌐 Ver no Histórico Geral (' + (unitAllCount + otherOmCount) + ')</button>');
        }
        bridge.innerHTML = '<div>💡 Também encontramos para <b>“' + bcmsEsc(q) + '”</b>: ' + msgParts.join(' e ') + '.</div><div class="et-hist-bridge-actions">' + btnParts.join('') + '</div>';
        bridge.style.display = 'flex';
      } else {
        bridge.style.display = 'none';
        bridge.innerHTML = '';
      }
    } else {
      bridge.style.display = 'none';
      bridge.innerHTML = '';
    }
  }
}
function bcmsLimpaFiltros(sfx){
  ['f-fonte','f-acao','f-nd','f-idade'].forEach(function(id){
    var e=document.getElementById(id+'-'+sfx); if(e)e.value='';});
  var b=document.getElementById('q-tab-emtela-'+sfx); if(b)b.value='';
  bcmsFiltra(sfx);
}
/* Descreve os filtros ativos, p/ registrar no cabeçalho da planilha exportada. */
function bcmsFiltrosAtivos(tid){
  var m=/^tab-emtela-(.+)$/.exec(tid||''); if(!m) return '';
  var sfx=m[1];
  var v=function(id){var e=document.getElementById(id+'-'+sfx); return e?e.value:'';};
  var pk=[];
  if(v('f-fonte'))pk.push('Fonte: '+v('f-fonte'));
  if(v('f-acao'))pk.push('Ação: '+v('f-acao'));
  if(v('f-nd'))pk.push('ND: '+v('f-nd'));
  var fi=v('f-idade'); if(fi)pk.push('Idade: '+({v:'até 30 dias',a:'31 a 60 dias',r:'mais de 60 dias'}[fi]||fi));
  var q=v('q-tab-emtela'); if(q)pk.push('Busca: "'+q+'"');
  return pk.length?pk.join(' · '):'';
}

function bcmsExportTable(btn,tid,filename){
  var container=document.getElementById(tid);if(!container)return;
  var table=container.tagName==='TABLE'?container:container.querySelector('table');if(!table)return;
  filename=(filename||'creditos_em_tela')+'_'+(new Date().toISOString().slice(0,10));
  var ths=table.querySelectorAll('thead th');var headers=[];var colTypes=[];
  ths.forEach(function(th){
    var txt=th.textContent.replace('▲','').replace('▼','').trim();
    if(txt&&txt!=='Ação'&&txt!=='AÇÃO'){
      headers.push(txt);
      var u=txt.toUpperCase();
      if(u.indexOf('NOTA')>-1||u.indexOf('NC')>-1||u.indexOf('FONTE')>-1||u.indexOf('UASG')>-1||
         u.indexOf('RECEBIDO EM')>-1||u.indexOf('DATA')>-1||u.indexOf('EMISSÃO')>-1||u.indexOf('EMISSAO')>-1||
         u.indexOf('DESCRIÇÃO')>-1||u.indexOf('DESCRICAO')>-1||u.indexOf('OBJETO')>-1||u.indexOf('AÇÃO')>-1||
         u.indexOf('ACAO')>-1||u.indexOf('ND')>-1||u.indexOf('PI')>-1||u.indexOf('OPERAÇÃO')>-1||
         u.indexOf('OPERACAO')>-1||u.indexOf('EMITENTE')>-1||u.indexOf('ORGANIZAÇÃO')>-1||u.indexOf('OMDS')>-1||
         u.indexOf('DIA ANTERIOR')>-1){
        colTypes.push('String');
      } else if(u.indexOf('DIA')>-1||u.indexOf('IDADE')>-1||u.indexOf('CÉLULA')>-1||u.indexOf('CELULA')>-1||u.indexOf('Nº')>-1||u.indexOf('POS')>-1||u.indexOf('RANK')>-1){
        colTypes.push('Integer');
      } else if(u.indexOf('%')>-1||u.indexOf('TAXA')>-1){
        colTypes.push('Percent');
      } else if(u.indexOf('R$')>-1||u.indexOf('VALOR')>-1||u.indexOf('CRÉDITO')>-1||u.indexOf('CREDITO')>-1||
                 u.indexOf('EMPENHADO')>-1||u.indexOf('LIQUIDADO')>-1||u.indexOf('PAGO')>-1||
                 u.indexOf('PROVISÃO')>-1||u.indexOf('PROVISAO')>-1||u.indexOf('SALDO')>-1||
                 u.indexOf('REDUÇ')>-1||u.indexOf('LÍQUIDO')>-1||u.indexOf('LIQUIDO')>-1||
                 u.indexOf('RECEBIDO')>-1||u.indexOf('DISP')>-1){
        colTypes.push('Currency');
      } else {
        colTypes.push('String');
      }
    }
  });
  var trs=table.querySelectorAll('tbody tr');var rows=[];
  trs.forEach(function(tr){if(tr.style.display==='none')return;
    var cells=tr.querySelectorAll('td');var rowData=[];
    cells.forEach(function(td,idx){if(idx>=headers.length)return;
      var sortVal=td.getAttribute('data-sort');var exp=colTypes[idx]||'String';
      /* guarda: conteúdo com cara de data (dd/mm/aa) é texto, nunca número —
         senão a coluna "Recebido" (data) era somada como se fosse moeda. */
      var _txtCel=td.textContent.trim();
      if(/^\d{1,2}\/\d{1,2}\/\d{2,4}$/.test(_txtCel)) exp='String';
      var fullText=td.getAttribute('data-full-desc')||td.getAttribute('title')||td.textContent.replace('›','').trim();
      if(!td.getAttribute('data-full-desc')&&!td.getAttribute('title')){fullText=td.textContent.replace('›','').trim();}
      if(exp==='String'){
        rowData.push({v:fullText,t:'String',s:'Default'});
      } else if(exp==='Integer'){
        var numVal=sortVal!==null&&!isNaN(parseFloat(sortVal))?parseInt(sortVal,10):parseInt(fullText.replace(/\D/g,''),10);
        if(isNaN(numVal)||numVal<0){rowData.push({v:fullText||'—',t:'String',s:'Default'});}
        else{rowData.push({v:numVal,t:'Number',s:'Integer'});}
      } else if(exp==='Currency'){
        var numVal=sortVal!==null&&!isNaN(parseFloat(sortVal))?parseFloat(sortVal):parseFloat(fullText.replace(/[^\d,-]/g,'').replace(',','.'));
        rowData.push({v:isNaN(numVal)?0.0:numVal,t:'Number',s:'Currency'});
      } else if(exp==='Percent'){
        var numVal=sortVal!==null&&!isNaN(parseFloat(sortVal))?parseFloat(sortVal):parseFloat(fullText.replace(/[^\d,-]/g,'').replace(',','.'));
        rowData.push({v:isNaN(numVal)?0.0:numVal/100.0,t:'Number',s:'Percent'});
      } else {
        rowData.push({v:fullText,t:'String',s:'Default'});
      }
    });
    if(rowData.length)rows.push(rowData);
  });
  var xml='<?xml version="1.0" encoding="UTF-8"?>\n'+
   '<?mso-application progid="Excel.Sheet"?>\n'+
   '<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet"\n'+
   ' xmlns:o="urn:schemas-microsoft-com:office:office"\n'+
   ' xmlns:x="urn:schemas-microsoft-com:office:excel"\n'+
   ' xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet">\n'+
   '<Styles>\n'+
   ' <Style ss:ID="Default" ss:Name="Normal"><Font ss:FontName="Calibri" ss:Size="11" ss:Color="#000000"/><Alignment ss:Vertical="Center"/></Style>\n'+
   ' <Style ss:ID="Header"><Font ss:FontName="Calibri" ss:Size="11" ss:Bold="1" ss:Color="#FFFFFF"/><Interior ss:Color="#1C4A73" ss:Pattern="Solid"/><Alignment ss:Horizontal="Center" ss:Vertical="Center"/></Style>\n'+
   ' <Style ss:ID="Title"><Font ss:FontName="Calibri" ss:Size="14" ss:Bold="1" ss:Color="#1C4A73"/><Alignment ss:Vertical="Center"/></Style>\n'+
   ' <Style ss:ID="Currency"><NumberFormat ss:Format="&quot;R$&quot; #,##0.00"/><Alignment ss:Horizontal="Right" ss:Vertical="Center"/></Style>\n'+
   ' <Style ss:ID="Integer"><NumberFormat ss:Format="#,##0"/><Alignment ss:Horizontal="Center" ss:Vertical="Center"/></Style>\n'+
   ' <Style ss:ID="Percent"><NumberFormat ss:Format="0.0%"/><Alignment ss:Horizontal="Right" ss:Vertical="Center"/></Style>\n'+
   ' <Style ss:ID="Bold"><Font ss:FontName="Calibri" ss:Bold="1"/></Style>\n'+
   '</Styles>\n'+
   '<Worksheet ss:Name="Créditos em Tela">\n'+
   '<Table ss:DefaultRowHeight="20">\n';
  headers.forEach(function(h){
    var u=h.toUpperCase();var w=120;
    if(u.indexOf('DESCRIÇÃO')>-1||u.indexOf('DESCRICAO')>-1||u.indexOf('OBJETO')>-1||u.indexOf('APLICAÇÃO')>-1){w=380;}
    else if(u.indexOf('ORGANIZAÇÃO')>-1||u.indexOf('NOME')>-1){w=220;}
    else if(u.indexOf('NC')>-1||u.indexOf('NOTA')>-1){w=140;}
    else if(u.indexOf('DIA')>-1||u.indexOf('IDADE')>-1){w=100;}
    xml+=' <Column ss:AutoFitWidth="1" ss:Width="'+w+'"/>\n';
  });
  xml+=' <Row ss:Height="26"><Cell ss:StyleID="Title" ss:MergeAcross="'+(headers.length-1)+'"><Data ss:Type="String">BASE DE APOIO LOGÍSTICO DO EXÉRCITO — RELATÓRIO DE CRÉDITOS DISPONÍVEIS</Data></Cell></Row>\n';
  var _flt=(typeof bcmsFiltrosAtivos==='function')?bcmsFiltrosAtivos(tid):'';
  xml+=' <Row ss:Height="18"><Cell ss:MergeAcross="'+(headers.length-1)+'"><Data ss:Type="String">Posição extraída do Tesouro Gerencial / SIAFI · '+new Date().toLocaleDateString('pt-BR')+' · '+rows.length+' registro(s)'+(_flt?' · FILTROS APLICADOS — '+_flt:' · sem filtros (lista completa)')+'</Data></Cell></Row>\n';
  xml+=' <Row ss:Height="10"/>\n';
  xml+=' <Row ss:Height="24">\n';
  headers.forEach(function(h){xml+='  <Cell ss:StyleID="Header"><Data ss:Type="String">'+bcmsEscXml(h)+'</Data></Cell>\n';});
  xml+=' </Row>\n';
  rows.forEach(function(r){xml+=' <Row ss:Height="20">\n';
    r.forEach(function(c){
      if(c.t==='Number'){xml+='  <Cell ss:StyleID="'+(c.s||'Currency')+'"><Data ss:Type="Number">'+c.v+'</Data></Cell>\n';}
      else{xml+='  <Cell><Data ss:Type="String">'+bcmsEscXml(c.v)+'</Data></Cell>\n';}
    });
    xml+=' </Row>\n';
  });
  xml+='</Table></Worksheet></Workbook>';
  var blob=new Blob([xml],{type:'application/vnd.ms-excel;charset=utf-8;'});
  var link=document.createElement('a');link.href=URL.createObjectURL(blob);
  link.download=filename+'.xls';document.body.appendChild(link);link.click();document.body.removeChild(link);
  bcmsToast('📊 Planilha Excel gerada com sucesso! Download iniciado.');
}

/* ---- Detalhamento por NC "em tela", dividido nas ETAPAS do crédito ----
   Card principal = SÓ o que está realmente disponível em tela desta NC.
   Abas: Em tela | Histórico do PI | Liquidação | Pagamento.
   (Antes o clique abria a célula inteira, misturando NCs de objetos diferentes
    que só compartilham o mesmo PI.) */
var BTELA=null;
function bcmsTela(row){
  var t=TELADATA[row.getAttribute('data-tela')];
  if(!t){return bcmsCel(row);}   /* fallback: comportamento antigo */
  BTELA=t;
  bcmsTelaAba('tela');
  var m=document.getElementById('modal');
  m.classList.add('open');m.setAttribute('aria-hidden','false');
  var x=document.querySelector('.modal-x');if(x)x.focus();
}
function bcmsTelaAba(aba){
  var t=BTELA;if(!t)return;
  var c=CELDATA[t.cid]||{};
  var fonte=t.u==='OGU'?'OGU (Orçamento Geral da União)':(t.u==='FEx'?'FEx (Fundo do Exército)':(t.u||'—'));
  var ncCurta=(String(t.nc).match(/NC(\d+)$/)||[])[1];
  var h='<div class="m-accent-bar" style="background:linear-gradient(90deg, #10B981 0%, #059669 35%, #2563EB 75%, #8B5CF6 100%);"></div>';
  h+='<div class="m-content-wrap">';
  h+='<div class="m-header-v2">';
  h+='  <div class="m-header-meta-row">';
  h+='    <span class="m-badge-op">🟢 SALDO EM TELA · CRÉDITO DISPONÍVEL</span>';
  h+='    <span class="m-badge-status-lg status-ok">VALOR DISPONÍVEL: '+bcmsBRL(t.v)+'</span>';
  h+='  </div>';
  h+='  <div class="m-title-row" style="padding-right:48px;">';
  h+='    <div class="m-nc-code-block">';
  h+='      <h3 id="modal-title">'+(ncCurta?'NC '+bcmsEsc(ncCurta):bcmsEsc(t.nc))+'</h3>';
  h+='      <div class="m-sub-meta">';
  h+='        <span class="m-meta-chip">🏛️ UASG <b>'+bcmsEsc(t.uasg||'—')+'</b></span>';
  h+='        <span class="m-meta-chip">Fonte <b>'+bcmsEsc(fonte)+'</b></span>';
  h+='        <span class="m-meta-chip">Ação <b>'+bcmsEsc(t.acao||'—')+'</b></span>';
  h+='        <span class="m-meta-chip">PI <b>'+bcmsEsc(t.pi||'—')+'</b></span>';
  h+='        <span class="m-meta-chip">ND <b>'+bcmsEsc(t.nd+(t.ndnome?' — '+t.ndnome:''))+'</b></span>';
  h+='      </div>';
  h+='    </div>';
  h+='  </div>';
  h+='</div>';

  /* etapas tablist */
  var abas=[['tela','🟢 Em tela'],['hist','📜 Histórico do PI'],['liq','🧾 Liquidação'],['pag','💰 Pagamento'],['emp','📦 Empenhos da Célula']];
  h+='<div class="m-etapas" role="tablist" style="margin-bottom:18px;">';
  abas.forEach(function(a){
    h+='<button class="m-etapa'+(a[0]===aba?' on':'')+'" role="tab" aria-selected="'+(a[0]===aba)+'" onclick="bcmsTelaAba(\''+a[0]+'\')">'+a[1]+'</button>';
  });
  h+='</div><div class="m-etapa-body">';
  if(aba==='tela'){
    var idade=(t.dias===null||t.dias===undefined)?'—':(t.dias+' dia'+(t.dias===1?'':'s'));
    h+='<div class="m-tela-card" style="margin-bottom:16px;"><span class="m-tela-lbl">Disponível em tela nesta NC</span>'
      +'<b class="m-tela-val">'+bcmsBRL(t.v)+'</b>'
      +'<span class="m-tela-meta">Recebido em '+bcmsEsc(t.dia||'—')+' · há '+idade+(t.emit?' · Emitente '+bcmsEsc(t.emit):'')+'</span></div>';
    if(t.org){
      h+='<div class="m-org" style="margin-bottom:16px;"><div class="m-org-h">↪ Crédito recebido por <b>mudança de ND</b>'
        +(t.nd_de?' (de '+bcmsEsc(t.nd_de)+' para '+bcmsEsc(t.nd)+')':'')+'</div>'
        +'<div class="m-org-b"><span>Objeto original — NC '+bcmsEsc(t.org.nc)
        +(t.org.dia?' de '+bcmsEsc(t.org.dia):'')+(t.org.emit?' · emitente '+bcmsEsc(t.org.emit):'')+'</span>'
        +'<p>'+bcmsEsc(t.org.obj||'—')+'</p></div></div>';
    }
    h+='<div class="m-justif-card" style="margin-bottom:16px;">'
      +'  <div class="m-justif-header"><span class="m-justif-title">📝 Descrição desta NC</span>'
      +'  <button type="button" class="m-btn-pill" data-copy="'+bcmsEsc(t.obj||'')+'" onclick="bcmsCopiarTexto(this)">📋 Copiar</button></div>'
      +'  <div class="m-justif-body">'+bcmsEsc(t.obj||'—')+'</div>'
      +'</div>';
    if(t.op) h+='<p class="m-formula" style="margin-bottom:12px;">Operação contábil: '+bcmsEsc(t.op)+'</p>';
  } else if(aba==='hist'){
    h+='<p class="m-formula" style="margin-bottom:14px;">Todas as movimentações da célula <b>'+bcmsEsc(t.acao+' · PI '+t.pi+' · ND '+t.nd)+'</b> — recebimentos, detalhamentos, mudanças de ND e anulações.</p>';
    h+='<div class="m-fin-section" style="margin-bottom:16px;"><div class="m-fin-grid">'
      +'<div class="m-fin-card"><span class="m-fin-label">Recebido (Líq)</span><span class="m-fin-val col-prov">'+bcmsBRL(c.r||0)+'</span></div>'
      +'<div class="m-fin-card"><span class="m-fin-label">Empenhado</span><span class="m-fin-val col-emp">'+bcmsBRL(c.e||0)+'</span></div>'
      +'<div class="m-fin-card hero-saldo"><span class="m-fin-label">Disponível em Tela</span><span class="m-fin-val-hero">'+bcmsBRL(c.d||0)+'</span></div>'
      +'</div></div>';
    var itens='';
    (c.ncs||[]).forEach(function(n){
      if(!n[0])return;var neg=n[2]<0;var meta=[];
      if(n[4])meta.push('Emitente '+bcmsEsc(n[4]));
      if(n[1])meta.push(bcmsEsc(n[1]));
      if(n[5])meta.push('em '+bcmsEsc(n[5]));
      var ehEsta=(n[0]===t.nc);
      itens+='<div class="m-nc'+(ehEsta?' m-nc-esta':'')+'" style="margin-bottom:8px;"><div class="m-nc-h"><span class="m-nc-num">'+bcmsEsc(n[0])+(ehEsta?' <i class="m-nc-tag">esta NC</i>':'')+'</span><span class="m-nc-val'+(neg?' neg':'')+'">'+bcmsBRL(n[2])+'</span></div>';
      if(meta.length)itens+='<div class="m-nc-op">'+meta.join(' · ')+'</div>';
      if(n[3])itens+='<div class="m-nc-desc">'+bcmsEsc(n[3])+'</div>';
      itens+='</div>';
    });
    h+='<div class="m-ncs">'+(itens||'<p class="vazio">Sem movimentações cadastradas.</p>')+'</div>';
  } else if(aba==='liq'){
    var emp=c.e||0,liq=c.l||0;
    var pctL=emp>0?Math.min(100,liq/emp*100):0;
    h+='<div class="m-fin-section" style="margin-bottom:16px;"><div class="m-fin-grid">'
      +'<div class="m-fin-card"><span class="m-fin-label">Empenhado</span><span class="m-fin-val col-emp">'+bcmsBRL(emp)+'</span></div>'
      +'<div class="m-fin-card"><span class="m-fin-label">Liquidado</span><span class="m-fin-val col-prov">'+bcmsBRL(liq)+'</span></div>'
      +'<div class="m-fin-card"><span class="m-fin-label">A Liquidar</span><span class="m-fin-val">'+bcmsBRL(Math.max(0,emp-liq))+'</span></div>'
      +'</div></div>';
    h+=bcmsBarra(liq,emp,'Liquidado sobre o empenhado');
    h+='<p class="m-formula" style="margin-top:12px;">Liquidação é a etapa em que a despesa é atestada (bem/serviço entregue). Valores da célula <b>'+bcmsEsc(t.acao+' · PI '+t.pi+' · ND '+t.nd)+'</b> — o SIAFI não segrega liquidação por NC individual.</p>';
  } else if(aba==='emp'){
    var nesDaCel = [];
    if(typeof EMPENHODATA !== 'undefined' && EMPENHODATA && EMPENHODATA.nes){
      var isGenerica = (c.nd && (c.nd.endsWith('00') || c.nd.endsWith('0000')));
      for(var idxNe = 0; idxNe < EMPENHODATA.nes.length; idxNe++){
        var neCand = EMPENHODATA.nes[idxNe];
        var matchND = isGenerica ? (neCand.nd && c.nd && neCand.nd.slice(0,4) === c.nd.slice(0,4)) : (neCand.nd === c.nd);
        var matchAcao = (!c.acao || !neCand.acao || neCand.acao === c.acao);
        if((neCand.ug === c.uasg || !c.uasg) && neCand.pi === c.pi && matchND && matchAcao){
          nesDaCel.push(neCand);
        }
      }
    }
    h+='<p class="m-formula" style="margin-bottom:14px;">Notas de Empenho emitidas e debitadas na dotação desta célula (<b>' + bcmsEsc(t.acao+' · PI '+t.pi+' · ND '+t.nd) + '</b>).</p>';
    if(nesDaCel.length > 0){
      var neItens = '';
      var totValNes = 0;
      var totLiqNes = 0;
      for(var ki = 0; ki < nesDaCel.length; ki++){
        var nObj = nesDaCel[ki];
        totValNes += (nObj.val || 0);
        totLiqNes += (nObj.ne_liq || 0);
        var sClsNe = (nObj.prova_slug === 'ok' ? 'status-disp' : (nObj.prova_slug === 'info' ? 'status-parcial' : (nObj.prova_slug === 'danger' ? 'status-canc' : 'status-canc')));
        var liqExib = (nObj.ne_liq > 0.005 ? bcmsBRL(nObj.ne_liq) : '<span style="color:var(--ink-soft);">R$ 0,00</span>');
        neItens += '<tr class="cel-row" tabindex="0" role="button" onclick="bcmsDetalheNE(\'' + bcmsEsc(nObj.ne) + '\')" onkeydown="if(event.key===\'Enter\'||event.key===\' \'){event.preventDefault();bcmsDetalheNE(\'' + bcmsEsc(nObj.ne) + '\');}" title="Clique na linha para ver a ficha cadastral da NE ' + bcmsEsc(nObj.ne) + '">' +
          '<td class="mono2 font-bold"><a href="javascript:void(0)" onclick="event.stopPropagation();bcmsDetalheNE(\'' + bcmsEsc(nObj.ne) + '\')" class="link-drill" title="Abrir ficha cadastral da NE">' + bcmsEsc(nObj.ne) + '</a></td>' +
          '<td class="mono2">' + bcmsEsc(nObj.dia || '—') + '</td>' +
          '<td title="' + bcmsEsc(nObj.fav) + '"><a href="javascript:void(0)" onclick="event.stopPropagation();bcmsDetalheFornecedor(\'' + bcmsEsc(nObj.fav) + '\')" class="link-drill" style="color:var(--ink);">' + bcmsEsc(nObj.fav ? (nObj.fav.length > 25 ? nObj.fav.slice(0, 25) + '…' : nObj.fav) : '—') + '</a></td>' +
          '<td class="num font-mono" style="color:var(--success-strong);font-weight:700;">' + bcmsBRL(nObj.val) + '</td>' +
          '<td class="num font-mono" style="color:#059669;font-weight:600;">' + liqExib + '</td>' +
          '<td style="text-align:center;"><span class="pill-status ' + sClsNe + '">' + bcmsEsc(nObj.prova || 'SIAFI') + '</span> <i class="chev" aria-hidden="true" style="margin-left:6px;">›</i></td>' +
        '</tr>';
      }
      h += '<div class="m-fin-section" style="margin-bottom:14px;"><div class="m-fin-grid">' +
        '<div class="m-fin-card"><span class="m-fin-label">Total Empenhado</span><span class="m-fin-val col-emp">' + bcmsBRL(totValNes) + '</span></div>' +
        '<div class="m-fin-card"><span class="m-fin-label">Liquidado</span><span class="m-fin-val" style="color:#059669;">' + bcmsBRL(totLiqNes) + '</span></div>' +
        '<div class="m-fin-card hero-saldo"><span class="m-fin-label">NEs Emitidas</span><span class="m-fin-val-hero">' + nesDaCel.length + '</span></div>' +
        '</div></div>';
      h += '<div class="tbl-scroll" style="max-height:280px;"><table class="det det-compact"><thead><tr><th>Número NE</th><th>Emissão</th><th>Favorecido / Credor</th><th class="num">Valor da NE</th><th class="num">Liquidado</th><th style="text-align:center;">Selo Prova Real</th></tr></thead><tbody>' + neItens + '</tbody></table></div>';
    } else {
      h += '<p class="vazio" style="padding:24px;text-align:center;color:var(--ink-muted);">Nenhum empenho emitido até o momento debitado nesta célula orçamentária.</p>';
    }
  } else {
    var liq2=c.l||0,pag=c.p||0;
    var pctP=liq2>0?Math.min(100,pag/liq2*100):0;
    h+='<div class="m-fin-section" style="margin-bottom:16px;"><div class="m-fin-grid">'
      +'<div class="m-fin-card"><span class="m-fin-label">Liquidado</span><span class="m-fin-val col-prov">'+bcmsBRL(liq2)+'</span></div>'
      +'<div class="m-fin-card"><span class="m-fin-label">Pago</span><span class="m-fin-val" style="color:#10B981;">'+bcmsBRL(pag)+'</span></div>'
      +'<div class="m-fin-card"><span class="m-fin-label">A Pagar</span><span class="m-fin-val">'+bcmsBRL(Math.max(0,liq2-pag))+'</span></div>'
      +'</div></div>';
    h+=bcmsBarra(pag,liq2,'Pago sobre o liquidado');
    h+='<p class="m-formula" style="margin-top:12px;">Pagamento é a quitação efetiva da despesa liquidada. Valores da célula <b>'+bcmsEsc(t.acao+' · PI '+t.pi+' · ND '+t.nd)+'</b> — o SIAFI não segrega pagamento por NC individual.</p>';
  }
  h+='</div>'; // close m-etapa-body
  h+='<div class="m-footer-actions-v2" style="margin-top:20px;">';
  h+='  <span class="m-footer-meta">SIAFI / Tesouro Gerencial · Detalhamento em Tela</span>';
  h+='  <button type="button" class="m-btn-pill primary" onclick="bcmsCelClose()">Fechar Janela ✕</button>';
  h+='</div>';
  h+='</div>'; // close m-content-wrap
  document.getElementById('modal-body').innerHTML=h;
}
function bcmsBarra(v,total,rot){
  var p=total>0?Math.min(100,Math.max(0,v/total*100)):0;
  return '<div class="m-barra"><div class="m-barra-t"><span>'+bcmsEsc(rot)+'</span><b>'+p.toFixed(1)+'%</b></div>'
    +'<div class="m-barra-track"><div class="m-barra-fill" style="width:'+p.toFixed(1)+'%"></div></div></div>';
}

function bcmsCel(row){
  var d=CELDATA[row.getAttribute('data-cel')];if(!d)return;
  var fonte=(d.u==='OGU'||d.u==='160')?'160 · OGU (Orçamento Geral da União)':((d.u==='FEx'||d.u==='167')?'167 · FEx (Fundo do Exército)':(d.u||'—'));
  var pctEmp = d.r > 0 ? (d.e / d.r * 100) : 0;
  var pctLiq = d.e > 0 ? ((d.l||0) / d.e * 100) : 0;
  var pctPag = (d.l||0) > 0 ? ((d.p||0) / (d.l||0) * 100) : 0;
  var statusBadge = d.d > 0.01 ?
    '<span class="m-badge-status-lg status-ok">● SALDO DISPONÍVEL: ' + bcmsBRL(d.d) + '</span>' :
    '<span class="m-badge-status-lg status-warn">● 100% EMPENHADO / ZERADO</span>';

  var h='<div class="m-accent-bar" style="background:linear-gradient(90deg, #10B981 0%, #059669 35%, #2563EB 75%, #8B5CF6 100%);"></div>';
  h+='<div class="m-content-wrap">';
  h+='<div class="m-header-v2">';
  h+='  <div class="m-header-meta-row">';
  h+='    <div style="display:flex;align-items:center;gap:8px;flex-wrap:wrap;">';
  h+='      <span class="m-badge-op">🏛️ CÉLULA ORÇAMENTÁRIA · UASG ' + bcmsEsc(d.uasg||'160304') + '</span>';
  h+='      <span class="m-badge-op" style="background:rgba(59,130,246,0.12);color:#60A5FA;border-color:rgba(59,130,246,0.3);">' + bcmsEsc(fonte) + '</span>';
  h+='    </div>';
  h+='    ' + statusBadge;
  h+='  </div>';
  h+='  <div class="m-title-row" style="padding-right:48px;">';
  h+='    <div class="m-nc-code-block">';
  h+='      <h3 id="modal-title">' + bcmsEsc(d.t) + '</h3>';
  h+='      <div class="m-sub-meta">';
  h+='        <span class="m-meta-chip">🏷️ Ação <b>' + bcmsEsc(d.acao||'—') + '</b></span>';
  h+='        <span class="m-meta-chip">📁 PI <b>' + bcmsEsc(d.pi||'—') + '</b></span>';
  h+='        <span class="m-meta-chip">📊 ND <b>' + bcmsEsc(d.nd||'—') + '</b></span>';
  h+='      </div>';
  h+='    </div>';
  h+='  </div>';
  h+='</div>';

  h+='<div class="m-fin-section">';
  h+='  <div class="m-fin-grid">';
  h+='    <div class="m-fin-card">';
  h+='      <span class="m-fin-label">Valor Recebido (Líq)</span>';
  h+='      <span class="m-fin-val col-prov">' + bcmsBRL(d.r) + '</span>';
  h+='      <span class="m-fin-sub">Dotação autorizada</span>';
  h+='    </div>';
  h+='    <div class="m-fin-card">';
  h+='      <span class="m-fin-label">Empenhado</span>';
  h+='      <span class="m-fin-val col-emp">' + bcmsBRL(d.e) + '</span>';
  h+='      <span class="m-fin-sub">' + pctEmp.toFixed(1) + '% consumido</span>';
  h+='    </div>';
  h+='    <div class="m-fin-card">';
  h+='      <span class="m-fin-label">Liquidado / Pago</span>';
  h+='      <span class="m-fin-val">' + bcmsBRL(d.l||0) + '</span>';
  h+='      <span class="m-fin-sub">Pago: ' + bcmsBRL(d.p||0) + '</span>';
  h+='    </div>';
  h+='    <div class="m-fin-card hero-saldo">';
  h+='      <span class="m-fin-label">Crédito Disponível Líquido</span>';
  h+='      <span class="m-fin-val-hero">' + bcmsBRL(d.d) + '</span>';
  h+='      <span class="m-fin-tag-hero">⚡ ' + (d.r>0 ? (d.d/d.r*100).toFixed(1) : '0.0') + '% livre para empenho</span>';
  h+='    </div>';
  h+='  </div>';
  h+='</div>';

  h+='<div class="m-pipeline-card" style="margin-bottom:20px;">';
  h+='  <div class="m-pipeline-header">Pipeline de Execução Orçamentária (Lei nº 4.320/1964)</div>';
  h+='  <div class="m-stages-grid">';
  h+='    <div class="m-stage-item">';
  h+='      <div class="m-stage-header"><span>1. Empenho</span><b>' + pctEmp.toFixed(1) + '%</b></div>';
  h+='      <div class="m-progress-track"><div class="m-progress-bar bar-emp" style="width:' + Math.min(100, pctEmp) + '%"></div></div>';
  h+='      <div class="m-stage-sub">' + bcmsBRL(d.e) + ' de ' + bcmsBRL(d.r) + '</div>';
  h+='    </div>';
  h+='    <div class="m-stage-item">';
  h+='      <div class="m-stage-header"><span>2. Liquidação</span><b>' + pctLiq.toFixed(1) + '%</b></div>';
  h+='      <div class="m-progress-track"><div class="m-progress-bar bar-liq" style="width:' + Math.min(100, pctLiq) + '%"></div></div>';
  h+='      <div class="m-stage-sub">' + bcmsBRL(d.l||0) + ' de ' + bcmsBRL(d.e) + '</div>';
  h+='    </div>';
  h+='    <div class="m-stage-item">';
  h+='      <div class="m-stage-header"><span>3. Pagamento</span><b>' + pctPag.toFixed(1) + '%</b></div>';
  h+='      <div class="m-progress-track"><div class="m-progress-bar bar-pag" style="width:' + Math.min(100, pctPag) + '%"></div></div>';
  h+='      <div class="m-stage-sub">' + bcmsBRL(d.p||0) + ' de ' + bcmsBRL(d.l||0) + '</div>';
  h+='    </div>';
  h+='  </div>';
  h+='</div>';

  h+='<div class="m-class-grid" style="margin-bottom:20px;">';
  h+='  <div class="m-class-card"><span class="m-class-label">Plano Interno (PI)</span><span class="m-class-code">' + bcmsEsc(d.pi||'—') + '</span><span class="m-class-desc">' + bcmsEsc(d.pinome||'Sem denominação cadastrada') + '</span></div>';
  h+='  <div class="m-class-card"><span class="m-class-label">Natureza da Despesa (ND)</span><span class="m-class-code">' + bcmsEsc(d.nd||'—') + '</span><span class="m-class-desc">' + bcmsEsc(d.ndnome||'Sem denominação cadastrada') + '</span></div>';
  h+='  <div class="m-class-card"><span class="m-class-label">Ação Orçamentária</span><span class="m-class-code">' + bcmsEsc(d.acao||'—') + '</span><span class="m-class-desc">Ação Governamental LOA 2026</span></div>';
  h+='  <div class="m-class-card"><span class="m-class-label">Fonte de Recursos</span><span class="m-class-code">' + bcmsEsc(d.u||'—') + '</span><span class="m-class-desc">' + bcmsEsc(fonte) + '</span></div>';
  h+='</div>';

  var nq=d.ncs.filter(function(n){return n[0];}).length;
  h+='<div class="m-pipeline-header" style="margin-bottom:10px;">Notas de Crédito da Célula ('+nq+')</div>';
  var itens='';
  d.ncs.forEach(function(n){
    if(!n[0])return;
    var neg=n[2]<0;
    var meta=[];
    if(n[4]) meta.push('Emitente '+bcmsEsc(n[4]));
    if(n[1]) meta.push(bcmsEsc(n[1]));
    if(n[5]) meta.push('em '+bcmsEsc(n[5]));
    
    var linkNC = '';
    if(typeof HISTDATA !== 'undefined' && HISTDATA && HISTDATA.items){
      for(var k=0; k<HISTDATA.items.length; k++){
        if(HISTDATA.items[k].nc === n[0]){
          linkNC = ' <button type="button" class="m-btn-pill" style="padding:2px 8px;font-size:0.7rem;margin-left:6px;" onclick="bcmsDetalheNC(\'' + HISTDATA.items[k].hid + '\')">🔍 Detalhar</button>';
          break;
        }
      }
    }

    var badgePrazoNC = '';
    if(n[6] && n[6].txt){
      badgePrazoNC = ' <span class="chip-prazo chip-prazo-' + n[6].urgencia + '" style="font-size:0.65rem;padding:1px 6px;">' + bcmsEsc(n[6].txt) + '</span>';
    }
    itens+='<div class="m-nc" style="margin-bottom:8px;"><div class="m-nc-h"><span class="m-nc-num">'+bcmsEsc(n[0])+linkNC+badgePrazoNC+'</span><span class="m-nc-val'+(neg?' neg':'')+'">'+bcmsBRL(n[2])+'</span></div>';
    if(meta.length) itens+='<div class="m-nc-op">'+meta.join(' · ')+'</div>';
    if(n[3]) itens+='<div class="m-nc-desc">'+bcmsEsc(n[3])+'</div>';
    itens+='</div>';
  });
  h+='<div class="m-ncs" style="margin-bottom:20px;">'+(itens||'<p class="vazio">Sem notas de crédito para detalhar.</p>')+'</div>';

  var nesDaCel = [];
  if(typeof EMPENHODATA !== 'undefined' && EMPENHODATA && EMPENHODATA.nes){
    var isGenerica = (d.nd && (d.nd.endsWith('00') || d.nd.endsWith('0000')));
    for(var idxNe = 0; idxNe < EMPENHODATA.nes.length; idxNe++){
      var neCand = EMPENHODATA.nes[idxNe];
      var matchND = isGenerica ? (neCand.nd && d.nd && neCand.nd.slice(0,4) === d.nd.slice(0,4)) : (neCand.nd === d.nd);
      var matchAcao = (!d.acao || !neCand.acao || neCand.acao === d.acao);
      if((neCand.ug === d.uasg || !d.uasg) && neCand.pi === d.pi && matchND && matchAcao){
        nesDaCel.push(neCand);
      }
    }
  }

  if(nesDaCel.length > 0){
    var neItens = '';
    var totValNes = 0;
    var totLiqNes = 0;
    for(var ki = 0; ki < nesDaCel.length; ki++){
      var nObj = nesDaCel[ki];
      totValNes += (nObj.val || 0);
      totLiqNes += (nObj.ne_liq || 0);
      var sClsNe = (nObj.prova_slug === 'ok' ? 'status-disp' : (nObj.prova_slug === 'info' ? 'status-parcial' : (nObj.prova_slug === 'danger' ? 'status-canc' : 'status-canc')));
      var liqExib = (nObj.ne_liq > 0.005 ? bcmsBRL(nObj.ne_liq) : '<span style="color:var(--ink-soft);">R$ 0,00</span>');
      neItens += '<tr class="cel-row" tabindex="0" role="button" onclick="bcmsDetalheNE(\'' + bcmsEsc(nObj.ne) + '\')" onkeydown="if(event.key===\'Enter\'||event.key===\' \'){event.preventDefault();bcmsDetalheNE(\'' + bcmsEsc(nObj.ne) + '\');}" title="Clique na linha para ver a ficha cadastral da NE ' + bcmsEsc(nObj.ne) + '">' +
        '<td class="mono2 font-bold"><a href="javascript:void(0)" onclick="event.stopPropagation();bcmsDetalheNE(\'' + bcmsEsc(nObj.ne) + '\')" class="link-drill" title="Abrir ficha cadastral da NE">' + bcmsEsc(nObj.ne) + '</a></td>' +
        '<td class="mono2">' + bcmsEsc(nObj.dia || '—') + '</td>' +
        '<td title="' + bcmsEsc(nObj.fav) + '"><a href="javascript:void(0)" onclick="event.stopPropagation();bcmsDetalheFornecedor(\'' + bcmsEsc(nObj.fav) + '\')" class="link-drill" style="color:var(--ink);">' + bcmsEsc(nObj.fav ? (nObj.fav.length > 25 ? nObj.fav.slice(0, 25) + '…' : nObj.fav) : '—') + '</a></td>' +
        '<td class="num font-mono" style="color:var(--success-strong);font-weight:700;">' + bcmsBRL(nObj.val) + '</td>' +
        '<td class="num font-mono" style="color:#059669;font-weight:600;">' + liqExib + '</td>' +
        '<td style="text-align:center;"><span class="pill-status ' + sClsNe + '">' + bcmsEsc(nObj.prova || 'SIAFI') + '</span> <i class="chev" aria-hidden="true" style="margin-left:6px;">›</i></td>' +
      '</tr>';
    }
    h += '<div class="m-pipeline-header" style="margin-bottom:10px;">Notas de Empenho Emitidas da Célula (' + nesDaCel.length + ' NEs · ' + bcmsBRL(totValNes) + (totLiqNes > 0 ? ' · Liquidado ' + bcmsBRL(totLiqNes) : '') + ')</div>';
    h += '<div class="tbl-scroll" style="max-height:260px;margin-bottom:20px;"><table class="det det-compact"><thead><tr><th>Número NE</th><th>Emissão</th><th>Favorecido / Credor</th><th class="num">Valor da NE</th><th class="num">Liquidado</th><th style="text-align:center;">Selo Prova Real</th></tr></thead><tbody>' + neItens + '</tbody></table></div>';
  }

  h+='<div class="m-footer-actions-v2">';
  h+='  <span class="m-footer-meta">SIAFI / Tesouro Gerencial · ' + nq + ' NC(s) · ' + nesDaCel.length + ' NE(s) vinculada(s)</span>';
  h+='  <button type="button" class="m-btn-pill primary" onclick="bcmsCelClose()">Fechar Janela ✕</button>';
  h+='</div>';
  h+='</div>';

  document.getElementById('modal-body').innerHTML=h;
  var m=document.getElementById('modal');
  m.classList.add('open');
  m.setAttribute('aria-hidden','false');
  var x=document.querySelector('.modal-x');
  if(x) x.focus();
}

function bcmsDay(row){
  var d=DAYDATA[row.getAttribute('data-day')];if(!d)return;
  var h='<div class="m-accent-bar" style="background:linear-gradient(90deg, #3B82F6 0%, #2563EB 50%, #10B981 100%);"></div>';
  h+='<div class="m-content-wrap">';
  h+='<div class="m-header-v2">';
  h+='  <div class="m-header-meta-row">';
  h+='    <span class="m-badge-op" style="background:rgba(59,130,246,0.12);color:#93C5FD;border-color:rgba(59,130,246,0.3);">📅 CRONOLOGIA DIÁRIA DO CRÉDITO</span>';
  h+='    <span class="m-badge-status-lg status-info">● ' + d.n + ' NOTA' + (d.n===1?'':'S') + ' DE CRÉDITO</span>';
  h+='  </div>';
  h+='  <div class="m-title-row" style="padding-right:48px;">';
  h+='    <div class="m-nc-code-block">';
  h+='      <h3 id="modal-title">Movimentação de ' + bcmsEsc(d.d) + '</h3>';
  h+='      <div class="m-sub-meta">';
  h+='        <span class="m-meta-chip">Entradas: <b style="color:#34D399;">+' + bcmsBRL(d.rec) + '</b></span>';
  h+='        <span class="m-meta-chip">Reduções: <b style="color:#F87171;">-' + bcmsBRL(d.red) + '</b></span>';
  h+='      </div>';
  h+='    </div>';
  h+='  </div>';
  h+='</div>';

  h+='<div class="m-fin-section">';
  h+='  <div class="m-fin-grid">';
  h+='    <div class="m-fin-card">';
  h+='      <span class="m-fin-label">Quantidade de Notas</span>';
  h+='      <span class="m-fin-val">' + d.n + '</span>';
  h+='      <span class="m-fin-sub">Lançamentos no dia</span>';
  h+='    </div>';
  h+='    <div class="m-fin-card">';
  h+='      <span class="m-fin-label">Total Recebido (+)</span>';
  h+='      <span class="m-fin-val col-prov">+' + bcmsBRL(d.rec) + '</span>';
  h+='      <span class="m-fin-sub">Novos créditos</span>';
  h+='    </div>';
  h+='    <div class="m-fin-card">';
  h+='      <span class="m-fin-label">Total Reduções (−)</span>';
  h+='      <span class="m-fin-val col-emp">-' + bcmsBRL(d.red) + '</span>';
  h+='      <span class="m-fin-sub">Anulações / recolhimentos</span>';
  h+='    </div>';
  h+='    <div class="m-fin-card hero-saldo">';
  h+='      <span class="m-fin-label">Resultado Líquido do Dia</span>';
  h+='      <span class="m-fin-val-hero">' + bcmsBRL(d.liq) + '</span>';
  h+='      <span class="m-fin-tag-hero">⚡ Movimentação líquida</span>';
  h+='    </div>';
  h+='  </div>';
  h+='</div>';

  h+='<div class="m-pipeline-header" style="margin-bottom:10px;">Notas de crédito do dia ('+d.ncs.length+')</div>';
  var itens='';
  d.ncs.forEach(function(n){
    var neg=n[3]<0;
    var linkNC = '';
    if(typeof HISTDATA !== 'undefined' && HISTDATA && HISTDATA.items){
      for(var k=0; k<HISTDATA.items.length; k++){
        if(HISTDATA.items[k].nc === n[0]){
          linkNC = ' <button type="button" class="m-btn-pill" style="padding:2px 8px;font-size:0.7rem;margin-left:6px;" onclick="bcmsDetalheNC(\'' + HISTDATA.items[k].hid + '\')">🔍 Detalhar</button>';
          break;
        }
      }
    }

    itens+='<div class="m-nc" style="margin-bottom:8px;"><div class="m-nc-h"><span class="m-nc-num">'+bcmsEsc(n[0])+' <span class="pill-fonte">'+bcmsEsc(n[1])+'</span>' + linkNC + '</span><span class="m-nc-val'+(neg?' neg':'')+'">'+bcmsBRL(n[3])+'</span></div>';
    if(n[2]) itens+='<div class="m-nc-op">'+bcmsEsc(n[2])+'</div>';
    if(n[4]) itens+='<div class="m-nc-desc">'+bcmsEsc(n[4])+'</div>';
    itens+='</div>';
  });
  h+='<div class="m-ncs" style="margin-bottom:20px;">'+(itens||'<p class="vazio">Sem NC neste dia.</p>')+'</div>';

  h+='<div class="m-footer-actions-v2">';
  h+='  <span class="m-footer-meta">SIAFI / Tesouro Gerencial · Movimentação em ' + bcmsEsc(d.d) + '</span>';
  h+='  <button type="button" class="m-btn-pill primary" onclick="bcmsCelClose()">Fechar Janela ✕</button>';
  h+='</div>';
  h+='</div>';

  document.getElementById('modal-body').innerHTML=h;
  var m=document.getElementById('modal');
  m.classList.add('open');
  m.setAttribute('aria-hidden','false');
  var x=document.querySelector('.modal-x');
  if(x) x.focus();
}

var bcmsLastFocus = null;
document.addEventListener('focusin', function(e){
  var m = document.getElementById('modal');
  if(m && !m.classList.contains('open') && e.target && e.target.closest && !e.target.closest('#modal')){
    bcmsLastFocus = e.target;
  }
}, true);

function bcmsCelClose(){
  var m=document.getElementById('modal');
  if(m){ m.classList.remove('open'); m.setAttribute('aria-hidden','true'); }
  if(typeof BCMS_MODAL_STACK !== 'undefined'){ BCMS_MODAL_STACK = []; }
  if(bcmsLastFocus && document.contains(bcmsLastFocus) && typeof bcmsLastFocus.focus==='function'){
    bcmsLastFocus.focus();
  }
}

document.addEventListener('keydown', function(e){
  var m = document.getElementById('modal');
  var modalOpen = m && m.classList.contains('open');
  if(e.key==='Escape'){ bcmsCelClose(); return; }
  if(e.key==='Tab' && modalOpen){
    var focusables = m.querySelectorAll('button, [href], input, select, textarea, [tabindex]:not([tabindex="-1"])');
    if(!focusables.length) return;
    var first = focusables[0], last = focusables[focusables.length-1];
    if(e.shiftKey && document.activeElement===first){ e.preventDefault(); last.focus(); }
    else if(!e.shiftKey && document.activeElement===last){ e.preventDefault(); first.focus(); }
  }
});

/* ==========================================================================
   INDICADOR DE ROLAGEM HORIZONTAL DAS TABELAS (mobile)
   Marca cada .tbl-scroll com can-scroll-left/can-scroll-right conforme a
   posicao de rolagem, para a sombra interna definida no CSS aparecer so
   quando ha conteudo escondido para aquele lado.
   ========================================================================== */
function bcmsUpdateScrollFade(el){
  if(!el || !el.classList || !el.classList.contains('tbl-scroll')) return;
  if(el.scrollWidth <= el.clientWidth + 1){
    el.classList.remove('can-scroll-left', 'can-scroll-right');
    return;
  }
  el.classList.toggle('can-scroll-left', el.scrollLeft > 4);
  el.classList.toggle('can-scroll-right', el.scrollLeft < (el.scrollWidth - el.clientWidth - 4));
}
function bcmsRefreshScrollFades(){
  document.querySelectorAll('.tbl-scroll').forEach(bcmsUpdateScrollFade);
}
document.addEventListener('scroll', function(e){
  bcmsUpdateScrollFade(e.target);
}, true);
window.addEventListener('resize', bcmsRefreshScrollFades);
window.addEventListener('load', bcmsRefreshScrollFades);
if(document.readyState === 'complete' || document.readyState === 'interactive'){
  setTimeout(bcmsRefreshScrollFades, 0);
}
new MutationObserver(function(){
  clearTimeout(window._bcmsScrollFadeTimer);
  window._bcmsScrollFadeTimer = setTimeout(bcmsRefreshScrollFades, 80);
}).observe(document.body, {childList: true, subtree: true});

/* ==========================================================================
   HISTÓRICO CONSOLIDADO DE NOTAS DE CRÉDITO & DRILL-DOWN MODAL
   ========================================================================== */
var HIST_PAGE = 1;
var HIST_PAGE_SIZE = 50;
var HIST_FILTERED = [];
var HIST_SORT_COL = 'dt';
var HIST_SORT_DIR = 'desc';
var HIST_INITIALIZED = false;

function bcmsGetHistItems(){
  if(typeof HISTDATA === 'undefined' || !HISTDATA) return [];
  if(Array.isArray(HISTDATA.items)) return HISTDATA.items;
  if(Array.isArray(HISTDATA)) return HISTDATA;
  if(HISTDATA.by_id) return Object.values(HISTDATA.by_id);
  return Object.values(HISTDATA);
}

function bcmsInitHistorico(){
  var raw = bcmsGetHistItems();
  if(!raw || !raw.length) return;
  HIST_FILTERED = raw.slice();
  bcmsSortFilteredArray();
  bcmsAtualizaKPIs(HIST_FILTERED);
  bcmsRenderHistorico(1);
  HIST_INITIALIZED = true;
}

function bcmsSortFilteredArray(){
  var col = HIST_SORT_COL;
  var dir = HIST_SORT_DIR;
  HIST_FILTERED.sort(function(a, b){
    var va = a[col], vb = b[col];
    if(col === 'prov' || col === 'cred' || col === 'emp' || col === 'liq' || col === 'pag'){
      va = parseFloat(va) || 0;
      vb = parseFloat(vb) || 0;
    } else if(col === 'fav'){
      va = a.om_sigla || a.fav_nome || '';
      vb = b.om_sigla || b.fav_nome || '';
    } else if(col === 'emit'){
      va = a.emit_nome || a.emit_cod || '';
      vb = b.emit_nome || b.emit_cod || '';
    } else if(col === 'ptres'){
      va = (a.ptres || '') + ' ' + (a.nd || '');
      vb = (b.ptres || '') + ' ' + (b.nd || '');
    } else {
      va = String(va || '').toLowerCase();
      vb = String(vb || '').toLowerCase();
    }
    if(va < vb) return dir === 'asc' ? -1 : 1;
    if(va > vb) return dir === 'asc' ? 1 : -1;
    return 0;
  });
}

function bcmsSortHistorico(col, th){
  if(HIST_SORT_COL === col){
    HIST_SORT_DIR = (HIST_SORT_DIR === 'asc') ? 'desc' : 'asc';
  } else {
    HIST_SORT_COL = col;
    HIST_SORT_DIR = (col === 'dt' || col === 'prov' || col === 'cred') ? 'desc' : 'asc';
  }
  var thead = th.closest('thead');
  if(thead){
    thead.querySelectorAll('th').forEach(function(h){
      h.setAttribute('aria-sort', 'none');
      var s = h.querySelector('.sort');
      if(s) s.textContent = '';
    });
    th.setAttribute('aria-sort', HIST_SORT_DIR === 'asc' ? 'ascending' : 'descending');
    var s = th.querySelector('.sort');
    if(s) s.textContent = HIST_SORT_DIR === 'asc' ? ' ▲' : ' ▼';
  }
  bcmsSortFilteredArray();
  bcmsRenderHistorico(HIST_PAGE);
}

var BCMS_UASG_TO_OM = (typeof BCMS_UASG_TO_OM !== 'undefined') ? BCMS_UASG_TO_OM : {
  '160329': 'BCMS', '167329': 'BCMS',
  '160238': 'Ba Ap Log', '167238': 'Ba Ap Log',
  '160246': 'D C Mun', '167246': 'D C Mun',
  '160304': 'BMSA', '167304': 'BMSA',
  '160307': '1º D Sup', '167307': '1º D Sup',
  '160321': 'ECT', '167321': 'ECT'
};

function bcmsFiltraHistorico(){
  var raw = bcmsGetHistItems();
  if(!raw || !raw.length) return;
  var v = function(id){ var e = document.getElementById(id); return e ? e.value.trim() : ''; };
  var fOm = v('flt-hist-om');
  var fPer = v('flt-hist-periodo');
  var fFonte = v('flt-hist-fonte');
  var fPtres = v('flt-hist-ptres');
  var fFaixa = v('flt-hist-faixa');
  var q = v('flt-hist-busca') || '';

  HIST_FILTERED = raw.filter(function(it){
    if(fOm){
      var matchOm = (it.om_sigla === fOm || it.fav_cod === fOm || (BCMS_UASG_TO_OM && BCMS_UASG_TO_OM[it.fav_cod] === fOm));
      if(!matchOm) return false;
    }
    if(fPer){
      if(fPer.startsWith('T')){
        if(it.tri !== fPer) return false;
      } else {
        if(it.mes !== fPer) return false;
      }
    }
    if(fFonte && it.fonte !== fFonte) return false;
    if(fPtres && it.ptres !== fPtres && it.acao !== fPtres) return false;
    if(fFaixa){
      if(fFaixa === 'saldo_pos' && it.cred <= 0.01) return false;
      if(fFaixa === 'parcial' && (it.status_slug !== 'parcial')) return false;
      if(fFaixa === 'zerada' && (it.cred > 0.01 || it.status_slug === 'canc')) return false;
      if(fFaixa === 'canc' && it.status_slug !== 'canc') return false;
    }
    if(q){
      var hay = it.search_blob || [it.nc, it.obj, it.pi, it.pi_desc, it.fav_nome, it.om_sigla, it.emit_nome, it.emit_cod, it.fav_cod, it.ptres, it.nd, it.nd_desc, it.op].join(' ');
      if(!bcmsMatchQuery(hay, q)) return false;
    }
    return true;
  });

  bcmsSortFilteredArray();
  bcmsAtualizaKPIs(HIST_FILTERED);
  bcmsRenderHistorico(1);
}

function bcmsAtualizaKPIs(list){
  var total = list.length;
  var distinctSet = {};
  var totProv = 0, totEmp = 0, totCred = 0;
  for(var i = 0; i < list.length; i++){
    var it = list[i];
    distinctSet[it.nc] = true;
    totProv += it.prov;
    totEmp += it.emp;
    totCred += it.cred;
  }
  var distinctCount = Object.keys(distinctSet).length;

  var k1 = document.getElementById('kpi-hist-total');
  if(k1) k1.textContent = distinctCount.toLocaleString('pt-BR');

  var k2 = document.getElementById('kpi-hist-prov');
  if(k2) k2.textContent = bcmsBRL(totProv);

  var k3 = document.getElementById('kpi-hist-emp');
  if(k3) k3.textContent = bcmsBRL(totEmp);

  var k4 = document.getElementById('kpi-hist-cred');
  if(k4) k4.textContent = bcmsBRL(totCred);

  var badge = document.getElementById('cnt-hist-ncs');
  if(badge){
    var totalGlobal = (HISTDATA && HISTDATA.items) ? HISTDATA.items.length : total;
    var ativo = (total !== totalGlobal);
    badge.textContent = (ativo ? 'Filtrado: ' : 'Exibindo ') + total + ' de ' + totalGlobal + ' Notas de Crédito (' + distinctCount + ' distintas)';
  }

  /* tfoot */
  var tfLabel = document.getElementById('tf-hist-label');
  if(tfLabel) tfLabel.textContent = (total !== (HISTDATA && HISTDATA.items ? HISTDATA.items.length : total) ? 'FILTRADO · ' : 'TOTAL · ') + total + ' Nota(s) de Crédito no histórico';
  var tfProv = document.getElementById('tf-hist-prov');
  if(tfProv) tfProv.textContent = bcmsBRL(totProv);
  var tfCred = document.getElementById('tf-hist-cred');
  if(tfCred) tfCred.textContent = bcmsBRL(totCred);

  /* chip de resumo dos filtros */
  var v = function(id){ var e = document.getElementById(id); return e ? e.value.trim() : ''; };
  var fOm = v('flt-hist-om');
  var fPer = v('flt-hist-periodo');
  var fFonte = v('flt-hist-fonte');
  var fPtres = v('flt-hist-ptres');
  var fFaixa = v('flt-hist-faixa');
  var q = v('flt-hist-busca');

  var res = document.getElementById('flt-hist-res');
  if(res){
    var pk = [];
    if(fOm) pk.push(fOm);
    if(fFonte) pk.push('Fonte ' + fFonte);
    if(fPtres) pk.push('Ação ' + fPtres);
    if(fPer) pk.push(fPer);
    if(fFaixa) pk.push({saldo_pos:'Com Saldo',parcial:'Parcial',zerada:'Zerada',canc:'Cancelada'}[fFaixa] || fFaixa);
    if(q) pk.push('“' + q + '”');
    res.textContent = pk.length ? (pk.join(' · ') + ' — ' + bcmsBRL(totCred)) : '';
    res.className = 'flt-resumo' + (pk.length ? ' on' : '');
  }
}

function bcmsLimpaFiltrosHistorico(){
  ['flt-hist-om','flt-hist-periodo','flt-hist-fonte','flt-hist-ptres','flt-hist-faixa'].forEach(function(id){
    var el = document.getElementById(id);
    if(el) el.value = '';
  });
  var b = document.getElementById('flt-hist-busca');
  if(b) b.value = '';
  bcmsFiltraHistorico();
  bcmsToast('Filtros do histórico redefinidos.');
}

function bcmsRenderHistorico(page){
  HIST_PAGE = page;
  var total = HIST_FILTERED.length;
  var totalPages = Math.max(1, Math.ceil(total / HIST_PAGE_SIZE));
  if(HIST_PAGE > totalPages) HIST_PAGE = totalPages;
  if(HIST_PAGE < 1) HIST_PAGE = 1;

  var start = (HIST_PAGE - 1) * HIST_PAGE_SIZE;
  var end = Math.min(start + HIST_PAGE_SIZE, total);
  var pageItems = HIST_FILTERED.slice(start, end);

  var tbody = document.getElementById('tbody-hist-ncs');
  if(!tbody) return;

  var qEl = document.getElementById('flt-hist-busca');
  var q = qEl ? qEl.value.trim() : '';

  if(pageItems.length === 0){
    tbody.innerHTML = '<tr><td colspan="10" style="text-align:center;padding:48px 16px;color:var(--ink-muted);"><span style="font-size:2rem;display:block;margin-bottom:8px;">🔍</span>Nenhuma Nota de Crédito encontrada para os filtros selecionados.<br><button type="button" class="flt-limpa" style="margin-top:12px;" onclick="bcmsLimpaFiltrosHistorico()">✕ Limpar Filtros</button></td></tr>';
  } else {
    var rowsHtml = '';
    for(var i = 0; i < pageItems.length; i++){
      var item = pageItems[i];
      var statusCls = 'status-' + item.status_slug;
      var emitNomeCurto = (item.emit_nome && item.emit_nome.length > 22) ? item.emit_nome.substring(0, 22) + '…' : (item.emit_nome || '—');
      var descCompleta = item.obj || '';
      var descHtml = bcmsSmartSnippet(descCompleta, q, 118, '');
      var ncFull = String(item.nc || '');
      var mNc = ncFull.match(/NC(\d+)$/);
      var ncLbl = mNc ? ('<span class="nc-num">NC ' + mNc[1] + '</span> <span class="nc-ug">· ' + bcmsEsc(ncFull.substring(0,6)) + '</span>') : ('<span class="nc-num">' + bcmsEsc(ncFull) + '</span>');
      var acaoNd = (item.ptres && item.nd) ? (item.ptres + ' · ' + item.nd) : (item.ptres || item.nd || '—');

      rowsHtml += '<tr class="cel-row" data-hid="' + bcmsEsc(item.hid) + '" tabindex="0" role="button" onclick="bcmsDetalheNC(\'' + bcmsEsc(item.hid) + '\')" '
        + 'title="Clique para abrir o detalhamento completo da NC ' + bcmsEsc(ncFull) + '" '
        + 'onkeydown="if(event.key===\'Enter\'||event.key===\' \'){event.preventDefault();bcmsDetalheNC(\'' + bcmsEsc(item.hid) + '\')}">'
        + '<td><span class="pill-fonte">' + bcmsEsc(item.fonte) + '</span></td>'
        + '<td class="mono2" title="' + bcmsEsc(ncFull) + '">' + ncLbl + '</td>'
        + '<td title="' + bcmsEsc(item.fav_nome) + '"><span class="ug-pill fav">' + bcmsEsc(item.fav_cod) + '</span> <b>' + bcmsEsc(item.om_sigla) + '</b></td>'
        + '<td class="mono2">' + bcmsEsc(acaoNd) + '</td>'
        + '<td class="obj" title="' + bcmsEsc(descCompleta) + '" data-full-desc="' + bcmsEsc(descCompleta) + '">' + descHtml + '</td>'
        + '<td title="' + bcmsEsc(item.emit_nome) + '"><span class="ug-pill emit">' + bcmsEsc(item.emit_cod) + '</span> <small>' + bcmsEsc(emitNomeCurto) + '</small></td>'
        + '<td class="mono2">' + bcmsEsc(item.dia || '—') + '</td>'
        + '<td class="num" data-sort="' + item.prov.toFixed(2) + '">' + bcmsBRL(item.prov) + '</td>'
        + '<td class="num anchor" data-sort="' + item.cred.toFixed(2) + '">' + bcmsBRL(item.cred) + '</td>'
        + '<td class="num"><span class="pill-status ' + statusCls + '">' + bcmsEsc(item.status) + '</span><i class="chev" aria-hidden="true">›</i></td>'
        + '</tr>';
    }
    tbody.innerHTML = rowsHtml;
  }

  var pagInfo = document.getElementById('pag-info-txt');
  if(pagInfo){
    if(total === 0){
      pagInfo.textContent = 'Página 0 de 0 (0 registros)';
    } else {
      pagInfo.textContent = 'Página ' + HIST_PAGE + ' de ' + totalPages + ' (Exibindo ' + (start + 1) + '–' + end + ' de ' + total + ')';
    }
  }

  var btnAnt = document.getElementById('btn-pag-ant');
  if(btnAnt) btnAnt.disabled = (HIST_PAGE <= 1);
  var btnProx = document.getElementById('btn-pag-prox');
  if(btnProx) btnProx.disabled = (HIST_PAGE >= totalPages);
}

function bcmsPaginaHistorico(delta){
  var novaPagina = HIST_PAGE + delta;
  bcmsRenderHistorico(novaPagina);
  var scrollCont = document.getElementById('scroll-hist-ncs');
  if(scrollCont) scrollCont.scrollIntoView({behavior:'smooth', block:'nearest'});
}

function bcmsDetalheNC(hid){
  var item = null;
  if(typeof HISTDATA !== 'undefined' && HISTDATA){
    if(HISTDATA.by_id && HISTDATA.by_id[hid]){
      item = HISTDATA.by_id[hid];
    } else if(HISTDATA[hid]){
      item = HISTDATA[hid];
    } else {
      var all = bcmsGetHistItems();
      for(var i = 0; i < all.length; i++){
        if(all[i].hid === hid || all[i].nc === hid){
          item = all[i];
          break;
        }
      }
    }
  }

  if(!item && typeof NCDATA !== 'undefined' && NCDATA && NCDATA[hid]){
    var ndo = NCDATA[hid];
    item = {
      hid: ndo.nc,
      nc: ndo.nc,
      op: ndo.op || 'DESCENTRALIZACAO DE CREDITO',
      dia: ndo.dia || '—',
      dias: null,
      status: (ndo.val > 0 ? 'Disponível' : 'Consumido'),
      status_slug: (ndo.val > 0 ? 'ok' : 'danger'),
      emit_cod: '160073',
      emit_nome: 'DIRETORIA DE GESTAO ORCAMENTARIA - GESTOR',
      fav_cod: '160329',
      fav_nome: 'BCMS · OGU',
      om_sigla: 'BCMS',
      ptres: ndo.acao || '—',
      acao_desc: 'Ação ' + (ndo.acao || '—'),
      fonte: ndo.u || 'OGU',
      nd: ndo.nd || '—',
      nd_desc: ndo.ndn || 'Natureza de Despesa',
      pi: ndo.pi || '—',
      pi_desc: 'Plano Interno',
      prov: ndo.val || 0,
      bloq: 0,
      emp: 0,
      liq: 0,
      pag: 0,
      cred: ndo.val || 0,
      obj: ndo.obj || ''
    };
  }
  if(!item) return;
  if(typeof bcmsModalPush === 'function') bcmsModalPush(function(){ bcmsDetalheNC(hid); });

  var prov = item.prov || 0;
  var bloq = item.bloq || 0;
  var emp = item.emp || 0;
  var liq = item.liq || 0;
  var pag = item.pag || 0;
  var cred = item.cred || 0;

  var pEmp = prov > 0 ? (emp / prov * 100) : 0;
  var pCred = prov > 0 ? (cred / prov * 100) : 0;
  var pLiq = emp > 0 ? (liq / emp * 100) : 0;
  var pPag = liq > 0 ? (pag / liq * 100) : 0;

  var omSigla = item.om_sigla || 'BCMS';
  var omAccent = '#2563EB';
  if(omSigla === 'BCMS') omAccent = '#DC2626';
  else if(omSigla === 'Ba Ap Log') omAccent = '#2563EB';
  else if(omSigla === 'D C Mun') omAccent = '#0284C7';
  else if(omSigla === 'BMSA') omAccent = '#7C3AED';
  else if(omSigla.indexOf('1') !== -1 || omSigla.indexOf('Sup') !== -1) omAccent = '#059669';
  else if(omSigla === 'ECT') omAccent = '#D97706';

  var barGrad = 'linear-gradient(90deg, ' + omAccent + ' 0%, #10B981 50%, #2563EB 100%)';
  var badgeOp = '<span class="m-badge-op" style="color:' + omAccent + ';background:rgba(255,255,255,0.06);border-color:' + omAccent + '66;">🏛️ ' + bcmsEsc(omSigla) + ' · EXERCÍCIO 2026</span>';

  var statusBadge = '';
  if(item.is_det || item.status_slug === 'info'){
    statusBadge = '<span class="m-badge-status-lg" style="background:rgba(59,130,246,0.15);color:#2563EB;border:1px solid rgba(59,130,246,0.35);">🔄 DETALHAMENTO DE ND' + (item.nd_troca ? ' (' + bcmsEsc(item.nd_troca) + ')' : '') + '</span>';
  } else if(item.status_slug === 'warn' || (cred > 0.01 && emp > 0.01)){
    statusBadge = '<span class="m-badge-status-lg status-warn">● PARCIALMENTE EXECUTADA</span>';
  } else if(cred > 0.01){
    statusBadge = '<span class="m-badge-status-lg status-ok">● DISPONÍVEL INTEGRAL</span>';
  } else if(item.prov <= 0.01){
    statusBadge = '<span class="m-badge-status-lg" style="background:rgba(239,68,68,0.12);color:#EF4444;border:1px solid rgba(239,68,68,0.3);">● CANCELADA / ANULADA</span>';
  } else {
    statusBadge = '<span class="m-badge-status-lg status-warn">● 100% EMPENHADO / EXECUTADO</span>';
  }

  var fonteExtenso = (item.fonte === 'OGU' || item.fonte === '160') ? '160 · Orçamento Geral da União (OGU)' : ((item.fonte === 'FEx' || item.fonte === '167') ? '167 · Fundo do Exército (FEx)' : item.fonte);

  var h = '';
  h += '<div class="m-accent-bar" style="background:' + barGrad + ';"></div>';
  h += '<div class="m-content-wrap">';

  /* Cabeçalho Executivo */
  h += '  <div class="m-header-v2">';
  h += '    <div class="m-header-meta-row" style="padding-right:48px;">';
  h += '      ' + badgeOp;
  h += '      ' + statusBadge;
  h += '    </div>';
  h += '    <div class="m-title-row" style="padding-right:48px;">';
  h += '      <div class="m-nc-code-block">';
  h += '        <h3 id="modal-title">Nota de Crédito ' + bcmsEsc(item.nc) + '</h3>';
  h += '      </div>';
  h += '      <button type="button" class="m-btn-pill" onclick="bcmsCopiarNC(\'' + bcmsEsc(item.nc) + '\', this)" title="Copiar número da NC">';
  h += '        <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><rect x="9" y="9" width="13" height="13" rx="2"></rect><path d="M5 15H4a2 2 0 0 1-2-2V4a2 2 0 0 1 2-2h9a2 2 0 0 1 2 2v1"></path></svg> Copiar NC';
  h += '      </button>';
  h += '    </div>';
  h += '    <div class="m-sub-meta">';
  h += '      <span class="m-meta-chip">⚙️ ' + bcmsEsc(item.op || 'DESCENTRALIZACAO DE CREDITO') + '</span>';
  h += '      <span class="m-meta-chip">📅 Emissão: <b>' + bcmsEsc(item.dia || '—') + '</b>' + (item.dias !== null && item.dias !== undefined ? ' (' + item.dias + ' dias)' : '') + '</span>';
  h += '      <span class="m-meta-chip">🏛️ Exercício Financeiro 2026</span>';
  h += '    </div>';
  h += '  </div>';

  /* Seção 1: Balanço Financeiro */
  h += '  <div class="m-fin-section">';
  h += '    <div class="m-fin-grid">';
  h += '      <div class="m-fin-card">';
  h += '        <span class="m-fin-label">Valor Original (Recebido)</span>';
  h += '        <span class="m-fin-val col-prov">' + bcmsBRL(prov) + '</span>';
  h += '        <span class="m-fin-sub">Dotação integral descentralizada</span>';
  h += '      </div>';
  h += '      <div class="m-fin-card">';
  h += '        <span class="m-fin-label">Bloqueado / Pré-Empenho</span>';
  h += '        <span class="m-fin-val">' + bcmsBRL(bloq) + '</span>';
  h += '        <span class="m-fin-sub">Reserva de crédito orçamentário</span>';
  h += '      </div>';
  h += '      <div class="m-fin-card">';
  h += '        <span class="m-fin-label">Executado (Empenhado)</span>';
  h += '        <span class="m-fin-val col-emp">' + bcmsBRL(emp) + '</span>';
  h += '        <span class="m-fin-sub">' + pEmp.toFixed(1) + '% consumido da dotação</span>';
  h += '      </div>';
  h += '      <div class="m-fin-card hero-saldo">';
  h += '        <span class="m-fin-label" style="color:#10B981;">Saldo Disponível em Tela</span>';
  h += '        <span class="m-fin-val-hero">' + bcmsBRL(cred) + '</span>';
  h += '        <span class="m-fin-tag-hero">✓ ' + pCred.toFixed(1) + '% remanescente líquido</span>';
  h += '      </div>';
  h += '    </div>';

  /* Pipeline 3 Estágios */
  h += '    <div class="m-pipeline-card">';
  h += '      <div class="m-pipeline-header">Pipeline de Execução Orçamentária e Financeira (SIAFI)</div>';
  h += '      <div class="m-stages-grid">';
  h += '        <div class="m-stage-item">';
  h += '          <div class="m-stage-header"><span>1. Empenho / Recebido</span><b>' + bcmsBRL(emp) + ' (' + pEmp.toFixed(1) + '%)</b></div>';
  h += '          <div class="m-progress-track"><div class="m-progress-bar bar-emp" style="width:' + Math.min(100, pEmp).toFixed(1) + '%"></div></div>';
  h += '          <span class="m-stage-sub">Comprometimento formal da dotação</span>';
  h += '        </div>';
  h += '        <div class="m-stage-item">';
  h += '          <div class="m-stage-header"><span>2. Liquidação / Empenho</span><b>' + bcmsBRL(liq) + ' (' + pLiq.toFixed(1) + '%)</b></div>';
  h += '          <div class="m-progress-track"><div class="m-progress-bar bar-liq" style="width:' + Math.min(100, pLiq).toFixed(1) + '%"></div></div>';
  h += '          <span class="m-stage-sub">Atesto e liquidação de serviços ou bens</span>';
  h += '        </div>';
  h += '        <div class="m-stage-item">';
  h += '          <div class="m-stage-header"><span>3. Pagamento / Liquidação</span><b>' + bcmsBRL(pag) + ' (' + pPag.toFixed(1) + '%)</b></div>';
  h += '          <div class="m-progress-track"><div class="m-progress-bar bar-pag" style="width:' + Math.min(100, pPag).toFixed(1) + '%"></div></div>';
  h += '          <span class="m-stage-sub">Ordem bancária efetivada no Tesouro</span>';
  h += '        </div>';
  h += '      </div>';
  h += '    </div>';
  h += '  </div>';

  /* Seção 2: Tramitação de UGs */
  h += '  <div class="m-route-grid">';
  h += '    <div class="m-route-card">';
  h += '      <span class="m-route-badge">UG Emitente (Origem)</span>';
  h += '      <div class="m-route-title"><span class="ug-pill emit">' + bcmsEsc(item.emit_cod || '160073') + '</span> ' + bcmsEsc(item.emit_nome || 'DGO') + '</div>';
  h += '      <span class="m-route-desc">Órgão Central Setorial / Diretoria de Gestão Orçamentária</span>';
  h += '    </div>';
  h += '    <div class="m-route-arrow">➔</div>';
  h += '    <div class="m-route-card">';
  h += '      <span class="m-route-badge">UG Favorecida (Executora)</span>';
  h += '      <div class="m-route-title"><span class="ug-pill fav">' + bcmsEsc(item.fav_cod || '160329') + '</span> ' + bcmsEsc(item.fav_nome || 'BCMS') + (item.om_sigla ? ' (' + bcmsEsc(item.om_sigla) + ')' : '') + '</div>';
  h += '      <span class="m-route-desc">Unidade Gestora Executora Operacional</span>';
  h += '    </div>';
  h += '  </div>';

  /* Seção 3: Classificação Orçamentária */
  h += '  <div class="m-class-grid">';
  h += '    <div class="m-class-card">';
  h += '      <span class="m-class-label">PTRES / Ação Orçamentária</span>';
  h += '      <span class="m-class-code">' + bcmsEsc(item.ptres || '—') + '</span>';
  h += '      <span class="m-class-desc">' + bcmsEsc(item.acao_desc || 'Ação Governamental') + '</span>';
  h += '    </div>';
  h += '    <div class="m-class-card">';
  h += '      <span class="m-class-label">Fonte de Recursos</span>';
  h += '      <span class="m-class-code"><span class="pill-fonte">' + bcmsEsc(item.fonte || 'OGU') + '</span></span>';
  h += '      <span class="m-class-desc">' + bcmsEsc(fonteExtenso) + '</span>';
  h += '    </div>';
  h += '    <div class="m-class-card">';
  h += '      <span class="m-class-label">Natureza de Despesa (ND)</span>';
  h += '      <span class="m-class-code">' + bcmsEsc(item.nd || '—') + '</span>';
  h += '      <span class="m-class-desc">' + bcmsEsc(item.nd_desc || 'Elemento de Despesa') + '</span>';
  h += '    </div>';
  h += '    <div class="m-class-card">';
  h += '      <span class="m-class-label">Plano Interno (PI)</span>';
  h += '      <span class="m-class-code">' + bcmsEsc(item.pi || '—') + '</span>';
  h += '      <span class="m-class-desc">' + bcmsEsc(item.pi_desc || 'Plano Interno') + '</span>';
  h += '    </div>';
  h += '  </div>';

  /* Seção 4: Finalidade / Observação */
  var rawObj = item.obj || '(Sem texto de observação cadastrado no SIAFI)';
  var escObjAttr = bcmsEsc(rawObj).replace(/"/g, '&quot;');
  h += '  <div class="m-justif-card">';
  h += '    <div class="m-justif-header">';
  h += '      <span class="m-justif-title">Finalidade / Objeto Cadastrado no SIAFI</span>';
  h += '      <button type="button" class="m-btn-pill" style="padding:4px 10px;font-size:0.75rem;" onclick="bcmsCopiarTexto(this)" data-copy="' + escObjAttr + '">📋 Copiar Texto</button>';
  h += '    </div>';
  h += '    <div class="m-justif-body">' + bcmsEsc(rawObj) + '</div>';
  h += '  </div>';

  /* Subtabela de desdobramentos se houver mais de 1 lançamento */
  if(item.itens && item.itens.length > 1){
    h += '  <div class="m-justif-card" style="border-left-color:var(--primary-600);">';
    h += '    <div class="m-justif-header"><span class="m-justif-title">Desdobramentos da Nota (' + item.itens.length + ' lançamentos)</span></div>';
    h += '    <div class="tbl-scroll"><table class="det det-itens"><thead><tr><th>Ação</th><th>PI</th><th>ND</th><th class="num">Valor</th></tr></thead><tbody>';
    for(var j = 0; j < item.itens.length; j++){
      var sub = item.itens[j];
      h += '<tr><td class="mono2">' + bcmsEsc(sub.acao || '—') + '</td><td class="mono2">' + bcmsEsc(sub.pi || '—') + '</td><td class="mono2">' + bcmsEsc(sub.nd || '—') + '</td><td class="num">' + bcmsBRL(sub.val || 0) + '</td></tr>';
    }
    h += '</tbody></table></div>';
    h += '  </div>';
  }

  /* Seção 5: Notas de Empenho (NEs) Vinculadas ao Crédito */
  if(typeof EMPENHODATA !== 'undefined' && EMPENHODATA && EMPENHODATA.nc_to_nes){
    var nesDaNc = (typeof bcmsGetNesDaNC === 'function') ? bcmsGetNesDaNC(item.nc) : (EMPENHODATA.nc_to_nes[item.nc] || []);
    h += '  <div class="m-justif-card modal-empenhos-secao" style="border-left-color:#10B981;margin-top:20px;">';
    h += '    <div class="m-justif-header">';
    h += '      <span class="m-justif-title">📦 Notas de Empenho Vinculadas (' + nesDaNc.length + ' emitidas)</span>';
    if(nesDaNc.length > 0){
      var totEmpDaNc = 0;
      var totLiqDaNc = 0;
      for(var k = 0; k < nesDaNc.length; k++){
        totEmpDaNc += (nesDaNc[k].val || 0);
        totLiqDaNc += (nesDaNc[k].ne_liq || 0);
      }
      h += '      <div style="display:flex;gap:6px;align-items:center;">';
      h += '        <span class="m-meta-chip" style="color:#059669;background:rgba(16,185,129,0.1);border-color:#10B981;">Total Empenhado: ' + bcmsBRL(totEmpDaNc) + '</span>';
      if(totLiqDaNc > 0){
        h += '        <span class="m-meta-chip" style="color:#047857;background:rgba(5,150,105,0.1);border-color:#059669;">Liquidado: ' + bcmsBRL(totLiqDaNc) + '</span>';
      }
      h += '      </div>';
    }
    h += '    </div>';
    if(nesDaNc.length > 0){
      h += '    <div class="tbl-scroll" style="max-height:320px;"><table class="det det-compact"><thead><tr><th>Número da NE</th><th>Emissão</th><th>Favorecido / Fornecedor</th><th>Processo / Pregão</th><th class="num">Valor da NE</th><th class="num">Liquidado</th></tr></thead><tbody>';
      for(var k = 0; k < nesDaNc.length; k++){
        var neIt = nesDaNc[k];
        var liqNeExib = (neIt.ne_liq > 0.005 ? bcmsBRL(neIt.ne_liq) : (neIt.cel_liq > 0.005 ? bcmsBRL(neIt.cel_liq) : '<span style="color:var(--ink-soft);">R$ 0,00</span>'));
        h += '<tr class="cel-row" tabindex="0" role="button" onclick="bcmsDetalheNE(\'' + bcmsEsc(neIt.ne) + '\')" onkeydown="if(event.key===\'Enter\'||event.key===\' \'){event.preventDefault();bcmsDetalheNE(\'' + bcmsEsc(neIt.ne) + '\');}" title="Clique na linha para ver a ficha cadastral da NE ' + bcmsEsc(neIt.ne) + '"><td class="font-mono font-bold"><a href="javascript:void(0)" onclick="event.stopPropagation();bcmsDetalheNE(\'' + bcmsEsc(neIt.ne) + '\')" class="link-drill">' + bcmsEsc(neIt.ne) + '</a></td><td>' + bcmsEsc(neIt.dia || '—') + '</td><td><a href="javascript:void(0)" onclick="event.stopPropagation();bcmsDetalheFornecedor(\'' + bcmsEsc(neIt.fav) + '\')" class="link-drill" style="color:var(--ink);">' + bcmsEsc(neIt.fav) + '</a> <small style="color:var(--ink-muted);">(' + bcmsEsc(neIt.doc) + ')</small></td><td>' + (neIt.proc ? '<a href="javascript:void(0)" onclick="event.stopPropagation();bcmsDetalheProcesso(\'' + bcmsEsc(neIt.proc) + '\')" class="badge-pregao" style="cursor:pointer;">' + bcmsEsc(neIt.proc) + '</a>' : '—') + '</td><td class="num font-mono font-bold" style="color:#059669">' + bcmsBRL(neIt.val) + '</td><td class="num font-mono" style="color:#047857;font-weight:600;">' + liqNeExib + ' <i class="chev" aria-hidden="true" style="margin-left:6px;">›</i></td></tr>';
      }
      h += '</tbody></table></div>';
    } else {
      h += '    <p style="margin:8px 0 0 0;font-size:0.85rem;color:var(--text-muted);">Nenhum empenho emitido até o momento vinculado a esta Nota de Crédito. Saldo integral disponível em caixa.</p>';
    }
    h += '  </div>';
  }

  /* Rodapé de Ações Executivo */
  h += '  <div class="m-footer-actions-v2">';
  if(typeof BCMS_MODAL_STACK !== 'undefined' && BCMS_MODAL_STACK.length > 1){
    h += '    <button type="button" class="m-btn-pill" onclick="bcmsModalBack()">‹ Voltar</button>';
  }
  h += '    <button type="button" class="m-btn-pill" onclick="bcmsVerNoHistorico(\'' + bcmsEsc(item.nc) + '\')">🔍 Localizar no Histórico Geral</button>';
  h += '    <button type="button" class="m-btn-pill" onclick="bcmsCopiarNC(\'' + bcmsEsc(item.nc) + '\', this)">📋 Copiar Nº da NC</button>';
  h += '    <button type="button" class="m-btn-pill primary" onclick="bcmsCelClose()">Fechar Janela ✕</button>';
  h += '  </div>';

  h += '</div>';

  document.getElementById('modal-body').innerHTML = h;
  var m = document.getElementById('modal');
  m.classList.add('open');
  m.setAttribute('aria-hidden', 'false');
  var x = document.querySelector('.modal-x');
  if(x) x.focus();
}

function bcmsCopiarNC(ncNumero, btn){
  if(navigator.clipboard && navigator.clipboard.writeText){
    navigator.clipboard.writeText(ncNumero).then(function(){
      bcmsToast('📋 Nota de Crédito ' + ncNumero + ' copiada para a área de transferência!');
      if(btn){
        var old = btn.innerHTML;
        btn.innerHTML = '✓ Copiado!';
        setTimeout(function(){ btn.innerHTML = old; }, 2000);
      }
    }).catch(function(){
      bcmsToast('NC: ' + ncNumero);
    });
  } else {
    var ta = document.createElement('textarea');
    ta.value = ncNumero;
    document.body.appendChild(ta);
    ta.select();
    try {
      document.execCommand('copy');
      bcmsToast('📋 Nota de Crédito ' + ncNumero + ' copiada!');
      if(btn){
        var old2 = btn.innerHTML;
        btn.innerHTML = '✓ Copiado!';
        setTimeout(function(){ btn.innerHTML = old2; }, 2000);
      }
    } catch(e){}
    document.body.removeChild(ta);
  }
}

function bcmsCopiarTexto(btn){
  var txt = btn.getAttribute('data-copy');
  if(!txt) return;
  if(navigator.clipboard && navigator.clipboard.writeText){
    navigator.clipboard.writeText(txt).then(function(){
      bcmsToast('📋 Objeto / Finalidade copiado para a área de transferência!');
      var old = btn.innerHTML;
      btn.innerHTML = '✓ Copiado!';
      setTimeout(function(){ btn.innerHTML = old; }, 2000);
    });
  } else {
    var ta = document.createElement('textarea');
    ta.value = txt;
    document.body.appendChild(ta);
    ta.select();
    try {
      document.execCommand('copy');
      bcmsToast('📋 Objeto / Finalidade copiado!');
      var old2 = btn.innerHTML;
      btn.innerHTML = '✓ Copiado!';
      setTimeout(function(){ btn.innerHTML = old2; }, 2000);
    } catch(e){}
    document.body.removeChild(ta);
  }
}

function bcmsVerNoHistorico(ncNumero){
  bcmsCelClose();
  trocaOMDSPorKey('HISTORICO');
  var inp = document.getElementById('flt-hist-busca');
  if(inp){
    inp.value = ncNumero;
    bcmsFiltraHistorico();
  }
}

function bcmsExportHistoricoExcel(){
  var list = (HIST_FILTERED && HIST_FILTERED.length) ? HIST_FILTERED : ((HISTDATA && HISTDATA.items) ? HISTDATA.items : []);
  if(!list.length){
    bcmsToast('⚠️ Não há registros no histórico para exportar.');
    return;
  }
  var filename = 'historico_notas_credito_2026_' + (new Date().toISOString().slice(0, 10));
  var headers = ['Data', 'Número da NC', 'UG Emitente (Cód)', 'UG Emitente (Nome)', 'UG Favorecida (Cód)', 'UG Favorecida (OM)', 'PTRES / Ação', 'Fonte', 'PI', 'ND', 'Valor Original (R$)', 'Valor Executado (R$)', 'Saldo Atual (R$)', 'Status', 'Justificativa / Objeto'];

  var xml = '<?xml version="1.0" encoding="UTF-8"?>\n' +
    '<?mso-application progid="Excel.Sheet"?>\n' +
    '<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet"\n' +
    ' xmlns:o="urn:schemas-microsoft-com:office:office"\n' +
    ' xmlns:x="urn:schemas-microsoft-com:office:excel"\n' +
    ' xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet">\n' +
    '<Styles>\n' +
    ' <Style ss:ID="Default" ss:Name="Normal"><Font ss:FontName="Calibri" ss:Size="11" ss:Color="#000000"/><Alignment ss:Vertical="Center"/></Style>\n' +
    ' <Style ss:ID="Header"><Font ss:FontName="Calibri" ss:Size="11" ss:Bold="1" ss:Color="#FFFFFF"/><Interior ss:Color="#1C4A73" ss:Pattern="Solid"/><Alignment ss:Horizontal="Center" ss:Vertical="Center"/></Style>\n' +
    ' <Style ss:ID="Title"><Font ss:FontName="Calibri" ss:Size="14" ss:Bold="1" ss:Color="#1C4A73"/><Alignment ss:Vertical="Center"/></Style>\n' +
    ' <Style ss:ID="Currency"><NumberFormat ss:Format="&quot;R$&quot; #,##0.00"/><Alignment ss:Horizontal="Right" ss:Vertical="Center"/></Style>\n' +
    ' <Style ss:ID="Center"><Alignment ss:Horizontal="Center" ss:Vertical="Center"/></Style>\n' +
    '</Styles>\n' +
    '<Worksheet ss:Name="Histórico de NCs">\n' +
    '<Table ss:DefaultRowHeight="20">\n' +
    ' <Column ss:AutoFitWidth="1" ss:Width="80"/>\n' +
    ' <Column ss:AutoFitWidth="1" ss:Width="110"/>\n' +
    ' <Column ss:AutoFitWidth="1" ss:Width="90"/>\n' +
    ' <Column ss:AutoFitWidth="1" ss:Width="200"/>\n' +
    ' <Column ss:AutoFitWidth="1" ss:Width="90"/>\n' +
    ' <Column ss:AutoFitWidth="1" ss:Width="110"/>\n' +
    ' <Column ss:AutoFitWidth="1" ss:Width="80"/>\n' +
    ' <Column ss:AutoFitWidth="1" ss:Width="70"/>\n' +
    ' <Column ss:AutoFitWidth="1" ss:Width="110"/>\n' +
    ' <Column ss:AutoFitWidth="1" ss:Width="90"/>\n' +
    ' <Column ss:AutoFitWidth="1" ss:Width="130"/>\n' +
    ' <Column ss:AutoFitWidth="1" ss:Width="130"/>\n' +
    ' <Column ss:AutoFitWidth="1" ss:Width="130"/>\n' +
    ' <Column ss:AutoFitWidth="1" ss:Width="120"/>\n' +
    ' <Column ss:AutoFitWidth="1" ss:Width="380"/>\n';

  xml += ' <Row ss:Height="26"><Cell ss:StyleID="Title" ss:MergeAcross="' + (headers.length - 1) + '"><Data ss:Type="String">BASE DE APOIO LOGÍSTICO DO EXÉRCITO — HISTÓRICO GERAL DE NOTAS DE CRÉDITO</Data></Cell></Row>\n';
  xml += ' <Row ss:Height="18"><Cell ss:MergeAcross="' + (headers.length - 1) + '"><Data ss:Type="String">Exercício Financeiro Corrente · ' + list.length + ' registro(s) exportado(s) · Posição SIAFI / Tesouro Gerencial · ' + new Date().toLocaleDateString('pt-BR') + '</Data></Cell></Row>\n';
  xml += ' <Row ss:Height="10"/>\n';
  xml += ' <Row ss:Height="24">\n';
  headers.forEach(function(h){ xml += '  <Cell ss:StyleID="Header"><Data ss:Type="String">' + bcmsEscXml(h) + '</Data></Cell>\n'; });
  xml += ' </Row>\n';

  list.forEach(function(item){
    xml += ' <Row ss:Height="20">\n';
    xml += '  <Cell ss:StyleID="Center"><Data ss:Type="String">' + bcmsEscXml(item.dia || '') + '</Data></Cell>\n';
    xml += '  <Cell ss:StyleID="Center"><Data ss:Type="String">' + bcmsEscXml(item.nc || '') + '</Data></Cell>\n';
    xml += '  <Cell ss:StyleID="Center"><Data ss:Type="String">' + bcmsEscXml(item.emit_cod || '') + '</Data></Cell>\n';
    xml += '  <Cell><Data ss:Type="String">' + bcmsEscXml(item.emit_nome || '') + '</Data></Cell>\n';
    xml += '  <Cell ss:StyleID="Center"><Data ss:Type="String">' + bcmsEscXml(item.fav_cod || '') + '</Data></Cell>\n';
    xml += '  <Cell ss:StyleID="Center"><Data ss:Type="String">' + bcmsEscXml(item.om_sigla || '') + '</Data></Cell>\n';
    xml += '  <Cell ss:StyleID="Center"><Data ss:Type="String">' + bcmsEscXml(item.ptres || '') + '</Data></Cell>\n';
    xml += '  <Cell ss:StyleID="Center"><Data ss:Type="String">' + bcmsEscXml(item.fonte || '') + '</Data></Cell>\n';
    xml += '  <Cell ss:StyleID="Center"><Data ss:Type="String">' + bcmsEscXml(item.pi || '') + '</Data></Cell>\n';
    xml += '  <Cell ss:StyleID="Center"><Data ss:Type="String">' + bcmsEscXml(item.nd || '') + '</Data></Cell>\n';
    xml += '  <Cell ss:StyleID="Currency"><Data ss:Type="Number">' + (item.prov || 0).toFixed(2) + '</Data></Cell>\n';
    xml += '  <Cell ss:StyleID="Currency"><Data ss:Type="Number">' + (item.emp || 0).toFixed(2) + '</Data></Cell>\n';
    xml += '  <Cell ss:StyleID="Currency"><Data ss:Type="Number">' + (item.cred || 0).toFixed(2) + '</Data></Cell>\n';
    xml += '  <Cell ss:StyleID="Center"><Data ss:Type="String">' + bcmsEscXml(item.status || '') + '</Data></Cell>\n';
    xml += '  <Cell><Data ss:Type="String">' + bcmsEscXml(item.obj || '') + '</Data></Cell>\n';
    xml += ' </Row>\n';
  });

  xml += '</Table></Worksheet></Workbook>';
  var blob = new Blob([xml], {type: 'application/vnd.ms-excel;charset=utf-8;'});
  var link = document.createElement('a');
  link.href = URL.createObjectURL(blob);
  link.download = filename + '.xls';
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
  bcmsToast('📊 Planilha do Histórico exportada com sucesso (' + list.length + ' linhas)!');
}

/* ==========================================================================
   HISTÓRICO COMPLETO POR UNIDADE (Subaba Analítica da OMDS)
   ========================================================================== */
var UHIST_STATE = {};

function bcmsGetUHistState(sfx){
  if(!UHIST_STATE[sfx]){
    var u = (typeof UNIDADES !== 'undefined' && UNIDADES[sfx]) ? UNIDADES[sfx] : null;
    var allItems = [];
    if(typeof HISTDATA !== 'undefined' && HISTDATA && HISTDATA.items && u){
      allItems = HISTDATA.items.filter(function(it){
        return it.fav_cod === u.ogu || it.fav_cod === u.fex;
      });
    }
    UHIST_STATE[sfx] = {
      items: allItems,
      filtered: allItems.slice(),
      page: 1,
      pageSize: 50,
      sortCol: 'dt',
      sortDir: 'desc'
    };
  }
  return UHIST_STATE[sfx];
}

function bcmsInitUHist(sfx){
  var st = bcmsGetUHistState(sfx);
  bcmsFiltraUHist(sfx);
}

function bcmsFiltraUHist(sfx){
  var st = bcmsGetUHistState(sfx);
  var raw = st.items;
  if(!raw) return;

  var v = function(id){ var e = document.getElementById(id + '-' + sfx); return e ? e.value.trim() : ''; };
  var fPer = v('flt-uhist-periodo');
  var fFonte = v('flt-uhist-fonte');
  var fPtres = v('flt-uhist-ptres');
  var fFaixa = v('flt-uhist-faixa');
  var q = v('flt-uhist-busca') || '';

  st.filtered = raw.filter(function(it){
    if(fPer){
      if(fPer.startsWith('T')){
        if(it.tri !== fPer) return false;
      } else {
        if(it.mes !== fPer) return false;
      }
    }
    if(fFonte && it.fonte !== fFonte) return false;
    if(fPtres && it.ptres !== fPtres && it.acao !== fPtres) return false;
    if(fFaixa){
      if(fFaixa === 'saldo_pos' && it.cred <= 0.01) return false;
      if(fFaixa === 'parcial' && (it.status_slug !== 'parcial')) return false;
      if(fFaixa === 'zerada' && (it.cred > 0.01 || it.status_slug === 'canc')) return false;
      if(fFaixa === 'canc' && it.status_slug !== 'canc') return false;
    }
    if(q){
      var hay = it.search_blob || [it.nc, it.obj, it.pi, it.pi_desc, it.emit_nome, it.emit_cod, it.ptres, it.nd, it.nd_desc, it.op].join(' ');
      if(!bcmsMatchQuery(hay, q)) return false;
    }
    return true;
  });

  bcmsSortUHistFiltered(sfx);
  bcmsAtualizaUHistKPIs(sfx);
  bcmsRenderUHist(sfx, 1);
}

function bcmsSortUHistFiltered(sfx){
  var st = bcmsGetUHistState(sfx);
  var col = st.sortCol;
  var dir = st.sortDir;
  st.filtered.sort(function(a, b){
    var va = a[col], vb = b[col];
    if(col === 'dt'){
      va = a.dt || '';
      vb = b.dt || '';
    } else if(col === 'prov' || col === 'cred' || col === 'emp'){
      va = a[col] || 0;
      vb = b[col] || 0;
    } else if(col === 'emit'){
      va = a.emit_nome || a.emit_cod || '';
      vb = b.emit_nome || b.emit_cod || '';
    } else if(col === 'ptres'){
      va = (a.ptres || '') + ' ' + (a.nd || '');
      vb = (b.ptres || '') + ' ' + (b.nd || '');
    } else if(col === 'status'){
      va = a.status || '';
      vb = b.status || '';
    } else {
      va = String(a[col] || '').toLowerCase();
      vb = String(b[col] || '').toLowerCase();
    }
    if(va < vb) return dir === 'asc' ? -1 : 1;
    if(va > vb) return dir === 'asc' ? 1 : -1;
    return 0;
  });
}

function bcmsSortUHist(col, th, sfx){
  var st = bcmsGetUHistState(sfx);
  if(st.sortCol === col){
    st.sortDir = (st.sortDir === 'asc') ? 'desc' : 'asc';
  } else {
    st.sortCol = col;
    st.sortDir = (col === 'dt' || col === 'prov' || col === 'cred') ? 'desc' : 'asc';
  }
  var thead = th.closest('thead');
  if(thead){
    thead.querySelectorAll('th').forEach(function(h){
      h.setAttribute('aria-sort', 'none');
      var s = h.querySelector('.sort');
      if(s) s.textContent = '';
    });
    th.setAttribute('aria-sort', st.sortDir === 'asc' ? 'ascending' : 'descending');
    var s = th.querySelector('.sort');
    if(s) s.textContent = st.sortDir === 'asc' ? ' ▲' : ' ▼';
  }
  bcmsSortUHistFiltered(sfx);
  bcmsRenderUHist(sfx, st.page);
}

function bcmsAtualizaUHistKPIs(sfx){
  var st = bcmsGetUHistState(sfx);
  var list = st.filtered;
  var total = list.length;
  var distinctSet = {};
  var totProv = 0, totEmp = 0, totCred = 0;
  for(var i = 0; i < list.length; i++){
    var it = list[i];
    distinctSet[it.nc] = true;
    totProv += it.prov;
    totEmp += it.emp;
    totCred += it.cred;
  }
  var distinctCount = Object.keys(distinctSet).length;

  var k1 = document.getElementById('kpi-uhist-total-' + sfx);
  if(k1) k1.textContent = distinctCount.toLocaleString('pt-BR');

  var k2 = document.getElementById('kpi-uhist-prov-' + sfx);
  if(k2) k2.textContent = bcmsBRL(totProv);

  var k3 = document.getElementById('kpi-uhist-emp-' + sfx);
  if(k3) k3.textContent = bcmsBRL(totEmp);

  var k4 = document.getElementById('kpi-uhist-cred-' + sfx);
  if(k4) k4.textContent = bcmsBRL(totCred);

  var badge = document.getElementById('cnt-uhist-ncs-' + sfx);
  if(badge){
    var totalUnit = st.items.length;
    var ativo = (total !== totalUnit);
    badge.textContent = (ativo ? 'Filtrado: ' : 'Exibindo ') + total + ' de ' + totalUnit + ' NC(s) no histórico (' + distinctCount + ' distintas)';
  }

  /* tfoot */
  var tfLabel = document.getElementById('tf-uhist-label-' + sfx);
  if(tfLabel) tfLabel.textContent = (total !== st.items.length ? 'FILTRADO · ' : 'TOTAL · ') + total + ' Nota(s) de Crédito no histórico';
  var tfProv = document.getElementById('tf-uhist-prov-' + sfx);
  if(tfProv) tfProv.textContent = bcmsBRL(totProv);
  var tfCred = document.getElementById('tf-uhist-cred-' + sfx);
  if(tfCred) tfCred.textContent = bcmsBRL(totCred);

  /* chip de resumo dos filtros */
  var v = function(id){ var e = document.getElementById(id + '-' + sfx); return e ? e.value.trim() : ''; };
  var fPer = v('flt-uhist-periodo');
  var fFonte = v('flt-uhist-fonte');
  var fPtres = v('flt-uhist-ptres');
  var fFaixa = v('flt-uhist-faixa');
  var q = v('flt-uhist-busca');

  var res = document.getElementById('flt-uhist-res-' + sfx);
  if(res){
    var pk = [];
    if(fFonte) pk.push('Fonte ' + fFonte);
    if(fPtres) pk.push('Ação ' + fPtres);
    if(fPer) pk.push(fPer);
    if(fFaixa) pk.push({saldo_pos:'Com Saldo',parcial:'Parcial',zerada:'Zerada',canc:'Cancelada'}[fFaixa] || fFaixa);
    if(q) pk.push('“' + q + '”');
    res.textContent = pk.length ? (pk.join(' · ') + ' — ' + bcmsBRL(totCred)) : '';
    res.className = 'flt-resumo' + (pk.length ? ' on' : '');
  }
}

function bcmsLimpaFiltrosUHist(sfx){
  ['flt-uhist-periodo','flt-uhist-fonte','flt-uhist-ptres','flt-uhist-faixa'].forEach(function(baseId){
    var el = document.getElementById(baseId + '-' + sfx);
    if(el) el.value = '';
  });
  var b = document.getElementById('flt-uhist-busca-' + sfx);
  if(b) b.value = '';
  bcmsFiltraUHist(sfx);
  bcmsToast('Filtros do histórico de ' + sfx + ' redefinidos.');
}

function bcmsRenderUHist(sfx, page){
  var st = bcmsGetUHistState(sfx);
  st.page = page;
  var total = st.filtered.length;
  var totalPages = Math.max(1, Math.ceil(total / st.pageSize));
  if(st.page > totalPages) st.page = totalPages;
  if(st.page < 1) st.page = 1;

  var start = (st.page - 1) * st.pageSize;
  var end = Math.min(start + st.pageSize, total);
  var pageItems = st.filtered.slice(start, end);

  var tbody = document.getElementById('tbody-uhist-ncs-' + sfx);
  if(!tbody) return;

  var qEl = document.getElementById('flt-uhist-busca-' + sfx);
  var q = qEl ? qEl.value.trim() : '';

  if(pageItems.length === 0){
    tbody.innerHTML = '<tr><td colspan="9" style="text-align:center;padding:48px 16px;color:var(--ink-muted);"><span style="font-size:2rem;display:block;margin-bottom:8px;">🔍</span>Nenhuma Nota de Crédito encontrada para os filtros selecionados.<br><button type="button" class="flt-limpa" style="margin-top:12px;" onclick="bcmsLimpaFiltrosUHist(\'' + sfx + '\')">✕ Limpar Filtros</button></td></tr>';
  } else {
    var rowsHtml = '';
    for(var i = 0; i < pageItems.length; i++){
      var item = pageItems[i];
      var statusCls = 'status-' + item.status_slug;
      var emitNomeCurto = (item.emit_nome && item.emit_nome.length > 22) ? item.emit_nome.substring(0, 22) + '…' : (item.emit_nome || '—');
      var descCompleta = item.obj || '';
      var descHtml = bcmsSmartSnippet(descCompleta, q, 118, '');
      var ncFull = String(item.nc || '');
      var mNc = ncFull.match(/NC(\d+)$/);
      var ncLbl = mNc ? ('<span class="nc-num">NC ' + mNc[1] + '</span> <span class="nc-ug">· ' + bcmsEsc(ncFull.substring(0,6)) + '</span>') : ('<span class="nc-num">' + bcmsEsc(ncFull) + '</span>');
      var acaoNd = (item.ptres && item.nd) ? (item.ptres + ' · ' + item.nd) : (item.ptres || item.nd || '—');

      rowsHtml += '<tr class="cel-row" data-hid="' + bcmsEsc(item.hid) + '" tabindex="0" role="button" onclick="bcmsDetalheNC(\'' + bcmsEsc(item.hid) + '\')" '
        + 'title="Clique para abrir o detalhamento completo da NC ' + bcmsEsc(ncFull) + '" '
        + 'onkeydown="if(event.key===\'Enter\'||event.key===\' \'){event.preventDefault();bcmsDetalheNC(\'' + bcmsEsc(item.hid) + '\')}">'
        + '<td><span class="pill-fonte">' + bcmsEsc(item.fonte) + '</span></td>'
        + '<td class="mono2" title="' + bcmsEsc(ncFull) + '">' + ncLbl + '</td>'
        + '<td class="mono2">' + bcmsEsc(acaoNd) + '</td>'
        + '<td class="obj" title="' + bcmsEsc(descCompleta) + '" data-full-desc="' + bcmsEsc(descCompleta) + '">' + descHtml + '</td>'
        + '<td title="' + bcmsEsc(item.emit_nome) + '"><span class="ug-pill emit">' + bcmsEsc(item.emit_cod) + '</span> <small>' + bcmsEsc(emitNomeCurto) + '</small></td>'
        + '<td class="mono2">' + bcmsEsc(item.dia || '—') + '</td>'
        + '<td class="num" data-sort="' + item.prov.toFixed(2) + '">' + bcmsBRL(item.prov) + '</td>'
        + '<td class="num anchor" data-sort="' + item.cred.toFixed(2) + '">' + bcmsBRL(item.cred) + '</td>'
        + '<td class="num"><span class="pill-status ' + statusCls + '">' + bcmsEsc(item.status) + '</span><i class="chev" aria-hidden="true">›</i></td>'
        + '</tr>';
    }
    tbody.innerHTML = rowsHtml;
  }

  var pagInfo = document.getElementById('pag-info-uhist-' + sfx);
  if(pagInfo){
    if(total === 0){
      pagInfo.textContent = 'Página 0 de 0 (0 registros)';
    } else {
      pagInfo.textContent = 'Página ' + st.page + ' de ' + totalPages + ' (Exibindo ' + (start + 1) + '–' + end + ' de ' + total + ' NCs)';
    }
  }

  var btnAnt = document.getElementById('btn-pag-uhist-ant-' + sfx);
  if(btnAnt) btnAnt.disabled = (st.page <= 1);
  var btnProx = document.getElementById('btn-pag-uhist-prox-' + sfx);
  if(btnProx) btnProx.disabled = (st.page >= totalPages);
}

function bcmsPaginaUHist(delta, sfx){
  var st = bcmsGetUHistState(sfx);
  bcmsRenderUHist(sfx, st.page + delta);
  var scrollCont = document.getElementById('scroll-uhist-ncs-' + sfx);
  if(scrollCont) scrollCont.scrollIntoView({behavior:'smooth', block:'nearest'});
}

function bcmsExportUHistExcel(sfx, sigla){
  var st = bcmsGetUHistState(sfx);
  var list = st.filtered;
  if(!list || !list.length){
    bcmsToast('⚠️ Não há registros para exportar.');
    return;
  }
  var omNome = sigla || sfx;
  var filename = 'historico_ncs_' + omNome.toLowerCase().replace(/[\s·]+/g, '_') + '_' + (new Date().toISOString().slice(0, 10));
  var headers = ['Data', 'Número da NC', 'UG Emitente (Cód)', 'UG Emitente (Nome)', 'UG Favorecida (Cód)', 'UG Favorecida (OM)', 'PTRES / Ação', 'Fonte', 'PI', 'ND', 'Valor Original (R$)', 'Valor Executado (R$)', 'Saldo Atual (R$)', 'Status', 'Justificativa / Objeto'];

  var xml = '<?xml version="1.0" encoding="UTF-8"?>\n' +
    '<?mso-application progid="Excel.Sheet"?>\n' +
    '<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet"\n' +
    ' xmlns:o="urn:schemas-microsoft-com:office:office"\n' +
    ' xmlns:x="urn:schemas-microsoft-com:office:excel"\n' +
    ' xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet">\n' +
    '<Styles>\n' +
    ' <Style ss:ID="Default" ss:Name="Normal"><Font ss:FontName="Calibri" ss:Size="11" ss:Color="#000000"/><Alignment ss:Vertical="Center"/></Style>\n' +
    ' <Style ss:ID="Header"><Font ss:FontName="Calibri" ss:Size="11" ss:Bold="1" ss:Color="#FFFFFF"/><Interior ss:Color="#1C4A73" ss:Pattern="Solid"/><Alignment ss:Horizontal="Center" ss:Vertical="Center"/></Style>\n' +
    ' <Style ss:ID="Title"><Font ss:FontName="Calibri" ss:Size="14" ss:Bold="1" ss:Color="#1C4A73"/><Alignment ss:Vertical="Center"/></Style>\n' +
    ' <Style ss:ID="Currency"><NumberFormat ss:Format="&quot;R$&quot; #,##0.00"/><Alignment ss:Horizontal="Right" ss:Vertical="Center"/></Style>\n' +
    ' <Style ss:ID="Center"><Alignment ss:Horizontal="Center" ss:Vertical="Center"/></Style>\n' +
    '</Styles>\n' +
    '<Worksheet ss:Name="Histórico ' + bcmsEscXml(omNome) + '">\n' +
    '<Table ss:DefaultRowHeight="20">\n' +
    ' <Column ss:AutoFitWidth="1" ss:Width="80"/>\n' +
    ' <Column ss:AutoFitWidth="1" ss:Width="110"/>\n' +
    ' <Column ss:AutoFitWidth="1" ss:Width="90"/>\n' +
    ' <Column ss:AutoFitWidth="1" ss:Width="200"/>\n' +
    ' <Column ss:AutoFitWidth="1" ss:Width="90"/>\n' +
    ' <Column ss:AutoFitWidth="1" ss:Width="110"/>\n' +
    ' <Column ss:AutoFitWidth="1" ss:Width="80"/>\n' +
    ' <Column ss:AutoFitWidth="1" ss:Width="70"/>\n' +
    ' <Column ss:AutoFitWidth="1" ss:Width="110"/>\n' +
    ' <Column ss:AutoFitWidth="1" ss:Width="90"/>\n' +
    ' <Column ss:AutoFitWidth="1" ss:Width="130"/>\n' +
    ' <Column ss:AutoFitWidth="1" ss:Width="130"/>\n' +
    ' <Column ss:AutoFitWidth="1" ss:Width="130"/>\n' +
    ' <Column ss:AutoFitWidth="1" ss:Width="120"/>\n' +
    ' <Column ss:AutoFitWidth="1" ss:Width="380"/>\n';

  xml += ' <Row ss:Height="26"><Cell ss:StyleID="Title" ss:MergeAcross="' + (headers.length - 1) + '"><Data ss:Type="String">BASE DE APOIO LOGÍSTICO DO EXÉRCITO — HISTÓRICO DE NOTAS DE CRÉDITO (' + bcmsEscXml(omNome) + ')</Data></Cell></Row>\n';
  xml += ' <Row ss:Height="18"><Cell ss:MergeAcross="' + (headers.length - 1) + '"><Data ss:Type="String">Exercício Financeiro Corrente · ' + list.length + ' registro(s) exportado(s) · Posição SIAFI / Tesouro Gerencial · ' + new Date().toLocaleDateString('pt-BR') + '</Data></Cell></Row>\n';
  xml += ' <Row ss:Height="10"/>\n';
  xml += ' <Row ss:Height="24">\n';
  headers.forEach(function(h){ xml += '  <Cell ss:StyleID="Header"><Data ss:Type="String">' + bcmsEscXml(h) + '</Data></Cell>\n'; });
  xml += ' </Row>\n';

  list.forEach(function(item){
    xml += ' <Row ss:Height="20">\n';
    xml += '  <Cell ss:StyleID="Center"><Data ss:Type="String">' + bcmsEscXml(item.dia || '') + '</Data></Cell>\n';
    xml += '  <Cell ss:StyleID="Center"><Data ss:Type="String">' + bcmsEscXml(item.nc || '') + '</Data></Cell>\n';
    xml += '  <Cell ss:StyleID="Center"><Data ss:Type="String">' + bcmsEscXml(item.emit_cod || '') + '</Data></Cell>\n';
    xml += '  <Cell><Data ss:Type="String">' + bcmsEscXml(item.emit_nome || '') + '</Data></Cell>\n';
    xml += '  <Cell ss:StyleID="Center"><Data ss:Type="String">' + bcmsEscXml(item.fav_cod || '') + '</Data></Cell>\n';
    xml += '  <Cell ss:StyleID="Center"><Data ss:Type="String">' + bcmsEscXml(item.om_sigla || '') + '</Data></Cell>\n';
    xml += '  <Cell ss:StyleID="Center"><Data ss:Type="String">' + bcmsEscXml(item.ptres || '') + '</Data></Cell>\n';
    xml += '  <Cell ss:StyleID="Center"><Data ss:Type="String">' + bcmsEscXml(item.fonte || '') + '</Data></Cell>\n';
    xml += '  <Cell ss:StyleID="Center"><Data ss:Type="String">' + bcmsEscXml(item.pi || '') + '</Data></Cell>\n';
    xml += '  <Cell ss:StyleID="Center"><Data ss:Type="String">' + bcmsEscXml(item.nd || '') + '</Data></Cell>\n';
    xml += '  <Cell ss:StyleID="Currency"><Data ss:Type="Number">' + (item.prov || 0).toFixed(2) + '</Data></Cell>\n';
    xml += '  <Cell ss:StyleID="Currency"><Data ss:Type="Number">' + (item.emp || 0).toFixed(2) + '</Data></Cell>\n';
    xml += '  <Cell ss:StyleID="Currency"><Data ss:Type="Number">' + (item.cred || 0).toFixed(2) + '</Data></Cell>\n';
    xml += '  <Cell ss:StyleID="Center"><Data ss:Type="String">' + bcmsEscXml(item.status || '') + '</Data></Cell>\n';
    xml += '  <Cell><Data ss:Type="String">' + bcmsEscXml(item.obj || '') + '</Data></Cell>\n';
    xml += ' </Row>\n';
  });

  xml += '</Table></Worksheet></Workbook>';
  var blob = new Blob([xml], {type: 'application/vnd.ms-excel;charset=utf-8;'});
  var link = document.createElement('a');
  link.href = URL.createObjectURL(blob);
  link.download = filename + '.xls';
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
  bcmsToast('📊 Planilha do Histórico de ' + omNome + ' exportada com sucesso (' + list.length + ' linhas)!');
}
"""

# ---------------- main ----------------
def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--local", help="caminho de um xlsx local (teste)")
    ap.add_argument("--date", help="data do snapshot YYYY-MM-DD (default: hoje)")
    ap.add_argument("--file-id", default=(os.environ.get("DRIVE_FILE_ID") or DEFAULT_FILE_ID))
    ap.add_argument("--empenhos-url", default=(os.environ.get("EMPENHOS_URL") or DEFAULT_EMPENHOS_URL))
    ap.add_argument("--empenhos-local", help="caminho de um xlsx de empenhos local (teste)")
    args = ap.parse_args()

    usando_cache = False
    if args.local:
        path = args.local
        mt = datetime.datetime.fromtimestamp(os.path.getmtime(path))
        coleta = {"data": mt.strftime("%d/%m/%Y"), "hora": mt.strftime("%H:%M"),
                  "fonte": "data de modificação do arquivo local"}
    else:
        path, usando_cache = baixar(args.file_id)
        coleta = None if usando_cache else data_coleta_drive(args.file_id)
        if not coleta:
            coleta = data_coleta_anterior()
    print("Fonte Créditos:", path, "(Modo Contingência / Cache)" if usando_cache else "")
    print("Data de coleta:", coleta or "INDISPONÍVEL (posição cairá na data do build)")
    # O snapshot do histórico leva a data da coleta, não a do build: rodar sábado e domingo
    # com o arquivo de sexta não cria dias novos com dados repetidos.
    if args.date:
        data_str = args.date
    elif coleta:
        data_str = datetime.datetime.strptime(coleta["data"], "%d/%m/%Y").date().isoformat()
    else:
        data_str = datetime.date.today().isoformat()
    res, periodo, alertas = etl(path)

    # Empenhos
    emp_data = None
    try:
        path_emp = args.empenhos_local if args.empenhos_local else baixar_empenhos(args.empenhos_url)
        print("Fonte Empenhos:", path_emp)
        emp_data = etl_empenhos(path_emp, res)
        print(f"Empenhos carregados: {emp_data['total_qtd']} NEs | Total: R$ {emp_data['total_val']:,.2f}")
    except LayoutTGError as e:
        # Publicar sem as NEs, como se não houvesse empenho, é pior que manter o site da última carga boa.
        sys.exit(f"[ERRO] Layout da planilha de empenhos mudou; dashboard não gerado. {e}")
    except Exception as e:
        print("[AVISO] Falha ao carregar base de empenhos:", e)

    for a in alertas:
        print("[ALERTA]", a)
    hist = atualizar_historico(res, data_str)
    html_out = montar_pagina(res, hist, data_str, periodo, alertas, empenhos_data=emp_data,
                             usando_cache=usando_cache, coleta=coleta)

    os.makedirs(SITE, exist_ok=True)
    os.makedirs(os.path.join(SITE, "data"), exist_ok=True)
    src_logos = os.path.join(HERE, "assets", "logos")
    dst_logos = os.path.join(SITE, "assets", "logos")
    os.makedirs(dst_logos, exist_ok=True)
    if os.path.isdir(src_logos):
        for fn in os.listdir(src_logos):
            if fn.lower().endswith((".png", ".jpg", ".jpeg", ".webp", ".svg")):
                try:
                    shutil.copyfile(os.path.join(src_logos, fn), os.path.join(dst_logos, fn))
                except Exception as e:
                    print("[AVISO] não copiei", fn, ":", e)
    with open(os.path.join(SITE, "legacy_v1.html"), "w", encoding="utf-8") as f:
        f.write(html_out)
    with open(os.path.join(SITE, "data", "history.json"), "w", encoding="utf-8") as f:
        json.dump(hist, f, ensure_ascii=False, indent=1)

    tot = {k: sum(res[c][k] for c, _ in ALVOS) for k in ("prov", "cred", "emp", "liq", "pag")}
    print(f"OK Base V1 Legado -> {os.path.join(SITE,'legacy_v1.html')}")
    print(f"Periodo={periodo} | Credito Disp total={brl(tot['cred'])} | historico {len(hist)} dia(s)")

    # 1. Compilação do Dashboard V2 Pro (Legado arquivado em legacy_v2.html)
    print("\n[PIPELINE UNIFICADO] Compilando Dashboard V2 Pro Legado...")
    try:
        import build_dashboard_v2
        build_dashboard_v2.build()
    except Exception as e_v2:
        print(f"[AVISO PIPELINE] Falha não impeditiva no gerador legado V2: {e_v2}")

    # 2. Compilação do Data Bundle V3 (SICOF 3.0 Modular para site/index.html)
    print("\n[PIPELINE UNIFICADO] Compilando Data Bundle V3 Modular (SICOF 3.0)...")
    try:
        import build_data
        build_data.build()
    except Exception as e_v3:
        print(f"[ERRO PIPELINE] Falha ao compilar Data Bundle V3: {e_v3}")
        sys.exit(1)

    # 2. Sentinela de Integridade Multi-OMDS
    print("\n[PIPELINE UNIFICADO] Executando auditoria sentinela multi-OMDS...")
    try:
        from scripts.pipeline_sentinel import auditar_pipeline
        auditar_pipeline()
    except Exception as e_sentinel:
        print(f"[ERRO PIPELINE] Falha na auditoria sentinela: {e_sentinel}")
        sys.exit(1)

    print("\n==================================================================")
    print("  ✓ PIPELINE UNIFICADO CONCLUÍDO (ETL + V2 PRO + SENTINELA 6 OMDS)")
    print("==================================================================")

if __name__ == "__main__":
    main()
