import re
import time
from datetime import datetime
from io import BytesIO

import pandas as pd
import requests
import streamlit as st

# =========================
# Identidade do App
# =========================
APP_NAME = "Extrator_ORCID_Crossref"
APP_SUBTITLE = "ORCID → DOI → Crossref (citações/metadados) + Event Data (menções por fonte) → Excel"
APP_VERSION = "v2.0 — corrigido"

# =========================
# Configurações de APIs
# =========================
ORCID_API = "https://pub.orcid.org/v3.0"
CROSSREF_WORKS_API = "https://api.crossref.org/works"
EVENTDATA_API = "https://api.eventdata.crossref.org/v1/events"

DEFAULT_SLEEP_SECONDS = 0.25
DEFAULT_EVENTDATA_ROWS = 1000
DEFAULT_EVENTDATA_MAX_PAGES = 50

DEFAULT_FONTES_FIXAS = [
    "twitter", "news", "blogs", "reddit", "wikipedia", "facebook",
    "policy", "patent", "stackexchange", "youtube", "linkedin", "unknown"
]

# Tipos de relação altmétrica relevantes (vazio = todos)
RELATION_TYPES_ALTMETRICOS = {
    "discusses", "mentions", "cites", "bookmarks",
    "likes", "shares", "links_to", "is_cited_by",
}

ORCID_REGEX = re.compile(r"^\d{4}-\d{4}-\d{4}-\d{3}[\dX]$", re.IGNORECASE)

# =========================
# Estilo (acadêmico/científico)
# =========================
def inject_css():
    st.markdown(
        """
        <style>
          .block-container { padding-top: 2.2rem; padding-bottom: 2.2rem; max-width: 1100px; }
          html, body, [class*="css"]  { font-family: "Inter", "Segoe UI", system-ui, -apple-system, Arial, sans-serif; }
          h1, h2, h3 { letter-spacing: -0.02em; }
          .hero {
            border: 1px solid rgba(60,60,60,0.15);
            border-radius: 18px;
            padding: 18px 18px 14px 18px;
            background: linear-gradient(180deg, rgba(250,250,250,0.92), rgba(250,250,250,0.65));
            box-shadow: 0 6px 22px rgba(0,0,0,0.06);
          }
          .hero-title { font-size: 1.6rem; font-weight: 700; margin: 0 0 0.2rem 0; }
          .hero-subtitle { font-size: 1.02rem; opacity: 0.85; margin: 0.1rem 0 0.2rem 0; }
          .hero-caption { font-size: 0.92rem; opacity: 0.75; margin: 0.35rem 0 0 0; }
          .card {
            border: 1px solid rgba(60,60,60,0.12);
            border-radius: 16px;
            padding: 14px 14px 12px 14px;
            background: rgba(255,255,255,0.72);
            box-shadow: 0 4px 16px rgba(0,0,0,0.04);
          }
          .badge {
            display: inline-block;
            padding: 0.18rem 0.55rem;
            border-radius: 999px;
            border: 1px solid rgba(60,60,60,0.16);
            font-size: 0.82rem;
            opacity: 0.85;
            margin-right: 0.35rem;
          }
          .stDataFrame { border-radius: 12px; overflow: hidden; }
        </style>
        """,
        unsafe_allow_html=True,
    )

# =========================
# Utilidades de rede e parsing
# =========================
def get_json(url: str, headers=None, params=None, timeout=30) -> dict:
    r = requests.get(url, headers=headers, params=params, timeout=timeout)
    r.raise_for_status()
    return r.json()

def normalizar_orcid(orcid: str) -> str:
    o = str(orcid).strip().replace(" ", "")
    raw = o.replace("-", "")
    if len(raw) == 16:
        return f"{raw[0:4]}-{raw[4:8]}-{raw[8:12]}-{raw[12:16]}"
    return o

def validar_orcid(orcid: str) -> bool:
    o = normalizar_orcid(orcid)
    return bool(ORCID_REGEX.match(o))

def extrair_doi_de_texto(texto: str):
    if not texto:
        return None
    t = str(texto).strip()
    m = re.search(r"(10\.\d{4,9}/[^\s\"<>]+)", t)
    if m:
        return m.group(1).rstrip(").,;]")
    return None

# FIX #1 — Sanitiza DOI removendo prefixo URI se já presente
def sanitizar_doi(doi: str) -> str:
    """Remove prefixos URI (http/https://doi.org/) caso já estejam no DOI."""
    if not doi:
        return doi
    doi = doi.strip()
    for prefix in ("https://doi.org/", "http://doi.org/", "https://dx.doi.org/", "http://dx.doi.org/"):
        if doi.lower().startswith(prefix):
            doi = doi[len(prefix):]
    return doi

# =========================
# ORCID
# =========================
def listar_works_orcid(orcid: str) -> list[dict]:
    headers = {"Accept": "application/json"}
    url = f"{ORCID_API}/{orcid}/works"
    data = get_json(url, headers=headers)

    works = []
    for g in data.get("group", []):
        for ws in g.get("work-summary", []):
            works.append({
                "put_code": ws.get("put-code"),
                "title": (ws.get("title") or {}).get("title", {}).get("value"),
                "type": ws.get("type"),
                "publication_year_orcid": (ws.get("publication-date") or {}).get("year", {}).get("value"),
                "source_orcid": (ws.get("source") or {}).get("source-name", {}).get("value"),
            })
    return works

def detalhes_work_orcid(orcid: str, put_code: int) -> dict:
    headers = {"Accept": "application/json"}
    url = f"{ORCID_API}/{orcid}/work/{put_code}"
    return get_json(url, headers=headers)

def extrair_doi_do_work_orcid(work_detail: dict):
    ext_ids = (work_detail.get("external-ids") or {}).get("external-id", [])

    for eid in ext_ids:
        if (eid.get("external-id-type") or "").lower() == "doi":
            valor = (eid.get("external-id-value") or "").strip()
            # FIX #1 aplicado na extração
            doi_bruto = extrair_doi_de_texto(valor) or (valor or None)
            return sanitizar_doi(doi_bruto) if doi_bruto else None

    for eid in ext_ids:
        valor = (eid.get("external-id-value") or "").strip()
        doi = extrair_doi_de_texto(valor)
        if doi:
            return sanitizar_doi(doi)

    return None

# =========================
# Crossref (bibliometria / metadados)
# =========================
def crossref_por_doi(doi: str, email: str) -> dict:
    doi_limpo = sanitizar_doi(doi)
    url = f"{CROSSREF_WORKS_API}/{doi_limpo}"
    params = {"mailto": email} if email else {}
    data = get_json(url, params=params)
    msg = data.get("message", {})

    return {
        "crossref_is_referenced_by_count": msg.get("is-referenced-by-count"),
        "crossref_references_count": msg.get("references-count"),
        "crossref_container_title": (msg.get("container-title") or [None])[0],
        "crossref_publisher": msg.get("publisher"),
        "crossref_issued_year": (((msg.get("issued") or {}).get("date-parts") or [[None]])[0] or [None])[0],
    }

# =========================
# Event Data (menções por fonte) — CORRIGIDO
# =========================
def eventdata_por_doi(
    doi: str,
    email: str,
    fontes_fixas: list[str],
    sleep_seconds: float,
    rows: int = 1000,
    max_pages: int = 50,
    filtrar_relation_types: bool = True,
) -> dict:
    """
    Correções aplicadas:
    - FIX #1: DOI sanitizado antes de montar a URI obj-id
    - FIX #2: Paginação encerra quando len(events) < rows (última página parcial)
    - FIX #3: source normalizado para lowercase
    - FIX #4: filtro opcional por relation_type_id
    - FIX #5: retorna coluna 'eventdata_status' indicando ok/erro/parcial
    """

    doi_limpo = sanitizar_doi(doi)  # FIX #1
    contagem_por_fonte = {}
    cursor = None
    page = 0
    status = "ok"

    while True:
        page += 1
        if page > max_pages:
            status = "parcial_max_pages"
            break

        params = {
            "obj-id": f"https://doi.org/{doi_limpo}",  # FIX #1
            "rows": rows,
        }
        if email:
            params["mailto"] = email
        if cursor:
            params["cursor"] = cursor

        try:
            r = requests.get(EVENTDATA_API, params=params, timeout=30)
            r.raise_for_status()
            data = r.json()
        except requests.HTTPError as e:
            status = f"erro_http_{r.status_code}"
            break
        except Exception as e:
            status = f"erro_{type(e).__name__}"
            break

        message = (data.get("message") or {})
        events = (message.get("events") or [])

        if not events:
            break

        for ev in events:
            # FIX #4 — filtro por tipo de relação altmétrica
            if filtrar_relation_types and RELATION_TYPES_ALTMETRICOS:
                rel_type = (ev.get("relation_type_id") or "").strip().lower()
                if rel_type and rel_type not in RELATION_TYPES_ALTMETRICOS:
                    continue

            # FIX #3 — normalização para lowercase
            src = (ev.get("source") or "unknown").strip().lower()
            contagem_por_fonte[src] = contagem_por_fonte.get(src, 0) + 1

        next_cursor = message.get("next-cursor")

        # FIX #2 — encerra também quando página está incompleta (última página)
        if not next_cursor or next_cursor == cursor or len(events) < rows:
            break

        cursor = next_cursor
        time.sleep(sleep_seconds)

    # Monta saída com colunas fixas garantidas
    out = {f"eventdata_source_{s}": int(contagem_por_fonte.get(s, 0)) for s in fontes_fixas}

    # Colunas dinâmicas para fontes não previstas nas fixas
    for fonte, cont in contagem_por_fonte.items():
        col = f"eventdata_source_{fonte}"
        if col not in out:
            out[col] = int(cont)

    # FIX #5 — coluna de status para distinguir zeros reais de erros
    out["eventdata_status"] = status

    return out

# =========================
# Pipeline
# =========================
def coletar_para_lista_orcids(
    orcids: list[str],
    email: str,
    fontes_fixas: list[str],
    sleep_seconds: float,
    eventdata_rows: int,
    eventdata_max_pages: int,
    filtrar_relation_types: bool,
    progress_cb=None,
    log_cb=None,
) -> pd.DataFrame:
    linhas = []
    total_orcids = len(orcids)

    for idx_orcid, orcid_in in enumerate(orcids, start=1):
        orcid = normalizar_orcid(orcid_in)

        if log_cb:
            log_cb(f"[ORCID {idx_orcid}/{total_orcids}] {orcid}")

        try:
            time.sleep(sleep_seconds)
            works = listar_works_orcid(orcid)
            if log_cb:
                log_cb(f"  - Works no ORCID: {len(works)}")
        except Exception as e:
            if log_cb:
                log_cb(f"  ! Erro ao listar works do ORCID {orcid}: {e}")
            continue

        if progress_cb:
            progress_cb(idx_orcid / max(total_orcids, 1))

        for i, w in enumerate(works, start=1):
            put_code = w["put_code"]
            title = w.get("title")

            if log_cb:
                log_cb(f"    [{i}/{len(works)}] put-code={put_code} | {title}")

            doi = None
            try:
                time.sleep(sleep_seconds)
                detail = detalhes_work_orcid(orcid, put_code)
                doi = extrair_doi_do_work_orcid(detail)
            except Exception as e:
                if log_cb:
                    log_cb(f"      ! Erro ao buscar detalhes put-code={put_code}: {e}")

            linha = {
                "orcid": orcid,
                "put_code": put_code,
                "title": title,
                "type": w.get("type"),
                "publication_year_orcid": w.get("publication_year_orcid"),
                "source_orcid": w.get("source_orcid"),
                "doi": doi,
            }

            if doi:
                # Crossref metadados
                try:
                    time.sleep(sleep_seconds)
                    linha.update(crossref_por_doi(doi, email))
                except Exception as e:
                    if log_cb:
                        log_cb(f"      ! Crossref erro para doi={doi}: {e}")
                    linha.update({
                        "crossref_is_referenced_by_count": None,
                        "crossref_references_count": None,
                        "crossref_container_title": None,
                        "crossref_publisher": None,
                        "crossref_issued_year": None,
                    })

                # Event Data altmétrico
                try:
                    time.sleep(sleep_seconds)
                    ed = eventdata_por_doi(
                        doi=doi,
                        email=email,
                        fontes_fixas=fontes_fixas,
                        sleep_seconds=sleep_seconds,
                        rows=eventdata_rows,
                        max_pages=eventdata_max_pages,
                        filtrar_relation_types=filtrar_relation_types,
                    )
                    linha.update(ed)
                    if log_cb and ed.get("eventdata_status") != "ok":
                        log_cb(f"      ! Event Data status={ed['eventdata_status']} para doi={doi}")
                except Exception as e:
                    if log_cb:
                        log_cb(f"      ! Event Data erro para doi={doi}: {e}")
                    for s in fontes_fixas:
                        linha[f"eventdata_source_{s}"] = 0
                    linha["eventdata_status"] = f"erro_{type(e).__name__}"
            else:
                for s in fontes_fixas:
                    linha[f"eventdata_source_{s}"] = 0
                linha["eventdata_status"] = "sem_doi"

            linhas.append(linha)

    return pd.DataFrame(linhas)

def ordenar_colunas(df: pd.DataFrame, fontes_fixas: list[str]) -> pd.DataFrame:
    cols_base = [
        "orcid", "put_code", "title", "type", "publication_year_orcid", "source_orcid", "doi",
        "crossref_is_referenced_by_count", "crossref_references_count",
        "crossref_container_title", "crossref_publisher", "crossref_issued_year",
    ]
    cols_fixas = [f"eventdata_source_{s}" for s in fontes_fixas if f"eventdata_source_{s}" in df.columns]
    cols_outras = sorted([c for c in df.columns if c.startswith("eventdata_source_") and c not in set(cols_fixas)])
    col_status = ["eventdata_status"] if "eventdata_status" in df.columns else []

    cols_out = (
        [c for c in cols_base if c in df.columns]
        + cols_fixas
        + cols_outras
        + col_status
        + [c for c in df.columns if c not in set(cols_base + cols_fixas + cols_outras + col_status)]
    )
    return df[cols_out].copy()

def df_to_excel_bytes(df: pd.DataFrame) -> bytes:
    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="dados")
    return output.getvalue()

# =========================
# UI (Streamlit)
# =========================
def main():
    st.set_page_config(page_title=APP_NAME, page_icon="📚", layout="wide")
    inject_css()

    st.markdown(
        f"""
        <div class="hero">
          <div class="hero-title">📚 {APP_NAME} <small style="font-size:0.9rem;opacity:0.6">{APP_VERSION}</small></div>
          <div class="hero-subtitle">{APP_SUBTITLE}</div>
          <div class="hero-caption">
            Interface orientada à extração reprodutível de indicadores bibliográficos e altmétricos
            (Crossref REST + Crossref Event Data), a partir de registros ORCID.
          </div>
        </div>
        """,
        unsafe_allow_html=True
    )

    st.write("")

    with st.sidebar:
        st.markdown("### Parâmetros de execução")
        email = st.text_input(
            "E-mail (mailto) para as APIs",
            help="Usado como parâmetro 'mailto' em requisições Crossref. Preferencialmente institucional."
        )

        uploaded = st.file_uploader(
            "Upload do Excel com ORCIDs (.xlsx)",
            type=["xlsx"],
            help="A planilha deve conter uma coluna chamada 'orcid'. Caso não exista, será usada a primeira coluna."
        )

        st.markdown("### Controle de requisições")
        sleep_seconds = st.slider("Pausa entre requisições (s)", 0.0, 1.5, float(DEFAULT_SLEEP_SECONDS), 0.05)
        eventdata_rows = st.selectbox("Event Data: rows por página", [250, 500, 1000], index=2)
        eventdata_max_pages = st.slider("Event Data: limite de páginas", 1, 200, int(DEFAULT_EVENTDATA_MAX_PAGES), 1)

        st.markdown("### Fontes altmétricas (colunas fixas)")
        fontes_fixas = st.multiselect(
            "Selecione as fontes fixas (sempre presentes no Excel)",
            options=sorted(set(DEFAULT_FONTES_FIXAS)),
            default=DEFAULT_FONTES_FIXAS,
        )

        st.markdown("### Filtros Event Data")
        filtrar_relation_types = st.toggle(
            "Filtrar por tipos de relação altmétrica",
            value=True,
            help=(
                "Se ativo, considera apenas eventos dos tipos: "
                + ", ".join(sorted(RELATION_TYPES_ALTMETRICOS))
                + ". Desative para contabilizar TODOS os eventos (pode inflar contagens)."
            )
        )
        if filtrar_relation_types:
            st.caption("Tipos ativos: " + ", ".join(sorted(RELATION_TYPES_ALTMETRICOS)))

        st.divider()
        executar = st.button("▶ Executar extração", type="primary", use_container_width=True)

    colA, colB = st.columns([1.25, 1])

    with colA:
        st.markdown('<div class="card"><h3>Entradas e validação</h3></div>', unsafe_allow_html=True)
        st.write("")

        if uploaded is None:
            st.info("Envie um arquivo Excel (.xlsx) com a lista de ORCIDs para habilitar a execução.")
            return

        try:
            df_orcids = pd.read_excel(uploaded)
        except Exception as e:
            st.error(f"Não foi possível ler o Excel enviado. Detalhe: {e}")
            return

        orcid_col = df_orcids.columns[0]
        for c in df_orcids.columns:
            if c.lower() == "orcid":
                orcid_col = c
                break

        raw_list = df_orcids[orcid_col].astype(str).tolist()
        orcids = []
        seen = set()
        invalid = []

        for x in raw_list:
            o = normalizar_orcid(x)
            if not o or o.lower() in {"nan", "none"}:
                continue
            if o not in seen:
                (orcids.append(o) if validar_orcid(o) else invalid.append(o))
                seen.add(o)

        c1, c2, c3 = st.columns(3)
        c1.markdown(f"<span class='badge'>Arquivo</span> {uploaded.name}", unsafe_allow_html=True)
        c2.markdown(f"<span class='badge'>ORCIDs válidos</span> {len(orcids)}", unsafe_allow_html=True)
        c3.markdown(f"<span class='badge'>Inválidos</span> {len(invalid)}", unsafe_allow_html=True)

        if invalid:
            with st.expander("Ver ORCIDs inválidos detectados"):
                st.write(invalid)

        st.write("")
        st.dataframe(df_orcids.head(20), use_container_width=True)

    with colB:
        st.markdown('<div class="card"><h3>Execução, logs e saída</h3></div>', unsafe_allow_html=True)
        st.write("")

        progress = st.progress(0)
        log_box = st.empty()
        logs = []

        def log_cb(msg: str):
            logs.append(msg)
            tail = "\n".join(logs[-40:])
            log_box.code(tail)

        def progress_cb(v: float):
            progress.progress(min(max(v, 0.0), 1.0))

        if executar:
            if not email:
                st.warning("Informe um e-mail para o parâmetro mailto (recomendado).")
            if not orcids:
                st.error("Nenhum ORCID válido foi identificado no arquivo enviado.")
                return
            if not fontes_fixas:
                st.error("Selecione pelo menos uma fonte fixa.")
                return

            inicio = datetime.now()
            log_cb(f"Início: {inicio.strftime('%Y-%m-%d %H:%M:%S')}")
            log_cb(f"ORCIDs válidos: {len(orcids)} | Fontes fixas: {len(fontes_fixas)}")
            log_cb(f"Filtro relation_type: {'ativo' if filtrar_relation_types else 'inativo'}")

            try:
                df = coletar_para_lista_orcids(
                    orcids=orcids,
                    email=email.strip(),
                    fontes_fixas=fontes_fixas,
                    sleep_seconds=float(sleep_seconds),
                    eventdata_rows=int(eventdata_rows),
                    eventdata_max_pages=int(eventdata_max_pages),
                    filtrar_relation_types=filtrar_relation_types,
                    progress_cb=progress_cb,
                    log_cb=log_cb,
                )
            except Exception as e:
                st.error(f"Falha na execução do pipeline. Detalhe: {e}")
                return

            log_cb(f"Coleta finalizada. Linhas: {len(df)}")
            df_out = ordenar_colunas(df, fontes_fixas=fontes_fixas)

            # Resumo de status Event Data
            if "eventdata_status" in df_out.columns:
                status_counts = df_out["eventdata_status"].value_counts().to_dict()
                log_cb(f"Event Data status: {status_counts}")

            st.success("Extração concluída com sucesso.")
            st.write("Prévia do dataset consolidado:")
            st.dataframe(df_out.head(50), use_container_width=True)

            output_name = f"orcid_crossref_eventdata_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
            excel_bytes = df_to_excel_bytes(df_out)

            st.download_button(
                label="⬇ Baixar Excel (aba: dados)",
                data=excel_bytes,
                file_name=output_name,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True
            )

            fim = datetime.now()
            log_cb(f"Fim: {fim.strftime('%Y-%m-%d %H:%M:%S')}")
            log_cb(f"Duração: {str(fim - inicio)}")

    st.write("")
    with st.expander("Correções aplicadas nesta versão (v2.0)"):
        st.markdown(
            """
| # | Problema | Correção |
|---|---|---|
| 1 | DOI duplicado na URI (`https://doi.org/https://doi.org/...`) | Função `sanitizar_doi()` remove prefixos URI antes de montar `obj-id` |
| 2 | Paginação incompleta (última página parcial ignorada) | Encerra loop quando `len(events) < rows` |
| 3 | `source` sem normalização de case | `.lower()` aplicado em todos os campos `source` |
| 4 | Sem filtro por `relation_type_id` (contagem inflada) | Toggle na sidebar filtra apenas tipos altmétricos relevantes |
| 5 | Erros silenciosos (zeros indistinguíveis de falhas) | Coluna `eventdata_status` com `ok / erro_XXX / parcial_max_pages / sem_doi` |

**Boas práticas mantidas:**
- `mailto` em todas as requisições
- pausa configurável entre chamadas
- colunas fixas por fonte (mesmo com 0)
- fontes dinâmicas adicionadas automaticamente
            """
        )
    with st.expander("Metadados e boas práticas"):
        st.markdown(
            """
- **Reprodutibilidade**: exporta aba única (`dados`) com colunas fixas por fonte.
- **Crossref**: `is-referenced-by-count` = citações dentro da cobertura Crossref.
- **Event Data**: eventos por `source`; use o filtro `relation_type` para métricas mais precisas.
- **Taxa de requisições**: ajuste "Pausa entre requisições" em caso de rate limit (HTTP 429).
- **eventdata_status**: inspecione esta coluna para identificar DOIs com erros de coleta.
            """
        )

if __name__ == "__main__":
    main()
