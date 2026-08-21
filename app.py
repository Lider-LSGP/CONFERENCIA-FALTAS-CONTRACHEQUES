"""
LIDER LIMPE — Suite de Conferência
===================================
App Streamlit multi-módulo:
  1) Conferência de Faltas Injustificadas: planilha × contracheques (DIAS FALTAS)
  2) Atualização de Insalubridade: preenche coluna INSAL. do relatório simplificado
"""
from __future__ import annotations

import io
import time
from datetime import datetime

import pandas as pd
import plotly.express as px
import streamlit as st

from batch_processor import process_pdf_list, process_zip
from comparator import (
    STATUS_DESCONTOU_MAIS,
    STATUS_FALTA_DESCONTAR,
    STATUS_OK,
    STATUS_SEM_CONTRACHEQUE,
    STATUS_SEM_PLANILHA,
    comparar,
)
from excel_exporter import export_to_excel
from insalubridade_updater import (
    export_relatorio_atualizado,
    preencher_insalubridade,
    read_relatorio_simplificado,
)
from spreadsheet_parser import (
    filter_faltas_injustificadas,
    filter_periodo,
    get_periodo_competencia,
    normalize_dataframe,
    read_spreadsheet,
)

# ---------------------------------------------------------------------------
# Config da página
# ---------------------------------------------------------------------------
st.set_page_config(
    page_title="LIDER LIMPE — Suite de Conferência",
    page_icon="🟠",
    layout="wide",
    initial_sidebar_state="expanded",
)

# CSS customizado
st.markdown(
    """
    <style>
        :root {
            --primary: #FF6B1A;
            --primary-dark: #E55810;
            --navy: #0E2A47;
            --navy-light: #1F4068;
            --bg-soft: #F0F4FA;
        }
        .main { padding-top: 1rem; }
        h1, h2, h3 { color: var(--navy); font-weight: 700; }
        .stProgress > div > div > div > div { background-color: var(--primary); }
        .metric-card {
            background: linear-gradient(135deg, var(--navy) 0%, var(--navy-light) 100%);
            color: #fff;
            border-radius: 12px;
            padding: 1.25rem 1.5rem;
            box-shadow: 0 4px 12px rgba(14, 42, 71, 0.15);
        }
        .metric-card.critical { background: linear-gradient(135deg, #C62828 0%, #E53935 100%); }
        .metric-card.warning  { background: linear-gradient(135deg, var(--primary-dark) 0%, var(--primary) 100%); }
        .metric-card.ok       { background: linear-gradient(135deg, #2E7D32 0%, #43A047 100%); }
        .metric-card.info     { background: linear-gradient(135deg, #1565C0 0%, #1976D2 100%); }
        .metric-card .label {
            font-size: 0.85rem; opacity: 0.92; text-transform: uppercase;
            letter-spacing: 0.04em;
        }
        .metric-card .value {
            font-size: 2.1rem; font-weight: 800; line-height: 1.1; margin-top: 0.25rem;
        }
        .stTabs [data-baseweb="tab-list"] { gap: 6px; }
        .stTabs [data-baseweb="tab"] {
            background-color: var(--bg-soft); padding: 0.5rem 1rem; border-radius: 8px 8px 0 0;
            font-weight: 600;
        }
        .stTabs [aria-selected="true"] {
            background-color: var(--primary) !important; color: white !important;
        }
        .stDownloadButton button, .stButton button[kind="primary"] {
            background-color: var(--primary); color: #fff; font-weight: 600;
            border: none; padding: 0.5rem 1.5rem;
        }
        .stDownloadButton button:hover { background-color: var(--primary-dark); }
        .module-card {
            border: 2px solid var(--bg-soft);
            border-radius: 12px;
            padding: 1.5rem;
            background: #fff;
            transition: all 0.2s;
            height: 100%;
        }
        .module-card:hover {
            border-color: var(--primary);
            box-shadow: 0 4px 20px rgba(255, 107, 26, 0.12);
        }
        .module-card h3 { margin-top: 0; color: var(--navy); }
        .module-tag {
            display: inline-block; padding: 3px 10px; border-radius: 12px;
            font-size: 0.75rem; font-weight: 700; background: var(--primary); color: white;
        }
    </style>
    """,
    unsafe_allow_html=True,
)


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------
def render_metric(label: str, value, css_class: str = ""):
    st.markdown(
        f"""<div class="metric-card {css_class}">
            <div class="label">{label}</div>
            <div class="value">{value}</div>
        </div>""",
        unsafe_allow_html=True,
    )


def init_session_state():
    defaults = {
        # Módulo 1: Faltas
        "df_planilha_norm": None,
        "contracheques_m1": [],
        "df_resultado": None,
        "resumo": None,
        "mes_competencia": None,
        "ano_competencia": None,
        # Módulo 2: Insalubridade
        "df_relatorio_simp": None,
        "meta_relatorio_simp": None,
        "contracheques_m2": [],
        "df_insal_out": None,
        "resumo_insal": None,
        "titulo_relatorio_simp": None,
        # Cache de contracheques para não reprocessar
        "cache_pdfs": None,
        "cache_pdfs_hash": None,
    }
    for k, v in defaults.items():
        if k not in st.session_state:
            st.session_state[k] = v


init_session_state()


# ---------------------------------------------------------------------------
# Header
# ---------------------------------------------------------------------------
col_logo, col_title = st.columns([0.10, 0.90])
with col_logo:
    st.markdown("# 🟠")
with col_title:
    st.markdown(
        "<h1 style='margin-bottom:0'>Suite de Conferência de Contracheques</h1>"
        "<p style='color:#5a6478;font-size:1.05rem;margin-top:0;'>"
        "LIDER LIMPE • Automação de conferências entre sistemas e folha de pagamento</p>",
        unsafe_allow_html=True,
    )

st.divider()

# ---------------------------------------------------------------------------
# SIDEBAR — Seleção do módulo
# ---------------------------------------------------------------------------
with st.sidebar:
    st.markdown("## 🧭 Módulos")
    modulo = st.radio(
        "Selecione a operação:",
        options=[
            "🚨 Conferência de Faltas",
            "🧪 Atualizar Insalubridade",
        ],
        key="modulo_sel",
    )
    st.markdown("---")


# ===========================================================================
# MÓDULO 1: CONFERÊNCIA DE FALTAS
# ===========================================================================
if modulo == "🚨 Conferência de Faltas":

    with st.sidebar:
        st.markdown("### ⚙️ Configuração")
        st.markdown("#### 1️⃣ Competência")
        mes_default = 8  # ago/2026
        ano_default = 2026
        mes_competencia = st.selectbox(
            "Mês do contracheque",
            options=list(range(1, 13)),
            index=mes_default - 1,
            format_func=lambda x: f"{x:02d} — {['Janeiro','Fevereiro','Março','Abril','Maio','Junho','Julho','Agosto','Setembro','Outubro','Novembro','Dezembro'][x-1]}",
            key="m1_mes",
        )
        ano_competencia = st.number_input(
            "Ano", min_value=2020, max_value=2099, value=ano_default, step=1, key="m1_ano",
        )

        ini, fim = get_periodo_competencia(mes_competencia, int(ano_competencia))
        st.info(
            f"🗓️ **Período de apuração:**\n\n"
            f"De **{ini.strftime('%d/%m/%Y')}** até **{fim.strftime('%d/%m/%Y')}**"
        )

        st.markdown("---")
        st.markdown("#### 2️⃣ Planilha de Ocorrências")
        planilha_file = st.file_uploader(
            "Arraste a planilha (.xls, .xlsx ou .csv)",
            type=["xls", "xlsx", "csv"], key="upl_planilha",
        )

        st.markdown("#### 3️⃣ Contracheques em PDF")
        modo_upload = st.radio(
            "Como deseja enviar?",
            options=["📦 ZIP com todos os PDFs", "📄 Vários PDFs individuais"],
            index=0, key="m1_modo",
        )

        if modo_upload.startswith("📦"):
            zip_file = st.file_uploader(
                "ZIP contendo os contracheques", type=["zip"], key="upl_zip",
                help="Padrão de nome esperado: MM-AAAA-CPF.pdf",
            )
            pdf_files = None
        else:
            zip_file = None
            pdf_files = st.file_uploader(
                "Selecione vários PDFs", type=["pdf"], accept_multiple_files=True, key="upl_pdfs",
            )

        st.markdown("---")
        processar = st.button("🚀 Processar e Conferir", type="primary", use_container_width=True)

    # --- Processamento ---
    if processar:
        if planilha_file is None:
            st.error("⛔ Envie a planilha de ocorrências.")
            st.stop()
        if not zip_file and not pdf_files:
            st.error("⛔ Envie o ZIP ou os PDFs dos contracheques.")
            st.stop()

        # 1) Ler planilha
        with st.status("📊 Lendo a planilha de ocorrências...", expanded=True) as status:
            try:
                if planilha_file.name.lower().endswith("csv"):
                    df_raw = read_spreadsheet(planilha_file.getvalue())
                else:
                    df_raw = read_spreadsheet(io.BytesIO(planilha_file.getvalue()))
                df_norm, col_map = normalize_dataframe(df_raw)
                st.write(f"✅ Planilha carregada: **{len(df_raw)} linhas** • **{len(df_raw.columns)} colunas**")
                st.write(f"📋 Colunas mapeadas: `{', '.join(col_map.keys())}`")

                faltas = filter_faltas_injustificadas(df_norm)
                faltas_periodo = filter_periodo(faltas, mes_competencia, int(ano_competencia))
                st.write(
                    f"🎯 Faltas injustificadas no período: **{len(faltas_periodo)}** "
                    f"(de {len(faltas)} no total na planilha)"
                )
                st.session_state["df_planilha_norm"] = df_norm
                status.update(label="✅ Planilha processada", state="complete", expanded=False)
            except Exception as exc:
                status.update(label="❌ Erro ao ler planilha", state="error")
                st.exception(exc)
                st.stop()

        # 2) Processar PDFs
        progress = st.progress(0, text="Iniciando leitura dos contracheques...")
        status_text = st.empty()

        def cb(done, total, fname):
            pct = done / total if total > 0 else 0
            progress.progress(pct, text=f"Lendo PDFs… {done}/{total} ({fname[:60]})")

        start_time = time.time()
        if zip_file is not None:
            contracheques = process_zip(zip_file.getvalue(), progress_callback=cb)
        else:
            items = [(f.getvalue(), f.name) for f in pdf_files]
            contracheques = process_pdf_list(items, progress_callback=cb)
        elapsed = time.time() - start_time

        progress.empty()
        n_ok = sum(1 for c in contracheques if c.parse_ok)
        n_erro = sum(1 for c in contracheques if not c.parse_ok)
        status_text.success(
            f"✅ **{len(contracheques)}** contracheques processados em **{elapsed:.1f}s** "
            f"(✔️ {n_ok} OK • ❌ {n_erro} com erro)"
        )
        st.session_state["contracheques_m1"] = contracheques

        # 3) Comparar
        with st.spinner("🔍 Cruzando informações..."):
            df_resultado, resumo = comparar(
                st.session_state["df_planilha_norm"], contracheques,
                mes_competencia, int(ano_competencia),
            )

        st.session_state["df_resultado"] = df_resultado
        st.session_state["resumo"] = resumo
        st.session_state["mes_competencia"] = mes_competencia
        st.session_state["ano_competencia"] = int(ano_competencia)

    # --- Renderização dos resultados ---
    df_resultado = st.session_state.get("df_resultado")
    resumo = st.session_state.get("resumo")

    if df_resultado is not None and resumo is not None:
        mes_competencia = st.session_state["mes_competencia"]
        ano_competencia = st.session_state["ano_competencia"]

        st.markdown("## 📊 Resumo Executivo")
        c1, c2, c3, c4 = st.columns(4)
        with c1: render_metric("Colaboradores c/ Faltas (Planilha)", resumo["total_colaboradores_planilha"])
        with c2: render_metric("Contracheques Lidos", resumo["total_contracheques"])
        with c3:
            critical_class = "critical" if resumo["faltas_nao_descontadas"] > 0 else "ok"
            render_metric("🚨 Faltas Não Descontadas", resumo["faltas_nao_descontadas"], critical_class)
        with c4:
            ok_class = "ok" if resumo["ok"] > 0 else "warning"
            render_metric("✅ Conferências OK", resumo["ok"], ok_class)

        c5, c6, c7, c8 = st.columns(4)
        with c5: render_metric("⚠️ Total Divergências", resumo["total_divergencias"], "warning")
        with c6: render_metric("Descontou MAIS", resumo["descontou_mais"], "warning")
        with c7: render_metric("Sem Contracheque", resumo["sem_contracheque"], "warning")
        with c8: render_metric("Desc. sem Lançamento", resumo["desconto_sem_planilha"])

        st.divider()

        tab1, tab2, tab3, tab4, tab5 = st.tabs([
            "🚨 Divergências", "📋 Relatório Completo", "📈 Gráficos",
            "🛠️ Contracheques a Modificar", "📦 Exportar",
        ])

        with tab1:
            st.markdown("### Divergências encontradas")
            st.caption("Linhas em que a planilha **diverge** do contracheque (ordenadas por gravidade).")
            df_div = df_resultado[df_resultado["status"] != STATUS_OK].copy()

            fcol1, fcol2, fcol3 = st.columns([1.4, 1.4, 1.2])
            with fcol1:
                status_filter = st.multiselect(
                    "Filtrar por status",
                    options=df_div["status"].unique().tolist() if not df_div.empty else [],
                    default=df_div["status"].unique().tolist() if not df_div.empty else [],
                )
            with fcol2:
                busca = st.text_input("🔎 Buscar por nome ou CPF", placeholder="Digite parte do nome ou CPF...")
            with fcol3:
                empresas_disp = sorted(df_div["empresa"].dropna().astype(str).unique().tolist()) if not df_div.empty else []
                empresa_filter = st.multiselect("Empresa", options=empresas_disp, default=empresas_disp)

            df_show = df_div.copy()
            if status_filter:
                df_show = df_show[df_show["status"].isin(status_filter)]
            if busca:
                mask = (
                    df_show["nome"].astype(str).str.contains(busca, case=False, na=False) |
                    df_show["cpf"].astype(str).str.contains(busca, case=False, na=False)
                )
                df_show = df_show[mask]
            if empresa_filter and "empresa" in df_show.columns:
                df_show = df_show[df_show["empresa"].astype(str).isin(empresa_filter)]

            if df_show.empty:
                st.success("🎉 Nenhuma divergência encontrada para os filtros aplicados.")
            else:
                ordem = {
                    STATUS_FALTA_DESCONTAR: 0, STATUS_DESCONTOU_MAIS: 1,
                    STATUS_SEM_CONTRACHEQUE: 2, STATUS_SEM_PLANILHA: 3,
                }
                df_show["_ord"] = df_show["status"].map(ordem).fillna(99)
                df_show = df_show.sort_values(["_ord", "nome"]).drop(columns=["_ord"])

                cols_show = [
                    "cpf", "nome", "empresa", "posto",
                    "faltas_planilha_qtd", "faltas_planilha_dias_str",
                    "dias_faltas_contracheque_qtd", "dias_faltas_contracheque_valor",
                    "diferenca_dias", "status", "contracheque_arquivo", "observacoes",
                ]
                cols_show = [c for c in cols_show if c in df_show.columns]
                st.dataframe(df_show[cols_show], use_container_width=True, hide_index=True)

        with tab2:
            st.markdown("### Relatório completo (todas as conferências)")
            c1, c2 = st.columns([1, 2])
            with c1:
                mostrar_ok = st.checkbox("Mostrar conferências OK", value=True)
            with c2:
                busca2 = st.text_input("🔎 Buscar", key="busca_completo")

            df_show2 = df_resultado.copy()
            if not mostrar_ok:
                df_show2 = df_show2[df_show2["status"] != STATUS_OK]
            if busca2:
                mask = (
                    df_show2["nome"].astype(str).str.contains(busca2, case=False, na=False) |
                    df_show2["cpf"].astype(str).str.contains(busca2, case=False, na=False)
                )
                df_show2 = df_show2[mask]
            st.dataframe(df_show2, use_container_width=True, hide_index=True, height=480)

        with tab3:
            st.markdown("### Distribuição por status")
            if not df_resultado.empty:
                status_count = df_resultado["status"].value_counts().reset_index()
                status_count.columns = ["Status", "Quantidade"]
                color_map = {
                    STATUS_OK: "#2E7D32", STATUS_FALTA_DESCONTAR: "#C62828",
                    STATUS_DESCONTOU_MAIS: "#F57C00", STATUS_SEM_CONTRACHEQUE: "#F9A825",
                    STATUS_SEM_PLANILHA: "#5C6BC0",
                }
                fig = px.bar(status_count, x="Status", y="Quantidade",
                             color="Status", color_discrete_map=color_map, text="Quantidade")
                fig.update_traces(textposition="outside")
                fig.update_layout(showlegend=False, height=420, margin=dict(t=30, b=30))
                st.plotly_chart(fig, use_container_width=True)

                if "empresa" in df_resultado.columns and df_resultado["empresa"].notna().any():
                    st.markdown("### Divergências por empresa")
                    df_emp = df_resultado[df_resultado["status"] != STATUS_OK]
                    if not df_emp.empty:
                        emp_count = df_emp.groupby(["empresa", "status"]).size().reset_index(name="qtd")
                        fig2 = px.bar(emp_count, x="empresa", y="qtd", color="status",
                                      color_discrete_map=color_map, barmode="stack")
                        fig2.update_layout(height=400, xaxis_title="", yaxis_title="Divergências")
                        st.plotly_chart(fig2, use_container_width=True)

        with tab4:
            st.markdown("### 🛠️ Contracheques que precisam ser MODIFICADOS")
            df_mod = df_resultado[
                df_resultado["status"].isin([STATUS_FALTA_DESCONTAR, STATUS_DESCONTOU_MAIS])
            ].copy()

            if df_mod.empty:
                st.success("🎉 Nenhum contracheque precisa ser modificado!")
            else:
                st.warning(f"⚠️ **{len(df_mod)}** contracheque(s) precisam de ajuste:")
                cols_mod = [
                    "cpf", "nome", "contracheque_arquivo",
                    "faltas_planilha_qtd", "dias_faltas_contracheque_qtd",
                    "diferenca_dias", "status", "observacoes",
                ]
                cols_mod = [c for c in cols_mod if c in df_mod.columns]
                st.dataframe(df_mod[cols_mod], use_container_width=True, hide_index=True)

        with tab5:
            st.markdown("### 📦 Exportar Relatório")
            xlsx_bytes = export_to_excel(df_resultado, resumo, mes_competencia, ano_competencia)
            fname = f"conferencia_faltas_{mes_competencia:02d}-{ano_competencia}.xlsx"
            st.download_button(
                "⬇️ Baixar Relatório Completo (XLSX)",
                data=xlsx_bytes, file_name=fname,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True, type="primary",
            )

            df_div = df_resultado[df_resultado["status"] != STATUS_OK]
            if not df_div.empty:
                csv_bytes = df_div.to_csv(index=False, sep=";", encoding="utf-8-sig").encode("utf-8-sig")
                st.download_button(
                    "⬇️ Baixar Apenas Divergências (CSV)",
                    data=csv_bytes, file_name=f"divergencias_{mes_competencia:02d}-{ano_competencia}.csv",
                    mime="text/csv", use_container_width=True,
                )
    else:
        st.info(
            "👈 **Comece pela barra lateral:** selecione a competência, "
            "envie a planilha de ocorrências e o ZIP com os contracheques. "
            "Depois clique em **Processar e Conferir**."
        )


# ===========================================================================
# MÓDULO 2: ATUALIZAÇÃO DE INSALUBRIDADE
# ===========================================================================
elif modulo == "🧪 Atualizar Insalubridade":

    with st.sidebar:
        st.markdown("### ⚙️ Configuração")
        st.markdown("#### 1️⃣ Relatório Simplificado")
        st.caption("Relatório com coluna `INSAL.` vazia que será preenchida.")
        relatorio_file = st.file_uploader(
            "Arraste o Relatório Simplificado (.xls/.xlsx)",
            type=["xls", "xlsx"], key="upl_relatorio_simp",
        )

        st.markdown("#### 2️⃣ Contracheques em PDF")
        modo_upload_m2 = st.radio(
            "Como deseja enviar?",
            options=["📦 ZIP com todos os PDFs", "📄 Vários PDFs individuais"],
            index=0, key="m2_modo",
        )
        if modo_upload_m2.startswith("📦"):
            zip_file_m2 = st.file_uploader(
                "ZIP com contracheques", type=["zip"], key="upl_zip_m2",
            )
            pdf_files_m2 = None
        else:
            zip_file_m2 = None
            pdf_files_m2 = st.file_uploader(
                "Selecione vários PDFs", type=["pdf"],
                accept_multiple_files=True, key="upl_pdfs_m2",
            )

        st.markdown("---")
        processar_m2 = st.button(
            "🧪 Atualizar Insalubridade", type="primary", use_container_width=True,
        )

        with st.expander("ℹ️ Como funciona?"):
            st.markdown(
                "1. Leio a planilha simplificada e identifico a coluna `INSAL.`.\n"
                "2. Extraio de cada contracheque a linha `INSALUBRIDADE 20%` / `40%` "
                "(também aceita variantes `INSALUB 20% DOENCA`, `LICNMATERN`, etc.).\n"
                "3. Cruzo por **nome do colaborador** (a planilha não tem CPF): "
                "match exato, ignorando maiúsculas e acentos.\n"
                "4. Preencho a coluna `INSAL.` com `20%` ou `40%` em **todas as linhas** do colaborador.\n"
                "5. Colaboradores **não encontrados** ficam com célula em branco + marca `⚠️ REVISAR`."
            )

    # --- Processamento ---
    if processar_m2:
        if relatorio_file is None:
            st.error("⛔ Envie o Relatório Simplificado.")
            st.stop()
        if not zip_file_m2 and not pdf_files_m2:
            st.error("⛔ Envie o ZIP ou os PDFs dos contracheques.")
            st.stop()

        # 1) Ler relatório
        with st.status("📊 Lendo o Relatório Simplificado...", expanded=True) as status:
            try:
                df_rel, titulo, meta = read_relatorio_simplificado(relatorio_file.getvalue())
                st.write(f"✅ Título: **{titulo}**")
                if "periodo" in meta:
                    st.write(f"📅 {meta['periodo']}")
                st.write(f"📋 **{len(df_rel)} linhas** • Colunas: `{', '.join(df_rel.columns)}`")
                st.session_state["df_relatorio_simp"] = df_rel
                st.session_state["meta_relatorio_simp"] = meta
                st.session_state["titulo_relatorio_simp"] = titulo
                status.update(label="✅ Relatório carregado", state="complete", expanded=False)
            except Exception as exc:
                status.update(label="❌ Erro ao ler relatório", state="error")
                st.exception(exc)
                st.stop()

        # 2) Processar PDFs
        progress = st.progress(0, text="Iniciando leitura dos contracheques...")
        status_text = st.empty()

        def cb(done, total, fname):
            pct = done / total if total > 0 else 0
            progress.progress(pct, text=f"Lendo PDFs… {done}/{total} ({fname[:60]})")

        start_time = time.time()
        if zip_file_m2 is not None:
            contracheques = process_zip(zip_file_m2.getvalue(), progress_callback=cb)
        else:
            items = [(f.getvalue(), f.name) for f in pdf_files_m2]
            contracheques = process_pdf_list(items, progress_callback=cb)
        elapsed = time.time() - start_time

        progress.empty()
        n_ok = sum(1 for c in contracheques if c.parse_ok)
        n_com_insal = sum(1 for c in contracheques if c.insalubridade_pct is not None)
        status_text.success(
            f"✅ **{len(contracheques)}** contracheques em **{elapsed:.1f}s** "
            f"(✔️ {n_ok} OK • 🧪 {n_com_insal} com INSAL. detectada)"
        )
        st.session_state["contracheques_m2"] = contracheques

        # 3) Preencher
        with st.spinner("🔍 Cruzando por nome e preenchendo INSAL..."):
            df_out, resumo_insal = preencher_insalubridade(
                st.session_state["df_relatorio_simp"], contracheques,
            )
        st.session_state["df_insal_out"] = df_out
        st.session_state["resumo_insal"] = resumo_insal

    # --- Renderização ---
    df_insal_out = st.session_state.get("df_insal_out")
    resumo_insal = st.session_state.get("resumo_insal")

    if df_insal_out is not None and resumo_insal is not None:
        st.markdown("## 📊 Resumo da Atualização")
        c1, c2, c3, c4 = st.columns(4)
        with c1:
            render_metric("Linhas na Planilha", resumo_insal["total_linhas"], "info")
        with c2:
            render_metric("✅ Preenchidas", resumo_insal["linhas_preenchidas"], "ok")
        with c3:
            ncl = resumo_insal["colaboradores_nao_encontrados"]
            cl = "warning" if ncl > 0 else "ok"
            render_metric("⚠️ Colab. não encontrados", ncl, cl)
        with c4:
            render_metric("Contracheques c/ INSAL.", resumo_insal["contracheques_com_insal"], "info")

        c5, c6, c7, c8 = st.columns(4)
        with c5: render_metric("Colab. na Planilha", resumo_insal["colaboradores_unicos_planilha"])
        with c6: render_metric("Colab. Encontrados", resumo_insal["colaboradores_encontrados"], "ok")
        with c7:
            pct = (resumo_insal["colaboradores_encontrados"] /
                   max(resumo_insal["colaboradores_unicos_planilha"], 1) * 100)
            render_metric("Taxa de Match", f"{pct:.1f}%", "ok" if pct > 80 else "warning")
        with c8:
            faltantes = resumo_insal["linhas_nao_encontradas"]
            render_metric("Linhas p/ Revisar", faltantes, "warning" if faltantes > 0 else "ok")

        st.divider()

        tab_a, tab_b, tab_c, tab_d = st.tabs([
            "🎯 Planilha Atualizada",
            "⚠️ Não Encontrados",
            "📈 Distribuição",
            "📦 Exportar",
        ])

        with tab_a:
            st.markdown("### Planilha com a coluna INSAL. preenchida")
            st.caption(
                "Linhas em verde: colaborador **encontrado** no contracheque. "
                "Linhas em amarelo: colaborador **não encontrado** — revise manualmente."
            )
            filtro_status = st.radio(
                "Filtrar:",
                options=["Tudo", "Apenas OK", "Apenas NÃO ENCONTRADO"],
                horizontal=True, key="filtro_insal",
            )
            busca_i = st.text_input("🔎 Buscar por nome", key="busca_insal")

            df_show_i = df_insal_out.copy()
            if filtro_status == "Apenas OK":
                df_show_i = df_show_i[df_show_i["_status_insal"] == "OK"]
            elif filtro_status == "Apenas NÃO ENCONTRADO":
                df_show_i = df_show_i[df_show_i["_status_insal"] == "NÃO ENCONTRADO"]
            if busca_i:
                col_nome = resumo_insal["col_nome"]
                mask = df_show_i[col_nome].astype(str).str.contains(busca_i, case=False, na=False)
                df_show_i = df_show_i[mask]

            display_cols = [c for c in df_show_i.columns if c != "_status_insal"] + ["_status_insal"]
            st.dataframe(
                df_show_i[display_cols], use_container_width=True,
                hide_index=True, height=500,
                column_config={
                    "_status_insal": st.column_config.TextColumn("Status", width="small"),
                    resumo_insal["col_insal"]: st.column_config.TextColumn("INSAL.", width="small"),
                },
            )

        with tab_b:
            st.markdown("### ⚠️ Colaboradores sem contracheque correspondente")
            nomes_nao = resumo_insal.get("nomes_nao_encontrados", [])
            if not nomes_nao:
                st.success("🎉 Todos os colaboradores foram encontrados!")
            else:
                st.warning(f"**{len(nomes_nao)}** colaboradores precisam ser revisados manualmente:")
                df_nao = pd.DataFrame({"Nome do Ausente (revisar)": nomes_nao})
                st.dataframe(df_nao, use_container_width=True, hide_index=True, height=400)

        with tab_c:
            st.markdown("### Distribuição de Insalubridade nos Contracheques")
            contracheques_m2 = st.session_state.get("contracheques_m2", [])
            valores_pct = [c.insalubridade_pct for c in contracheques_m2 if c.insalubridade_pct is not None]
            if valores_pct:
                df_pct = pd.DataFrame({"INSAL.": [f"{v}%" for v in valores_pct]})
                dist = df_pct["INSAL."].value_counts().reset_index()
                dist.columns = ["Percentual", "Quantidade"]
                fig = px.pie(
                    dist, names="Percentual", values="Quantidade",
                    color_discrete_sequence=["#FF6B1A", "#0E2A47", "#F9A825", "#2E7D32"],
                    hole=0.4,
                )
                fig.update_traces(textposition="inside", textinfo="percent+label+value")
                fig.update_layout(height=420)
                st.plotly_chart(fig, use_container_width=True)

            # Contracheques sem INSAL
            sem_insal = sum(1 for c in contracheques_m2 if c.insalubridade_pct is None)
            if sem_insal > 0:
                st.info(f"ℹ️ **{sem_insal}** contracheques não têm linha de INSALUBRIDADE (colaboradores sem esse adicional).")

        with tab_d:
            st.markdown("### 📦 Baixar Planilha Atualizada")
            xlsx_bytes = export_relatorio_atualizado(
                df_insal_out,
                st.session_state.get("meta_relatorio_simp", {}),
                resumo_insal,
            )
            titulo = st.session_state.get("titulo_relatorio_simp", "Relatorio_Simplificado")
            # Nome bonitinho
            fname_out = "Relatorio_Simplificado_INSAL_" + datetime.utcnow().strftime("%Y%m%d_%H%M%S") + ".xlsx"
            st.download_button(
                "⬇️ Baixar Relatório com INSAL. preenchida (XLSX)",
                data=xlsx_bytes, file_name=fname_out,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True, type="primary",
            )
            st.caption(
                "O arquivo contém 3 abas: **Relatório Atualizado** (layout original + INSAL. preenchida "
                "com destaque colorido), **Não Encontrados** (lista para revisão) e **Resumo**."
            )
    else:
        st.info(
            "👈 **Comece pela barra lateral:** envie o Relatório Simplificado (.xls) "
            "e o ZIP com os contracheques. Depois clique em **Atualizar Insalubridade**."
        )

        col_a, col_b, col_c = st.columns(3)
        with col_a:
            st.markdown(
                """
                #### 📊 Relatório Simplificado
                • Formato: `.xls` ou `.xlsx`  
                • Coluna `INSAL.` deve existir (mesmo vazia)  
                • Layout preservado no arquivo final
                """
            )
        with col_b:
            st.markdown(
                """
                #### 📄 Contracheques
                • Aceita **ZIP** ou múltiplos **PDFs**  
                • Extrai automaticamente `INSALUBRIDADE 20%`/`40%`  
                • Inclui variantes (DOENCA, LICNMATERN, etc.)
                """
            )
        with col_c:
            st.markdown(
                """
                #### 🎯 Resultado
                • Excel com **mesmo layout** + coluna preenchida  
                • Linhas coloridas por status (OK/Revisar)  
                • Aba separada com colaboradores a revisar
                """
            )


# ---------------------------------------------------------------------------
# Footer
# ---------------------------------------------------------------------------
st.markdown("---")
st.caption(
    "🟠 **LIDER LIMPE — Suite de Conferência** • "
    "Módulos: Faltas Injustificadas • Atualização de Insalubridade • "
    f"Sessão em {datetime.utcnow().strftime('%d/%m/%Y %H:%M')} UTC"
)
