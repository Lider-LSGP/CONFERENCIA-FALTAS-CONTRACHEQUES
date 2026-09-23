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
    carregar_mapa_municipios,
    export_ocorrencias_sedu,
    filtrar_sedu,
    processar_ocorrencias_sedu,
    read_relatorio_ocorrencias,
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
# MÓDULO 2: INSALUBRIDADE — PLANILHA SEDU
# ===========================================================================
elif modulo == "🧪 Atualizar Insalubridade":

    MESES_PT = ["Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho",
                "Julho", "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro"]

    with st.sidebar:
        st.markdown("### ⚙️ Configuração")
        st.markdown("#### 1️⃣ Relatório de Ocorrências")
        st.caption(
            "Aceita os **dois formatos** do sistema: o **Sintético** (com matrícula) "
            "e o **Simplificado** (Faltas e Coberturas). "
            "O app detecta automaticamente e filtra apenas postos **SEDU**."
        )
        oc_file_m2 = st.file_uploader(
            "Relatório de ocorrências (.xls ou .xlsx)",
            type=["xls", "xlsx"], key="upl_oc_m2",
        )

        st.markdown("#### 2️⃣ Período")
        filtrar_periodo_m2 = st.checkbox(
            "Filtrar ocorrências pelo período (dia 21 ↔ dia 20)",
            value=False, key="m2_filtro_periodo",
            help="Se desmarcado, usa TODAS as ocorrências SEDU da planilha.",
        )
        if filtrar_periodo_m2:
            mes_m2 = st.selectbox(
                "Mês de referência", options=list(range(1, 13)), index=8,
                format_func=lambda x: f"{x:02d} — {MESES_PT[x-1]}", key="m2_mes",
            )
            ano_m2 = st.number_input("Ano de referência", 2020, 2099, 2026, key="m2_ano")
        else:
            mes_m2 = 9
            ano_m2 = 2026
        competencia_m2_label = st.text_input(
            "Rótulo da competência (só p/ nome do arquivo)",
            value="", key="m2_label",
            placeholder="ex.: 08-2026 — deixe vazio p/ automático",
        )

        st.markdown("#### 3️⃣ Contracheques em PDF")
        st.caption("Envie **todos** os contracheques do mês — sem exceção.")
        modo_m2 = st.radio(
            "Como deseja enviar?",
            options=["📦 ZIP com todos os PDFs", "📄 Vários PDFs individuais"],
            index=0, key="m2_modo",
        )
        if modo_m2.startswith("📦"):
            zip_file_m2 = st.file_uploader("ZIP com contracheques", type=["zip"], key="upl_zip_m2")
            pdf_files_m2 = None
        else:
            zip_file_m2 = None
            pdf_files_m2 = st.file_uploader(
                "Selecione vários PDFs", type=["pdf"],
                accept_multiple_files=True, key="upl_pdfs_m2",
            )

        st.markdown("#### 4️⃣ Mapa Posto → Município (opcional)")
        st.caption("Se não enviar, uso o **mapa oficial SEDU** já embutido no app (152 postos verificados).")
        mapa_file_m2 = st.file_uploader(
            "Planilha de referência de municípios (.xls/.xlsx)",
            type=["xls", "xlsx"], key="upl_mapa_m2",
        )

        st.markdown("---")
        processar_m2 = st.button("🧪 Gerar Planilha SEDU", type="primary", use_container_width=True)

        with st.expander("ℹ️ Como funciona?"):
            st.markdown(
                "1. Leio a planilha geral e filtro apenas postos **SEDU**.\n"
                "2. Infiro o **município** a partir do nome do posto "
                "(dicionário com os 78 municípios do ES + bairros conhecidos).\n"
                "3. Extraio a **INSALUBRIDADE** (20%/40%) de cada contracheque e "
                "cruzo por **CPF** (nome do arquivo) com fallback por nome.\n"
                "4. Gero 4 abas: **Detalhada**, **Resumida** (períodos consolidados "
                "numa célula, ex.: `01-15/10, 17-18/10, 20/10`), **A Revisar** e **Resumo**."
            )

    # --- Processamento ---
    if processar_m2:
        if oc_file_m2 is None:
            st.error("⛔ Envie a planilha geral de ocorrências.")
            st.stop()
        if not zip_file_m2 and not pdf_files_m2:
            st.error("⛔ Envie o ZIP ou os PDFs dos contracheques.")
            st.stop()

        with st.status("📊 Lendo o relatório de ocorrências...", expanded=True) as status:
            try:
                df_norm_m2, meta_m2 = read_relatorio_ocorrencias(oc_file_m2.getvalue())
                st.write(f"✅ Relatório carregado: **{meta_m2.get('linhas', 0)} linhas**")
                st.write(f"📋 Formato detectado: **{meta_m2.get('formato', '').upper()}**")
                if meta_m2.get("titulo"):
                    st.write(f"📝 {meta_m2['titulo']}")
                if meta_m2.get("periodo"):
                    st.write(f"🗓️ {meta_m2['periodo']}")
                if meta_m2.get("formato") == "sintetico":
                    st.write(f"🆔 Linhas com matrícula: **{meta_m2.get('com_matricula', 0)}**")

                if filtrar_periodo_m2:
                    ini, fim = get_periodo_competencia(mes_m2, int(ano_m2))
                    df_norm_m2 = df_norm_m2[
                        (df_norm_m2["data_ini"] >= ini) & (df_norm_m2["data_ini"] <= fim)
                    ].copy()
                    st.write(f"🗓️ Após filtro de período ({ini:%d/%m} a {fim:%d/%m}): **{len(df_norm_m2)} linhas**")

                df_sedu_prev = filtrar_sedu(df_norm_m2)
                st.write(f"🎯 Ocorrências em postos **SEDU**: **{len(df_sedu_prev)}**")

                st.session_state["df_norm_m2"] = df_norm_m2
                st.session_state["meta_m2"] = meta_m2
                status.update(label="✅ Relatório processado", state="complete", expanded=False)
            except Exception as exc:
                status.update(label="❌ Erro ao ler relatório", state="error")
                st.exception(exc)
                st.stop()

        progress = st.progress(0, text="Iniciando leitura dos contracheques...")
        status_text = st.empty()

        def cb_m2(done, total, fname):
            progress.progress(done / total if total else 0,
                              text=f"Lendo PDFs… {done}/{total} ({fname[:60]})")

        t0 = time.time()
        if zip_file_m2 is not None:
            contracheques_m2 = process_zip(zip_file_m2.getvalue(), progress_callback=cb_m2)
        else:
            items_m2 = [(f.getvalue(), f.name) for f in pdf_files_m2]
            contracheques_m2 = process_pdf_list(items_m2, progress_callback=cb_m2)
        elapsed = time.time() - t0

        progress.empty()
        n_com_insal = sum(1 for c in contracheques_m2 if c.insalubridade_pct is not None)
        status_text.success(
            f"✅ **{len(contracheques_m2)}** contracheques em **{elapsed:.1f}s** "
            f"(🧪 {n_com_insal} com INSAL. detectada)"
        )
        st.session_state["contracheques_m2"] = contracheques_m2

        mapa_mun = None
        if mapa_file_m2 is not None:
            try:
                mapa_mun = carregar_mapa_municipios(mapa_file_m2.getvalue())
            except Exception as exc:
                st.error(f"⛔ Erro ao ler o mapa de municípios: {exc}")
                st.stop()

        with st.spinner("🔍 Filtrando SEDU, mapeando municípios e preenchendo INSAL..."):
            df_det, df_res, resumo_m2 = processar_ocorrencias_sedu(
                st.session_state["df_norm_m2"], contracheques_m2,
                municipio_map=mapa_mun,
            )
        st.session_state["df_det"] = df_det
        st.session_state["df_res"] = df_res
        st.session_state["resumo_m2"] = resumo_m2
        if competencia_m2_label.strip():
            st.session_state["competencia_m2"] = competencia_m2_label.strip().replace("-", "/")
        elif filtrar_periodo_m2:
            st.session_state["competencia_m2"] = f"{mes_m2:02d}/{ano_m2}"
        else:
            st.session_state["competencia_m2"] = ""
        # defaults derivados do primeiro contracheque, se houver
        if not st.session_state["competencia_m2"] and contracheques_m2:
            c0 = contracheques_m2[0]
            if c0.mes_ref and c0.ano_ref:
                st.session_state["competencia_m2"] = f"{c0.mes_ref:02d}/{c0.ano_ref}"

    # --- Renderização ---
    df_det = st.session_state.get("df_det")
    df_res = st.session_state.get("df_res")
    resumo_m2 = st.session_state.get("resumo_m2")

    if df_det is not None and resumo_m2 is not None:
        competencia_m2 = st.session_state.get("competencia_m2", "")

        st.markdown("## 📊 Resumo do Processamento")
        c1, c2, c3, c4 = st.columns(4)
        with c1:
            render_metric("Ocorrências SEDU", resumo_m2["total_ocorrencias_sedu"], "info")
        with c2:
            render_metric("Pessoas únicas", resumo_m2["pessoas_unicas"])
        with c3:
            render_metric("✅ Com INSAL. preenchida", resumo_m2["pessoas_ok"], "ok")
        with c4:
            cl = "warning" if resumo_m2["pessoas_revisar"] > 0 else "ok"
            render_metric("⚠️ Para revisar", resumo_m2["pessoas_revisar"], cl)

        c5, c6, c7, c8 = st.columns(4)
        with c5:
            render_metric("Contracheques lidos", resumo_m2["contracheques_total"])
        with c6:
            render_metric("Com INSAL. detectada", resumo_m2["contracheques_com_insal"], "info")
        with c7:
            cl7 = "warning" if resumo_m2["municipios_nao_identificados"] > 0 else "ok"
            render_metric("Município não identificado", resumo_m2["municipios_nao_identificados"], cl7)
        with c8:
            render_metric("Municípios distintos", len(resumo_m2["municipios_distintos"]))

        if resumo_m2["municipios_distintos"]:
            st.caption("🗺️ Municípios encontrados: " + ", ".join(resumo_m2["municipios_distintos"]))

        st.divider()

        tab_a, tab_b, tab_c, tab_d, tab_e = st.tabs([
            "📋 Detalhada", "🧾 Resumida", "⚠️ A Revisar", "📈 Distribuição", "📦 Exportar",
        ])

        def _vis(df):
            return df[[c for c in df.columns if not c.startswith("_")]]

        with tab_a:
            st.markdown("### Aba Detalhada — uma linha por ocorrência")
            busca_a = st.text_input("🔎 Buscar por nome ou CPF", key="busca_det")
            df_show = _vis(df_det)
            if busca_a:
                mask = (
                    df_show["NOME DO AUSENTE"].astype(str).str.contains(busca_a, case=False, na=False) |
                    df_show["CPF"].astype(str).str.contains(busca_a, case=False, na=False)
                )
                df_show = df_show[mask]
            st.dataframe(df_show, use_container_width=True, hide_index=True, height=480)

        with tab_b:
            st.markdown("### Aba Resumida — uma linha por pessoa")
            st.caption("Períodos consolidados numa única célula (ex.: `01-15/10, 17-18/10, 20/10`).")
            busca_b = st.text_input("🔎 Buscar por nome ou CPF", key="busca_res")
            df_show_b = _vis(df_res)
            if busca_b:
                mask = (
                    df_show_b["NOME DO AUSENTE"].astype(str).str.contains(busca_b, case=False, na=False) |
                    df_show_b["CPF"].astype(str).str.contains(busca_b, case=False, na=False)
                )
                df_show_b = df_show_b[mask]
            st.dataframe(df_show_b, use_container_width=True, hide_index=True, height=480)

        with tab_c:
            st.markdown("### ⚠️ Pessoas para revisão manual")
            df_rev = df_res[df_res["STATUS"] != "OK"] if not df_res.empty else df_res
            if df_rev.empty:
                st.success("🎉 Todas as pessoas tiveram contracheque correspondente!")
            else:
                st.warning(f"**{len(df_rev)}** pessoas sem contracheque correspondente (ou sem linha de insalubridade):")
                st.dataframe(_vis(df_rev), use_container_width=True, hide_index=True, height=420)

        with tab_d:
            st.markdown("### Distribuição")
            contracheques_m2 = st.session_state.get("contracheques_m2", [])
            valores_pct = [c.insalubridade_pct for c in contracheques_m2 if c.insalubridade_pct is not None]
            col_g1, col_g2 = st.columns(2)
            with col_g1:
                if valores_pct:
                    dist = pd.DataFrame({"p": [f"{v}%" for v in valores_pct]})["p"].value_counts().reset_index()
                    dist.columns = ["Percentual", "Quantidade"]
                    fig = px.pie(dist, names="Percentual", values="Quantidade",
                                 color_discrete_sequence=["#FF6B1A", "#0E2A47", "#F9A825", "#2E7D32"],
                                 hole=0.4, title="Insalubridade nos contracheques")
                    fig.update_traces(textposition="inside", textinfo="percent+label")
                    st.plotly_chart(fig, use_container_width=True)
            with col_g2:
                if not df_res.empty:
                    mun_count = df_res["MUNICÍPIO"].value_counts().reset_index()
                    mun_count.columns = ["Município", "Pessoas"]
                    fig2 = px.bar(mun_count.head(15), x="Pessoas", y="Município",
                                  orientation="h", color="Pessoas",
                                  color_continuous_scale=["#BFD7EA", "#0E2A47"],
                                  title="Top municípios (pessoas com ocorrência)")
                    fig2.update_layout(yaxis={"categoryorder": "total ascending"}, height=450)
                    st.plotly_chart(fig2, use_container_width=True)

        with tab_e:
            st.markdown("### 📦 Baixar Planilha SEDU com INSAL.")
            xlsx_bytes = export_ocorrencias_sedu(df_det, df_res, resumo_m2, competencia=competencia_m2)
            fname_out = f"Faltas_Coberturas_SEDU_INSAL_{competencia_m2.replace('/', '-')}.xlsx"
            st.download_button(
                "⬇️ Baixar Planilha SEDU (XLSX)",
                data=xlsx_bytes, file_name=fname_out,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True, type="primary",
            )
            st.caption(
                "O arquivo contém 4 abas: **Detalhada** (Município, Nome, CPF, Posto, "
                "Data Inicial, Data Final, Dias Corridos, INSAL., Status), "
                "**Resumida** (uma linha por pessoa, períodos consolidados), "
                "**A Revisar** e **Resumo**."
            )
    else:
        st.info(
            "👈 **Comece pela barra lateral:** envie a planilha geral de ocorrências "
            "e o ZIP com **todos** os contracheques do mês. "
            "Depois clique em **Gerar Planilha SEDU**."
        )
        col_a, col_b, col_c = st.columns(3)
        with col_a:
            st.markdown(
                """
                #### 📊 Entrada
                • Planilha geral de ocorrências  
                • Apenas postos **SEDU** são tratados  
                • Contracheques: **todos**, sem exceção
                """
            )
        with col_b:
            st.markdown(
                """
                #### 🧠 Processamento
                • Município inferido do posto de trabalho  
                • INSAL. cruzada por **CPF** (fallback: nome)  
                • Quem não tem contracheque → ⚠️ revisão
                """
            )
        with col_c:
            st.markdown(
                """
                #### 📈 Saída
                • **Detalhada**: período + dias corridos  
                • **Resumida**: 1 linha/pessoa, períodos em 1 célula  
                • **A Revisar**: pendências destacadas
                """
            )


# ---------------------------------------------------------------------------
# Footer
# ---------------------------------------------------------------------------
st.markdown("---")
st.caption(
    "🟠 **LIDER LIMPE — Suite de Conferência** • "
    "Módulos: Faltas Injustificadas • Insalubridade SEDU • "
    f"Sessão em {datetime.utcnow().strftime('%d/%m/%Y %H:%M')} UTC"
)
