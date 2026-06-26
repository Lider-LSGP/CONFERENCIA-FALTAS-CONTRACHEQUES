"""
LIDER LIMPE — Conferência de Faltas Injustificadas
===================================================
App Streamlit que confronta:
  • Planilha de ocorrências (faltas registradas no sistema)
  • Contracheques em PDF (descontos efetivamente aplicados)
e gera relatório das divergências.
"""
from __future__ import annotations

import io
import time
from datetime import datetime

import pandas as pd
import plotly.express as px
import streamlit as st

from batch_processor import process_zip, process_pdf_list
from comparator import (
    STATUS_DESCONTOU_MAIS,
    STATUS_FALTA_DESCONTAR,
    STATUS_OK,
    STATUS_SEM_CONTRACHEQUE,
    STATUS_SEM_PLANILHA,
    comparar,
)
from excel_exporter import export_to_excel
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
    page_title="LIDER LIMPE — Conferência de Faltas",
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
        .metric-card.critical {
            background: linear-gradient(135deg, #C62828 0%, #E53935 100%);
        }
        .metric-card.warning {
            background: linear-gradient(135deg, var(--primary-dark) 0%, var(--primary) 100%);
        }
        .metric-card.ok {
            background: linear-gradient(135deg, #2E7D32 0%, #43A047 100%);
        }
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
        .stDownloadButton button:hover {
            background-color: var(--primary-dark);
        }
        .badge {
            display: inline-block; padding: 2px 10px; border-radius: 12px;
            font-size: 0.78rem; font-weight: 600;
        }
    </style>
    """,
    unsafe_allow_html=True,
)


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------
@st.cache_data(show_spinner=False)
def _read_uploaded_spreadsheet(file_bytes: bytes, filename: str) -> pd.DataFrame:
    return read_spreadsheet(file_bytes if filename.lower().endswith("csv") else io.BytesIO(file_bytes))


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
        "df_planilha_norm": None,
        "contracheques": [],
        "df_resultado": None,
        "resumo": None,
        "mes_competencia": None,
        "ano_competencia": None,
        "log_pdfs": [],
    }
    for k, v in defaults.items():
        if k not in st.session_state:
            st.session_state[k] = v


init_session_state()


# ---------------------------------------------------------------------------
# Header
# ---------------------------------------------------------------------------
col_logo, col_title = st.columns([0.12, 0.88])
with col_logo:
    st.markdown("# 🟠")
with col_title:
    st.markdown(
        "<h1 style='margin-bottom:0'>Conferência de Faltas Injustificadas</h1>"
        "<p style='color:#5a6478;font-size:1.05rem;margin-top:0;'>"
        "LIDER LIMPE • Confronta a planilha de ocorrências com os contracheques em PDF</p>",
        unsafe_allow_html=True,
    )

st.divider()


# ---------------------------------------------------------------------------
# SIDEBAR — Configuração
# ---------------------------------------------------------------------------
with st.sidebar:
    st.markdown("## ⚙️ Configuração")

    st.markdown("### 1️⃣ Competência")
    mes_default = datetime.utcnow().month
    ano_default = datetime.utcnow().year
    mes_competencia = st.selectbox(
        "Mês do contracheque",
        options=list(range(1, 13)),
        index=mes_default - 1,
        format_func=lambda x: f"{x:02d} — {['Janeiro','Fevereiro','Março','Abril','Maio','Junho','Julho','Agosto','Setembro','Outubro','Novembro','Dezembro'][x-1]}",
    )
    ano_competencia = st.number_input(
        "Ano", min_value=2020, max_value=2099, value=ano_default, step=1,
    )

    ini, fim = get_periodo_competencia(mes_competencia, int(ano_competencia))
    st.info(
        f"🗓️ **Período de apuração:**\n\n"
        f"De **{ini.strftime('%d/%m/%Y')}** até **{fim.strftime('%d/%m/%Y')}**"
    )

    st.markdown("---")
    st.markdown("### 2️⃣ Planilha de Ocorrências")
    planilha_file = st.file_uploader(
        "Arraste a planilha (.xls, .xlsx ou .csv)",
        type=["xls", "xlsx", "csv"],
        key="upl_planilha",
    )

    st.markdown("### 3️⃣ Contracheques em PDF")
    modo_upload = st.radio(
        "Como deseja enviar?",
        options=["📦 ZIP com todos os PDFs", "📄 Vários PDFs individuais"],
        index=0,
        horizontal=False,
    )

    if modo_upload.startswith("📦"):
        zip_file = st.file_uploader(
            "ZIP contendo os contracheques",
            type=["zip"],
            key="upl_zip",
            help="Padrão de nome esperado: MM-AAAA-CPF.pdf (ex.: 05-2026-123.456.789-00.pdf)",
        )
        pdf_files = None
    else:
        zip_file = None
        pdf_files = st.file_uploader(
            "Selecione vários PDFs",
            type=["pdf"],
            accept_multiple_files=True,
            key="upl_pdfs",
        )

    st.markdown("---")
    processar = st.button("🚀 Processar e Conferir", type="primary", use_container_width=True)

    with st.expander("ℹ️ Como funciona?"):
        st.markdown(
            "1. **Planilha:** o app filtra somente ocorrências do tipo "
            "`FALTA INJUSTIFICADA` cuja `Data Ocorrência` esteja dentro do período "
            "de apuração (do dia 21 do mês anterior ao dia 20 do mês de competência).\n\n"
            "2. **Contracheques PDF:** o app lê cada PDF, identifica o CPF pelo nome do "
            "arquivo (`MM-AAAA-CPF.pdf`) e procura a linha **`DIAS FALTAS`** "
            "(que indica a quantidade de dias e o valor descontado).\n\n"
            "3. **Comparação:** para cada CPF cruza as duas fontes e gera um relatório "
            "destacando as divergências (faltas lançadas que **não foram descontadas**)."
        )


# ---------------------------------------------------------------------------
# CORPO PRINCIPAL
# ---------------------------------------------------------------------------
if processar:
    # Validações
    if planilha_file is None:
        st.error("⛔ Envie a planilha de ocorrências.")
        st.stop()
    if not zip_file and not pdf_files:
        st.error("⛔ Envie o ZIP ou os PDFs dos contracheques.")
        st.stop()

    # 1) Ler planilha
    with st.status("📊 Lendo a planilha de ocorrências...", expanded=True) as status:
        try:
            df_raw = _read_uploaded_spreadsheet(planilha_file.getvalue(), planilha_file.name)
            df_norm, col_map = normalize_dataframe(df_raw)
            st.write(f"✅ Planilha carregada: **{len(df_raw)} linhas** • **{len(df_raw.columns)} colunas**")
            st.write(f"📋 Colunas mapeadas: `{', '.join(col_map.keys())}`")

            # Filtrar faltas injustificadas no período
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
    st.session_state["contracheques"] = contracheques

    # 3) Comparar
    with st.spinner("🔍 Cruzando informações..."):
        df_resultado, resumo = comparar(
            st.session_state["df_planilha_norm"],
            contracheques,
            mes_competencia,
            int(ano_competencia),
        )

    st.session_state["df_resultado"] = df_resultado
    st.session_state["resumo"] = resumo
    st.session_state["mes_competencia"] = mes_competencia
    st.session_state["ano_competencia"] = int(ano_competencia)


# ---------------------------------------------------------------------------
# RENDERIZAÇÃO DE RESULTADOS
# ---------------------------------------------------------------------------
df_resultado = st.session_state.get("df_resultado")
resumo = st.session_state.get("resumo")

if df_resultado is not None and resumo is not None:
    mes_competencia = st.session_state["mes_competencia"]
    ano_competencia = st.session_state["ano_competencia"]

    # --- Cards de KPIs ---
    st.markdown("## 📊 Resumo Executivo")
    c1, c2, c3, c4 = st.columns(4)
    with c1:
        render_metric("Colaboradores c/ Faltas (Planilha)", resumo["total_colaboradores_planilha"])
    with c2:
        render_metric("Contracheques Lidos", resumo["total_contracheques"])
    with c3:
        critical_class = "critical" if resumo["faltas_nao_descontadas"] > 0 else "ok"
        render_metric("🚨 Faltas Não Descontadas", resumo["faltas_nao_descontadas"], critical_class)
    with c4:
        ok_class = "ok" if resumo["ok"] > 0 else "warning"
        render_metric("✅ Conferências OK", resumo["ok"], ok_class)

    c5, c6, c7, c8 = st.columns(4)
    with c5:
        render_metric("⚠️ Total Divergências", resumo["total_divergencias"], "warning")
    with c6:
        render_metric("Descontou MAIS", resumo["descontou_mais"], "warning")
    with c7:
        render_metric("Sem Contracheque", resumo["sem_contracheque"], "warning")
    with c8:
        render_metric("Desc. sem Lançamento", resumo["desconto_sem_planilha"])

    st.divider()

    # --- Tabs com resultados ---
    tab1, tab2, tab3, tab4, tab5 = st.tabs([
        "🚨 Divergências",
        "📋 Relatório Completo",
        "📈 Gráficos",
        "🛠️ Contracheques a Modificar",
        "📦 Exportar",
    ])

    with tab1:
        st.markdown("### Divergências encontradas")
        st.caption("Linhas em que a planilha **diverge** do contracheque (ordenadas por gravidade).")
        df_div = df_resultado[df_resultado["status"] != STATUS_OK].copy()

        # Filtros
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
            # Ordenar por gravidade
            ordem = {
                STATUS_FALTA_DESCONTAR: 0,
                STATUS_DESCONTOU_MAIS: 1,
                STATUS_SEM_CONTRACHEQUE: 2,
                STATUS_SEM_PLANILHA: 3,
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

            st.dataframe(
                df_show[cols_show],
                use_container_width=True,
                hide_index=True,
                column_config={
                    "cpf": st.column_config.TextColumn("CPF", width="small"),
                    "nome": st.column_config.TextColumn("Nome", width="medium"),
                    "empresa": st.column_config.TextColumn("Empresa", width="medium"),
                    "posto": st.column_config.TextColumn("Posto", width="medium"),
                    "faltas_planilha_qtd": st.column_config.NumberColumn("Faltas (Planilha)", format="%d"),
                    "faltas_planilha_dias_str": st.column_config.TextColumn("Datas das Faltas", width="medium"),
                    "dias_faltas_contracheque_qtd": st.column_config.NumberColumn("Descontadas", format="%.0f"),
                    "dias_faltas_contracheque_valor": st.column_config.NumberColumn("Valor (R$)", format="R$ %.2f"),
                    "diferenca_dias": st.column_config.NumberColumn("Diff", format="%+.0f"),
                    "status": st.column_config.TextColumn("Status", width="medium"),
                    "contracheque_arquivo": st.column_config.TextColumn("PDF", width="medium"),
                    "observacoes": st.column_config.TextColumn("Observação", width="large"),
                },
            )

    with tab2:
        st.markdown("### Relatório completo (todas as conferências)")
        st.caption("Inclui também os colaboradores cuja conferência fechou (✅ OK).")

        # Filtros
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
                STATUS_OK: "#2E7D32",
                STATUS_FALTA_DESCONTAR: "#C62828",
                STATUS_DESCONTOU_MAIS: "#F57C00",
                STATUS_SEM_CONTRACHEQUE: "#F9A825",
                STATUS_SEM_PLANILHA: "#5C6BC0",
            }
            fig = px.bar(
                status_count, x="Status", y="Quantidade",
                color="Status", color_discrete_map=color_map,
                text="Quantidade",
            )
            fig.update_traces(textposition="outside")
            fig.update_layout(showlegend=False, height=420, margin=dict(t=30, b=30))
            st.plotly_chart(fig, use_container_width=True)

            # Distribuição por empresa
            if "empresa" in df_resultado.columns and df_resultado["empresa"].notna().any():
                st.markdown("### Divergências por empresa")
                df_emp = df_resultado[df_resultado["status"] != STATUS_OK]
                if not df_emp.empty:
                    emp_count = df_emp.groupby(["empresa", "status"]).size().reset_index(name="qtd")
                    fig2 = px.bar(
                        emp_count, x="empresa", y="qtd", color="status",
                        color_discrete_map=color_map, barmode="stack",
                    )
                    fig2.update_layout(height=400, xaxis_title="", yaxis_title="Divergências")
                    st.plotly_chart(fig2, use_container_width=True)
        else:
            st.info("Sem dados para exibir.")

    with tab4:
        st.markdown("### 🛠️ Contracheques que precisam ser MODIFICADOS")
        st.caption(
            "Lista dos PDFs cujo desconto de falta não bate com a planilha. "
            "Use esta aba para abrir cada PDF e corrigi-lo no sistema de folha."
        )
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
            st.dataframe(
                df_mod[cols_mod],
                use_container_width=True,
                hide_index=True,
                column_config={
                    "cpf": "CPF",
                    "nome": "Nome",
                    "contracheque_arquivo": "Arquivo PDF",
                    "faltas_planilha_qtd": st.column_config.NumberColumn("Planilha", format="%d"),
                    "dias_faltas_contracheque_qtd": st.column_config.NumberColumn("Contracheque", format="%.0f"),
                    "diferenca_dias": st.column_config.NumberColumn("Diff", format="%+.0f"),
                    "status": "Status",
                    "observacoes": "Observação",
                },
            )

    with tab5:
        st.markdown("### 📦 Exportar Relatório")
        st.caption("Baixe o relatório formatado em Excel com várias abas e cores por status.")

        xlsx_bytes = export_to_excel(
            df_resultado, resumo,
            mes_competencia, ano_competencia,
        )

        fname = f"conferencia_faltas_{mes_competencia:02d}-{ano_competencia}.xlsx"
        st.download_button(
            "⬇️ Baixar Relatório Completo (XLSX)",
            data=xlsx_bytes,
            file_name=fname,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
            type="primary",
        )

        # CSV apenas das divergências
        df_div = df_resultado[df_resultado["status"] != STATUS_OK]
        if not df_div.empty:
            csv_bytes = df_div.to_csv(index=False, sep=";", encoding="utf-8-sig").encode("utf-8-sig")
            st.download_button(
                "⬇️ Baixar Apenas Divergências (CSV)",
                data=csv_bytes,
                file_name=f"divergencias_{mes_competencia:02d}-{ano_competencia}.csv",
                mime="text/csv",
                use_container_width=True,
            )

else:
    # Estado vazio — apresentação
    st.info(
        "👈 **Comece pela barra lateral:** selecione a competência, "
        "envie a planilha de ocorrências e o ZIP com os contracheques. "
        "Depois clique em **Processar e Conferir**."
    )

    col_a, col_b, col_c = st.columns(3)
    with col_a:
        st.markdown(
            """
            #### 📊 Planilha
            • Formato: `.xls`, `.xlsx` ou `.csv`  
            • Filtra automaticamente apenas **FALTA INJUSTIFICADA**  
            • Recorta o período de apuração (21 ↔ 20)
            """
        )
    with col_b:
        st.markdown(
            """
            #### 📄 Contracheques
            • Aceita **ZIP** ou múltiplos **PDFs**  
            • Padrão de nome: `MM-AAAA-CPF.pdf`  
            • Lê a linha **DIAS FALTAS** automaticamente
            """
        )
    with col_c:
        st.markdown(
            """
            #### 📈 Resultado
            • Relatório em Excel formatado  
            • Aba com contracheques a corrigir  
            • Gráficos interativos e filtros
            """
        )

# ---------------------------------------------------------------------------
# Footer
# ---------------------------------------------------------------------------
st.markdown("---")
st.caption(
    "🟠 **LIDER LIMPE — Conferência de Faltas Injustificadas** • "
    "Desenvolvido para uso interno • "
    f"Sessão iniciada em {datetime.utcnow().strftime('%d/%m/%Y %H:%M')} UTC"
)
