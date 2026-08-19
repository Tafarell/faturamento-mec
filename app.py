"""
App Web - Painel de Faturamento (MEC)
=======================================

Interface web local (Streamlit): você sobe o extrato bruto, ajusta os
limites por histórico, vê o painel de faturamento (por histórico, por
órgão, tempo médio), busca um protocolo específico para ver a
rastreabilidade completa (quem tratou, canal, serviço) e baixa o
relatório em Excel. Tudo roda em Python no seu computador - nada é
enviado para a internet.

COMO ABRIR
----------
Duplo clique em "iniciar.bat" (Windows) - ou, no terminal:
    pip install -r requirements.txt
    streamlit run app.py
"""

from datetime import datetime

import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st

from faturamento_lib import (
    EXPEDIENTE_FIM_PADRAO,
    EXPEDIENTE_INICIO_PADRAO,
    HISTORICOS_FATURAVEIS,
    JORNADA_PADRAO_MIN,
    PRAZO_PADRAO_DIAS,
    agentes_do_dia,
    agentes_faturaveis,
    aplicar_faturaveis,
    aplicar_limites,
    aplicar_prazo,
    capacidade_real_periodo,
    consolidado_faturamento,
    detalhe_agente_dia,
    dias_sem_tratativa,
    expandir_e_fechar_por_dia,
    fechar_faturamento_por_jornada,
    faturamento_por_historico,
    faturamento_por_orgao,
    formatar_hms,
    formatar_nome,
    formatar_numero,
    gerar_resumo_pdf,
    gerar_resumo_html,
    historicos_distintos,
    montar_workbook,
    processar_extrato,
    rastreabilidade_protocolo,
    resumo_agente_por_dia,
    resumo_executivo,
    resumo_geral,
    resumo_mensal_agentes,
    tendencia_diaria,
    tratativas_por_dia,
)

COLUNA_FATURAMENTO = "Tempo Faturável Fechado (min)"

st.set_page_config(page_title="Painel de Faturamento - MEC", page_icon="📊", layout="wide")


def _col_centro(df, extra=None):
    """Monta um dict de column_config com os valores das células
    centralizados para TODAS as colunas de `df` - usado em todo
    st.dataframe/st.data_editor do app. O título da coluna (cabeçalho) fica
    à esquerda mesmo assim - é uma limitação do Streamlit (essas tabelas são
    desenhadas num canvas, e o parâmetro `alignment` só controla o conteúdo
    das células, não o cabeçalho)."""
    cfg = {c: st.column_config.Column(alignment="center") for c in df.columns}
    if extra:
        cfg.update(extra)
    return cfg


# ---------------------------------------------------------------------------
# Pipeline pesado, em cache - o Streamlit reexecuta o script inteiro a cada
# interação (abrir um expander, trocar de aba, marcar um checkbox), então
# sem cache essa conta inteira rodaria de novo a cada clique, mesmo sem
# nada relevante ter mudado. Com @st.cache_data, só recalcula quando o
# extrato ou algum dos parâmetros (histórico faturável, jornada, expediente,
# prazo, horas extras) realmente muda - qualquer outra interação reusa o
# resultado já calculado, quase instantâneo.
# ---------------------------------------------------------------------------
@st.cache_data(show_spinner="Recalculando faturamento...")
def _pipeline_faturamento(
    df_bruto, historicos_faturaveis_tupla, prazo_dias, jornada_min,
    horas_extras_tupla, expediente_inicio, expediente_fim, apenas_dias_uteis,
    limite_evento_min=0.0, minimo_evento_min=0.0,
):
    historicos_faturaveis = list(historicos_faturaveis_tupla)
    horas_extras = dict(horas_extras_tupla)
    df_bruto = aplicar_faturaveis(df_bruto, historicos_faturaveis)
    limites = {h: limite_evento_min for h in historicos_faturaveis} if limite_evento_min > 0 else {}
    df = aplicar_limites(df_bruto, limites, minimo_evento_min=minimo_evento_min)
    df = aplicar_prazo(df, prazo_dias if prazo_dias > 0 else None)
    df_por_dia = expandir_e_fechar_por_dia(
        df, jornada_padrao_min=jornada_min, horas_extras=horas_extras,
        expediente_inicio=expediente_inicio, expediente_fim=expediente_fim,
        apenas_dias_uteis=apenas_dias_uteis,
    )
    df = fechar_faturamento_por_jornada(
        df, jornada_padrao_min=jornada_min, horas_extras=horas_extras,
        expediente_inicio=expediente_inicio, expediente_fim=expediente_fim,
        df_por_dia=df_por_dia, apenas_dias_uteis=apenas_dias_uteis,
    )
    return df, df_por_dia

CORES = px.colors.sequential.Blues[::-1]

# ---------------------------------------------------------------------------
# Estado da sessão
# ---------------------------------------------------------------------------
if "df_bruto" not in st.session_state:
    st.session_state.df_bruto = None
    st.session_state.nome_arquivo = None
    st.session_state.xlsx_bytes = None
if "horas_extras" not in st.session_state:
    st.session_state.horas_extras = {}  # {(data, "Nome do Agente"): horas extras (float)}

st.title("📊 Painel de Faturamento")
st.caption("Extrato bruto → marcos por histórico → o que está sendo cobrado, em uma tela só.")

# ---------------------------------------------------------------------------
# Upload
# ---------------------------------------------------------------------------
arquivo = st.file_uploader("Suba o extrato bruto (.xlsx)", type=["xlsx"])

if arquivo is not None and arquivo.name != st.session_state.nome_arquivo:
    with st.spinner("Lendo e calculando os marcos do extrato..."):
        try:
            st.session_state.df_bruto = processar_extrato(arquivo)
            st.session_state.nome_arquivo = arquivo.name
            st.session_state.xlsx_bytes = None
        except ValueError as e:
            st.error(f"Não deu para processar esse arquivo: {e}")
            st.session_state.df_bruto = None

if st.session_state.df_bruto is None:
    st.info("Suba um extrato para ver o painel de faturamento.")
    st.stop()

df_bruto = st.session_state.df_bruto

# ---------------------------------------------------------------------------
# Configurações - fica recolhido por padrão: os valores já vêm com um
# padrão sensato (histórico faturável combinado, sem limite, jornada
# 8h48min), então quem só quer ver o resumo não precisa mexer em nada
# aqui para chegar direto nas abas de resultado.
# ---------------------------------------------------------------------------
with st.expander("⚙️ Configurações (históricos faturáveis, limites, jornada)", expanded=False):
    st.subheader("✅ Quais históricos são faturáveis?")
    st.caption(
        "Todos os históricos deste extrato aparecem abaixo. Os marcados seguem a lista combinada - "
        "desmarque ou marque outros se a relação de faturáveis for diferente para esta base."
    )
    todos_historicos = historicos_distintos(df_bruto)  # valores originais (usados para casar com o extrato)
    tabela_hist = pd.DataFrame({
        "Histórico": [formatar_nome(h) for h in todos_historicos],
        "Faturável": [h in HISTORICOS_FATURAVEIS for h in todos_historicos],
    })
    editado_hist = st.data_editor(
        tabela_hist,
        column_config={
            "Histórico": st.column_config.TextColumn(disabled=True, alignment="center"),
            "Faturável": st.column_config.CheckboxColumn(
                help="Marque se esse histórico deve contar para o faturamento", alignment="center",
            ),
        },
        hide_index=True, use_container_width=True,
        key=f"editor_historicos_{st.session_state.nome_arquivo}",
    )
    # mapeia de volta por posição (não pelo texto exibido) para preservar o
    # valor original do histórico, exatamente como está no extrato
    historicos_faturaveis = [
        h_original for h_original, marcado in zip(todos_historicos, editado_hist["Faturável"].tolist())
        if marcado
    ]
    if not historicos_faturaveis:
        st.warning("Nenhum histórico marcado como faturável - selecione ao menos um para calcular o faturamento.")

    rlim1, rlim2 = st.columns(2)
    minimo_evento_min = rlim1.number_input(
        "Tempo mínimo por evento (min)", min_value=0.0, value=1.0, step=1.0,
        help="Piso para o Tempo Faturável de CADA evento faturável. Existe porque a última transição de "
             "um protocolo (ex.: 'Finalizado Analista') não tem um 'próximo evento' pra medir a duração "
             "real - o cálculo dá 0 min mesmo o agente tendo trabalhado nela. Com o piso, todo evento "
             "faturável vale pelo menos esse tempo. 0 = desliga (mantém 0 min quando o cálculo real dá 0).",
    )
    limite_evento_min = rlim2.number_input(
        "Limite máximo por evento (min)", min_value=0.0, value=10.0, step=1.0,
        help="Teto para o Tempo Faturável de CADA evento (transição de histórico), independente de "
             "quanto tempo real passou até o próximo status. Existe para não faturar dias inteiros em "
             "protocolos que ficaram parados (sem nenhuma ação) por vários dias num status faturável - "
             "sem o limite, esse tempo parado seria espalhado e faturado em cada dia que ele atravessou. "
             "0 = sem limite (usa o tempo real, sujeito só ao teto da jornada diária).",
    )
    limites = (
        {h: limite_evento_min for h in historicos_faturaveis} if limite_evento_min > 0 else {}
    )

    st.divider()

    st.subheader("⏰ Capacidade diária do agente")
    st.caption(
        "Conta como faturável a ação registrada em qualquer dia, sem restrição de horário ou de fim "
        "de semana. O faturamento de cada agente, em cada dia, é fechado na capacidade real dele: "
        "jornada padrão + horas extras daquele dia. Se a soma passar disso, todos os eventos daquele "
        "agente naquele dia são reduzidos proporcionalmente. Se ficar dentro da capacidade, o valor "
        "real é mantido."
    )
    expediente_inicio_sel, expediente_fim_sel = None, None
    apenas_dias_uteis_sel = False
    jornada_horas = st.number_input(
        "Jornada padrão do agente (horas/dia)", min_value=1.0, max_value=24.0,
        value=round(JORNADA_PADRAO_MIN / 60, 2), step=0.25,
        help="Padrão: 8h48min. As horas extras de cada agente/dia são definidas na aba 'Por Dia'.",
    )
    prazo_dias = 0
    jornada_min = jornada_horas * 60

    # Todo o cálculo pesado (marcar faturáveis, recortar por dia, fechar pela
    # jornada) roda em cache: só recalcula se o extrato ou algum desses
    # parâmetros mudar - trocar de aba, abrir um órgão no Consolidado etc.
    # não recalcula nada, reusa o resultado.
    df, df_por_dia = _pipeline_faturamento(
        df_bruto,
        tuple(historicos_faturaveis),
        prazo_dias,
        jornada_min,
        tuple(sorted(st.session_state.horas_extras.items())),
        expediente_inicio_sel,
        expediente_fim_sel,
        apenas_dias_uteis_sel,
        limite_evento_min,
        minimo_evento_min,
    )

jh, jm = divmod(int(round(jornada_min)), 60)
dias_uteis_caption = "sábado/domingo não faturam" if apenas_dias_uteis_sel else "fim de semana também pode faturar"
limite_caption = f"limite de {formatar_numero(limite_evento_min)}min por evento" if limite_evento_min > 0 else "sem limite por evento"
minimo_caption = f"mínimo de {formatar_numero(minimo_evento_min)}min por evento" if minimo_evento_min > 0 else "sem mínimo por evento"
expediente_caption = (
    f"expediente das {expediente_inicio_sel.strftime('%H:%M')} às {expediente_fim_sel.strftime('%H:%M')}"
    if expediente_inicio_sel and expediente_fim_sel else "sem restrição de horário (conta o dia inteiro)"
)
st.caption(
    f"⚙️ Configuração atual: {formatar_numero(len(historicos_faturaveis))} histórico(s) faturável(is), "
    f"{expediente_caption} "
    f"({dias_uteis_caption}), {minimo_caption}, {limite_caption}, jornada padrão de {jh}h{jm:02d}min. "
    "Abra 'Configurações' acima para ajustar."
)

st.divider()

# ---------------------------------------------------------------------------
# Filtros - afetam o Painel Geral (a busca de protocolo e o download sempre
# usam a base completa, para não correr risco de faltar algo no faturamento)
# ---------------------------------------------------------------------------
st.subheader("🔍 Filtros do painel")

datas_validas = df["Marco Inicial"].dropna()
data_min = datas_validas.min().date() if not datas_validas.empty else None
data_max = datas_validas.max().date() if not datas_validas.empty else None

fc1, fc2, fc3, fc4 = st.columns(4)
orgaos_sel = fc1.multiselect("Órgão", sorted(df["Sigla do Órgão"].dropna().unique()))
canais_sel = fc2.multiselect("Canal de Atendimento", sorted(df["Canal de Atendimento"].dropna().unique()))
historicos_sel = fc3.multiselect("Histórico faturável", historicos_faturaveis, format_func=formatar_nome)
periodo_sel = fc4.date_input(
    "Período (Marco Inicial)",
    value=(),
    min_value=data_min, max_value=data_max,
    format="DD/MM/YYYY",
) if data_min else None

df_filtrado = df.copy()
if orgaos_sel:
    df_filtrado = df_filtrado[df_filtrado["Sigla do Órgão"].isin(orgaos_sel)]
if canais_sel:
    df_filtrado = df_filtrado[df_filtrado["Canal de Atendimento"].isin(canais_sel)]
if historicos_sel:
    df_filtrado = df_filtrado[df_filtrado["Histórico"].isin(historicos_sel)]
if periodo_sel and len(periodo_sel) == 2:
    ini, fim = periodo_sel
    df_filtrado = df_filtrado[
        (df_filtrado["Marco Inicial"].dt.date >= ini) & (df_filtrado["Marco Inicial"].dt.date <= fim)
    ]

filtros_ativos = bool(orgaos_sel or canais_sel or historicos_sel or (periodo_sel and len(periodo_sel) == 2))
if filtros_ativos:
    st.caption(
        f"Filtro ativo: mostrando {formatar_numero(len(df_filtrado))} de "
        f"{formatar_numero(len(df))} linhas no Painel Geral."
    )

resumo = resumo_geral(df_filtrado, coluna=COLUNA_FATURAMENTO)
resumo_bruto = resumo_geral(df_filtrado, coluna="Tempo Faturável (min)")

st.divider()

# ---------------------------------------------------------------------------
# Abas
# ---------------------------------------------------------------------------
aba_resumo, aba_consolidado, aba_painel, aba_dia, aba_agentes, aba_protocolo, aba_baixar = st.tabs(
    ["🏠 Resumo Executivo", "📋 Consolidado", "📈 Painel Geral", "📅 Por Dia",
     "👥 Agentes", "🔎 Buscar Protocolo", "⬇️ Baixar Relatório"]
)

# --- Resumo Executivo ---------------------------------------------------------
with aba_resumo:
    r_exec = resumo_executivo(df, df_por_dia)

    st.markdown(f"#### {r_exec['texto']}")
    st.caption("Para fechar a fatura, vá direto na aba **📋 Consolidado** ao lado.")

    with st.expander("ℹ️ Como esse número é calculado", expanded=False):
        jp_h, jp_m = divmod(int(round(jornada_min)), 60)
        st.markdown(
            f"- Cada histórico faturável conta o tempo real até o próximo evento (ou até o limite "
            "definido acima, se houver).\n"
            f"- Todo dia, o tempo faturável de cada agente é somado e comparado com a capacidade dele "
            f"naquele dia: jornada padrão de **{jp_h}h{jp_m:02d}min** + horas extras informadas na aba "
            "'Por Dia'.\n"
            "- Se passar da capacidade, TODOS os eventos daquele agente naquele dia são reduzidos "
            "proporcionalmente - o sistema nunca fatura mais do que o agente efetivamente pôde "
            "trabalhar.\n"
            "- Uma tratativa que começa em um dia e só termina no seguinte é dividida entre os dois "
            "dias, proporcionalmente ao tempo real de cada lado."
        )

    k1, k2, k3, k4 = st.columns(4)
    k1.metric("Protocolos Únicos", formatar_numero(r_exec["n_protocolos"]))
    k2.metric("Agentes", formatar_numero(r_exec["n_agentes"]))
    k3.metric("Órgãos", formatar_numero(r_exec["n_orgaos"]))
    k4.metric("Tempo Faturado", formatar_hms(r_exec["total_faturado_min"]))

    if r_exec["reduzido"]:
        st.warning(
            f"⚠️ Em {formatar_numero(r_exec['dias_com_estouro'])} dia(s), {formatar_numero(r_exec['agentes_dia_estourado'])} "
            "combinação(ões) agente/dia passaram da capacidade disponível - o faturamento desses "
            "eventos foi reduzido proporcionalmente. Veja a aba 'Por Dia' para o detalhe."
        )
    else:
        st.success("Em nenhum dia o tempo faturável somado passou da capacidade dos agentes.")

    pdf_bytes = gerar_resumo_pdf(
        df, df_por_dia, jornada_padrao_min=jornada_min,
        expediente_inicio=expediente_inicio_sel, expediente_fim=expediente_fim_sel,
        apenas_dias_uteis=apenas_dias_uteis_sel,
    )
    html_texto = gerar_resumo_html(
        df, df_por_dia, jornada_padrao_min=jornada_min,
        expediente_inicio=expediente_inicio_sel, expediente_fim=expediente_fim_sel,
        apenas_dias_uteis=apenas_dias_uteis_sel,
    )
    col_pdf, col_html = st.columns(2)
    with col_pdf:
        st.download_button(
            "📄 Baixar resumo em PDF (1 página)",
            data=pdf_bytes,
            file_name=f"Resumo_Faturamento_{datetime.now().strftime('%Y%m%d_%H%M')}.pdf",
            mime="application/pdf",
        )
    with col_html:
        st.download_button(
            "🌐 Baixar resumo em HTML (encaminhar)",
            data=html_texto,
            file_name=f"Resumo_Faturamento_{datetime.now().strftime('%Y%m%d_%H%M')}.html",
            mime="text/html",
        )

    st.markdown("##### Evolução do período: tempo real x capacidade x faturado")
    tend = tendencia_diaria(df_por_dia)
    if tend.empty or "Capacidade (min)" not in tend.columns:
        st.caption("Sem dados suficientes para montar a tendência do período.")
    else:
        fig_tend = go.Figure()
        fig_tend.add_scatter(
            x=tend["Dia"], y=tend["Capacidade (min)"], name="Capacidade (jornada + extras)",
            mode="lines", line=dict(color="#9fc5e8", width=2, dash="dot"),
        )
        fig_tend.add_scatter(
            x=tend["Dia"], y=tend["Tempo Real (min)"], name="Tempo Real (status faturáveis)",
            mode="lines", line=dict(color="#f6b26b", width=2),
        )
        fig_tend.add_scatter(
            x=tend["Dia"], y=tend["Tempo Faturado (min)"], name="Tempo Faturado (fechado)",
            mode="lines", fill="tozeroy", line=dict(color="#1f4e78", width=2),
        )
        fig_tend.update_layout(
            height=380, xaxis_title="", yaxis_title="Minutos",
            legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="left", x=0),
            margin=dict(t=40),
        )
        st.plotly_chart(fig_tend, use_container_width=True)
        st.caption(
            "Quando a linha laranja (tempo real) ultrapassa a linha pontilhada (capacidade), o "
            "faturado (área azul) fica limitado na capacidade - por isso as duas ficam próximas "
            "mesmo quando o tempo real é maior."
        )

    col_orgr, col_histr = st.columns(2)
    with col_orgr:
        st.markdown("**Top 5 órgãos por tempo faturado**")
        if r_exec["top_orgaos"].empty:
            st.caption("Sem eventos faturáveis.")
        else:
            t_org = r_exec["top_orgaos"].copy()
            t_org["Tempo Faturado"] = t_org[r_exec["coluna"]].apply(formatar_hms)
            t_org["Protocolos Únicos"] = t_org["Protocolos Únicos"].apply(formatar_numero)
            t_org_exibir = t_org[["Sigla do Órgão", "Protocolos Únicos", "Tempo Faturado"]]
            st.dataframe(t_org_exibir, hide_index=True, use_container_width=True, column_config=_col_centro(t_org_exibir))
    with col_histr:
        st.markdown("**Top 5 históricos por tempo faturado**")
        if r_exec["top_historicos"].empty:
            st.caption("Sem eventos faturáveis.")
        else:
            t_hist = r_exec["top_historicos"].copy()
            t_hist["Histórico"] = t_hist["Histórico"].apply(formatar_nome)
            t_hist["Tempo Faturado"] = t_hist[r_exec["coluna"]].apply(formatar_hms)
            t_hist["Protocolos Únicos"] = t_hist["Protocolos Únicos"].apply(formatar_numero)
            t_hist_exibir = t_hist[["Histórico", "Protocolos Únicos", "Tempo Faturado"]]
            st.dataframe(t_hist_exibir, hide_index=True, use_container_width=True, column_config=_col_centro(t_hist_exibir))

# --- Consolidado (Fechar Fatura) ------------------------------------------------
with aba_consolidado:
    st.markdown(
        "Tabela objetiva para fechar a fatura: uma linha por **Órgão + Histórico + Protocolo**, com "
        "o tempo já fechado pela jornada (soma de cada dia, respeitando a capacidade do agente). "
        "Já vem organizado por órgão abaixo - sem filtro pra não pesar, é só abrir o órgão que quiser conferir."
    )

    consolidado = consolidado_faturamento(df, coluna=COLUNA_FATURAMENTO)
    if consolidado.empty:
        st.warning("Nenhum evento faturável encontrado neste extrato.")
    else:
        m1, m2, m3 = st.columns(3)
        m1.metric("Protocolos Únicos", formatar_numero(consolidado["Protocolo da Solicitação"].nunique()))
        m2.metric("Linhas do Consolidado", formatar_numero(len(consolidado)))
        m3.metric("Tempo Faturável Total (fechado)", formatar_hms(consolidado[COLUNA_FATURAMENTO].sum()))

        if df_por_dia is not None and not df_por_dia.empty and "Capacidade do Dia (min)" in df_por_dia.columns:
            capacidade_real_min = capacidade_real_periodo(df_por_dia)
            tempo_faturado_total = consolidado[COLUNA_FATURAMENTO].sum()
            aproveitamento = (tempo_faturado_total / capacidade_real_min * 100) if capacidade_real_min > 0 else 0.0
            m4, m5 = st.columns(2)
            m4.metric(
                "Capacidade Real", formatar_hms(capacidade_real_min),
                help="Soma da jornada + horas extras de todos os dias em que algum agente teve pelo menos "
                     "um evento faturável - o total que dava para faturar, se tudo coubesse na jornada.",
            )
            m5.metric(
                "Aproveitamento (Faturado / Capacidade Real)", f"{aproveitamento:.0f}%",
                help="Tempo Faturável Total dividido pela Capacidade Real. Menor que 100% é normal "
                     "(nem todo o tempo trabalhado é gasto em histórico faturável); nunca passa de 100%.",
            )

        csv_bytes = consolidado.assign(
            Histórico=consolidado["Histórico"].apply(formatar_nome),
            **{"Tempo Gasto Faturável (hh:mm:ss)": consolidado[COLUNA_FATURAMENTO].apply(formatar_hms)},
        )[[
            "Sigla do Órgão", "Histórico", "Protocolo da Solicitação", "Eventos",
            COLUNA_FATURAMENTO, "Tempo Gasto Faturável (hh:mm:ss)",
        ]].rename(columns={COLUNA_FATURAMENTO: "Tempo Gasto Faturável (min)"}).to_csv(index=False).encode("utf-8-sig")
        st.download_button(
            "⬇️ Baixar consolidado completo (CSV)",
            data=csv_bytes,
            file_name=f"Consolidado_Faturamento_{datetime.now().strftime('%Y%m%d_%H%M')}.csv",
            mime="text/csv",
        )

        st.divider()

        totais_orgao = consolidado.groupby("Sigla do Órgão")[COLUNA_FATURAMENTO].sum().sort_values(ascending=False)
        for orgao in totais_orgao.index:
            cons_orgao = consolidado[consolidado["Sigla do Órgão"] == orgao]
            protocolos_orgao = formatar_numero(cons_orgao["Protocolo da Solicitação"].nunique())
            tempo_orgao = formatar_hms(cons_orgao[COLUNA_FATURAMENTO].sum())
            with st.expander(f"**{orgao}** — {protocolos_orgao} protocolo(s) único(s), {tempo_orgao} faturável"):
                resumo_hist = cons_orgao.groupby("Histórico").agg(
                    **{"Protocolos Únicos": ("Protocolo da Solicitação", "nunique")},
                    Eventos=("Eventos", "sum"),
                    **{COLUNA_FATURAMENTO: (COLUNA_FATURAMENTO, "sum")},
                ).reset_index().sort_values(COLUNA_FATURAMENTO, ascending=False).reset_index(drop=True)
                resumo_hist_exibir = resumo_hist.copy()
                resumo_hist_exibir["Histórico"] = resumo_hist_exibir["Histórico"].apply(formatar_nome)
                resumo_hist_exibir["Protocolos Únicos"] = resumo_hist_exibir["Protocolos Únicos"].apply(formatar_numero)
                resumo_hist_exibir["Eventos"] = resumo_hist_exibir["Eventos"].apply(formatar_numero)
                resumo_hist_exibir["Tempo Faturável"] = resumo_hist_exibir[COLUNA_FATURAMENTO].apply(formatar_hms)
                st.markdown("**Resumo por histórico**")
                resumo_hist_tabela = resumo_hist_exibir[["Histórico", "Protocolos Únicos", "Eventos", "Tempo Faturável"]]
                st.dataframe(
                    resumo_hist_tabela,
                    hide_index=True, use_container_width=True, column_config=_col_centro(resumo_hist_tabela),
                )

                st.markdown("**Detalhe por protocolo**")
                cons_exibir = cons_orgao.copy()
                cons_exibir["Histórico"] = cons_exibir["Histórico"].apply(formatar_nome)
                cons_exibir["Tempo Gasto Faturável"] = cons_exibir[COLUNA_FATURAMENTO].apply(formatar_hms)
                cons_tabela = cons_exibir[["Histórico", "Protocolo da Solicitação", "Eventos", "Tempo Gasto Faturável"]]
                st.dataframe(cons_tabela, hide_index=True, use_container_width=True, column_config=_col_centro(cons_tabela))

# --- Painel Geral ------------------------------------------------------------
with aba_painel:
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Protocolos Únicos", formatar_numero(resumo["protocolos"]))
    c2.metric("Linhas do Extrato", formatar_numero(resumo["linhas"]))
    c3.metric("Eventos Faturáveis", formatar_numero(resumo["faturaveis_sim"]))
    c4.metric(
        "Tempo Faturável Fechado", formatar_hms(resumo["tempo_faturavel_total_min"]),
        help="Já considerando o fechamento por jornada de cada agente/dia.",
    )
    if resumo_bruto["tempo_faturavel_total_min"] > resumo["tempo_faturavel_total_min"] + 0.01:
        st.caption(
            f"Bruto antes do fechamento: {formatar_hms(resumo_bruto['tempo_faturavel_total_min'])} "
            "- reduzido porque a soma de algum(s) agente(s)/dia passou da capacidade. Veja a aba 'Por Dia'."
        )

    c5, c6, c7 = st.columns(3)
    c5.metric("Protocolos com Troca de Canal", formatar_numero(resumo["protocolos_multicanal"]))
    c6.metric("Protocolos com Troca de Órgão", formatar_numero(resumo["protocolos_multiunidade"]))
    if prazo_dias > 0:
        c7.metric("Protocolos com Tratativa Fora do Prazo", formatar_numero(resumo.get("protocolos_fora_prazo", 0)))

    st.markdown("#### Faturamento por histórico")
    fph = faturamento_por_historico(df_filtrado, coluna=COLUNA_FATURAMENTO)
    if fph.empty:
        st.warning("Nenhum evento faturável encontrado neste extrato.")
    else:
        fph_plot = fph.copy()
        fph_plot["Histórico"] = fph_plot["Histórico"].apply(formatar_nome)
        fph_plot["Tempo Faturável"] = fph_plot[COLUNA_FATURAMENTO].apply(formatar_hms)
        fig = px.bar(
            fph_plot, x=COLUNA_FATURAMENTO, y="Histórico", orientation="h",
            text="Tempo Faturável", color=COLUNA_FATURAMENTO, color_continuous_scale="Blues",
        )
        fig.update_layout(yaxis={"categoryorder": "total ascending"}, coloraxis_showscale=False,
                           xaxis_title="Minutos faturáveis (fechado)", yaxis_title="", height=420)
        st.plotly_chart(fig, use_container_width=True)
        with st.expander("Ver tabela"):
            tabela = fph.copy()
            tabela["Histórico"] = tabela["Histórico"].apply(formatar_nome)
            tabela["Tempo Faturável Fechado"] = tabela[COLUNA_FATURAMENTO].apply(formatar_hms)
            tabela["Tempo Médio"] = tabela["Tempo Médio (min)"].apply(formatar_hms)
            tabela["Protocolos Únicos"] = tabela["Protocolos Únicos"].apply(formatar_numero)
            tabela["Eventos"] = tabela["Eventos"].apply(formatar_numero)
            tabela_exibir = tabela[["Histórico", "Protocolos Únicos", "Eventos", "Tempo Faturável Fechado", "Tempo Médio"]]
            st.dataframe(
                tabela_exibir,
                hide_index=True, use_container_width=True, column_config=_col_centro(tabela_exibir),
            )

    st.markdown("#### Faturamento por órgão")
    fpo = faturamento_por_orgao(df_filtrado, coluna=COLUNA_FATURAMENTO)
    if fpo.empty:
        st.warning("Nenhum evento faturável encontrado neste extrato.")
    else:
        fpo_plot = fpo.copy()
        fpo_plot["Tempo Faturável"] = fpo_plot[COLUNA_FATURAMENTO].apply(formatar_hms)
        fig2 = px.bar(
            fpo_plot, x="Sigla do Órgão", y=COLUNA_FATURAMENTO,
            text="Tempo Faturável", color=COLUNA_FATURAMENTO, color_continuous_scale="Teal",
        )
        fig2.update_layout(xaxis={"categoryorder": "total descending"}, coloraxis_showscale=False,
                            yaxis_title="Minutos faturáveis (fechado)", xaxis_title="", height=380)
        st.plotly_chart(fig2, use_container_width=True)
        with st.expander("Ver tabela"):
            tabela2 = fpo.copy()
            tabela2["Tempo Faturável Fechado"] = tabela2[COLUNA_FATURAMENTO].apply(formatar_hms)
            tabela2["Protocolos Únicos"] = tabela2["Protocolos Únicos"].apply(formatar_numero)
            tabela2["Eventos"] = tabela2["Eventos"].apply(formatar_numero)
            tabela2_exibir = tabela2[["Sigla do Órgão", "Protocolos Únicos", "Eventos", "Tempo Faturável Fechado"]]
            st.dataframe(
                tabela2_exibir,
                hide_index=True, use_container_width=True, column_config=_col_centro(tabela2_exibir),
            )

# --- Por Dia -------------------------------------------------------------------
with aba_dia:
    st.markdown(
        "Produção do dia: quantas tratativas aconteceram, quais agentes atuaram, quantos "
        "protocolos únicos e históricos faturáveis cada um tratou - já fechado pela capacidade "
        "real do agente naquele dia. Uma tratativa que começa em um dia e só termina no dia "
        "seguinte é dividida proporcionalmente entre os dois dias, em vez de cair inteira no "
        "dia em que começou."
    )

    td = tratativas_por_dia(df_por_dia)
    if td.empty:
        st.warning("Sem dados de data para montar essa visão.")
    else:
        td = td.copy()
        td["Tratativas (fmt)"] = td["Tratativas"].apply(formatar_numero)
        fig_dia = px.bar(
            td, x="Dia", y="Tratativas", text="Tratativas (fmt)",
            color="Tratativas", color_continuous_scale="Blues",
        )
        fig_dia.update_layout(coloraxis_showscale=False, height=320, yaxis_title="Tratativas", xaxis_title="")
        st.plotly_chart(fig_dia, use_container_width=True)

        faltando = dias_sem_tratativa(df)
        if faltando.empty:
            st.success("Todos os dias do período (do primeiro ao último Marco Inicial) tiveram tratativa.")
        else:
            uteis_faltando = int((~faltando["Fim de Semana"]).sum())
            fds_faltando = int(faltando["Fim de Semana"].sum())
            with st.expander(
                f"⚠️ {formatar_numero(len(faltando))} dia(s) sem nenhuma tratativa no período "
                f"({formatar_numero(uteis_faltando)} dia(s) útil(eis), {formatar_numero(fds_faltando)} fim(ns) de semana)"
            ):
                falt_exibir = faltando.copy()
                falt_exibir["Dia"] = falt_exibir["Dia"].apply(lambda d: d.strftime("%d/%m/%Y"))
                falt_tabela = falt_exibir[["Dia", "Dia da Semana"]]
                st.dataframe(
                    falt_tabela, hide_index=True, use_container_width=True, column_config=_col_centro(falt_tabela),
                )
                st.caption(
                    "Dias entre o primeiro e o último Marco Inicial do extrato sem nenhuma linha registrada - "
                    "confira se são fins de semana/feriados normais ou uma lacuna real nos dados."
                )

        dias_disponiveis = td["Dia"].tolist()
        dia_padrao = td.sort_values("Tratativas", ascending=False).iloc[0]["Dia"]
        dia_sel = st.selectbox(
            "Dia", dias_disponiveis, index=dias_disponiveis.index(dia_padrao),
            format_func=lambda d: d.strftime("%d/%m/%Y"),
        )

        ag = agentes_do_dia(df_por_dia, dia_sel, jornada_min=jornada_min)
        if ag.empty:
            st.info("Nenhum agente identificado nesse dia.")
        else:
            # --- Tabela editável: horas extras por agente, só para este dia ---
            tabela_ag = ag.copy()
            tabela_ag["Horas Extras (h)"] = tabela_ag["Operador Tratamento"].apply(
                lambda a: st.session_state.horas_extras.get((dia_sel, a), 0.0)
            )
            tabela_ag["Tempo Real"] = tabela_ag["Tempo Faturável (min)"].apply(formatar_hms)
            tabela_ag["Capacidade do Dia"] = tabela_ag["Capacidade do Dia (min)"].apply(formatar_hms)
            tabela_ag["Tempo Faturado"] = tabela_ag["Tempo Faturável Fechado (min)"].apply(formatar_hms)
            # Aproveitamento = Tempo Faturado / Capacidade do Dia - mesma definição usada
            # em todas as outras telas (Consolidado, Agentes), pra não confundir com
            # números diferentes pro mesmo nome de coluna.
            tabela_ag["Aproveitamento"] = (
                (tabela_ag["Tempo Faturável Fechado (min)"] / tabela_ag["Capacidade do Dia (min)"].replace(0, pd.NA) * 100)
                .fillna(0).round(0).astype(int).astype(str) + "%"
            )
            tabela_ag["Protocolos Únicos"] = tabela_ag["Protocolos Únicos"].astype(int)
            tabela_ag["⚠️"] = (tabela_ag["Fator de Fechamento"] < 0.999).map({True: "⚠️", False: ""})

            # --- Gráfico: tempo real dos status faturáveis x capacidade do dia x tempo faturado ---
            st.markdown("##### Produção x capacidade, por agente")
            grafico_ag = tabela_ag.sort_values("Capacidade do Dia (min)", ascending=False)
            fig_ag = go.Figure()
            fig_ag.add_bar(
                x=grafico_ag["Operador Tratamento"], y=grafico_ag["Capacidade do Dia (min)"],
                name="Jornada + Horas Extras (capacidade)", marker_color="#cfe2f3",
            )
            fig_ag.add_bar(
                x=grafico_ag["Operador Tratamento"], y=grafico_ag["Tempo Faturável (min)"],
                name="Tempo Real (status faturáveis)", marker_color="#9fc5e8",
            )
            fig_ag.add_bar(
                x=grafico_ag["Operador Tratamento"], y=grafico_ag["Tempo Faturável Fechado (min)"],
                name="Tempo Faturado (fechado)", marker_color="#1f4e78",
            )
            fig_ag.update_layout(
                barmode="overlay", height=420, xaxis_title="", yaxis_title="Minutos",
                legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="left", x=0),
                margin=dict(t=60),
            )
            st.plotly_chart(fig_ag, use_container_width=True)
            st.caption(
                "A barra clara é a capacidade do dia (jornada + horas extras); a barra escura é o "
                "quanto foi efetivamente faturado. Quando a barra intermediária (tempo real) passa da "
                "capacidade, o faturado fica limitado nela - é aí que aparece o ⚠️ na tabela abaixo."
            )

            st.caption(
                "Preencha 'Horas Extras (h)' se o agente trabalhou além da jornada padrão nesse dia."
            )
            editado_ag = st.data_editor(
                tabela_ag[[
                    "Operador Tratamento", "Protocolos Únicos", "Eventos",
                    "Tempo Real", "Horas Extras (h)", "Capacidade do Dia",
                    "Tempo Faturado", "Aproveitamento",
                ]],
                column_config={
                    "Operador Tratamento": st.column_config.TextColumn(disabled=True, alignment="center"),
                    "Protocolos Únicos": st.column_config.NumberColumn(disabled=True, alignment="center"),
                    "Eventos": st.column_config.NumberColumn(disabled=True, alignment="center"),
                    "Tempo Real": st.column_config.TextColumn(
                        disabled=True, help="Tempo real gasto nos históricos faturáveis, sem nenhum corte",
                        alignment="center",
                    ),
                    "Horas Extras (h)": st.column_config.NumberColumn(
                        min_value=0.0, max_value=16.0, step=0.5, help="Horas extras do agente nesse dia específico",
                        alignment="center",
                    ),
                    "Capacidade do Dia": st.column_config.TextColumn(
                        disabled=True, help="Jornada padrão + horas extras informadas", alignment="center",
                    ),
                    "Tempo Faturado": st.column_config.TextColumn(
                        disabled=True, help="O que efetivamente será cobrado - nunca passa da capacidade do dia",
                        alignment="center",
                    ),
                    "Aproveitamento": st.column_config.TextColumn(
                        disabled=True,
                        help="Tempo Faturado dividido pela Capacidade do Dia - nunca passa de 100%.",
                        alignment="center",
                    ),
                },
                hide_index=True, use_container_width=True, key=f"editor_extras_{dia_sel.isoformat()}",
            )

            mudou = False
            for _, r in editado_ag.iterrows():
                chave = (dia_sel, r["Operador Tratamento"])
                novo = float(r["Horas Extras (h)"]) if pd.notna(r["Horas Extras (h)"]) else 0.0
                antigo = st.session_state.horas_extras.get(chave, 0.0)
                if abs(novo - antigo) > 1e-9:
                    if novo == 0.0:
                        st.session_state.horas_extras.pop(chave, None)
                    else:
                        st.session_state.horas_extras[chave] = novo
                    mudou = True
            if mudou:
                st.rerun()

            # --- Resumo do dia: totais, por órgão e por histórico ---
            st.markdown("##### Resumo do dia")
            r1, r2, r3 = st.columns(3)
            r1.metric("Tempo Real do Dia (status faturáveis)", formatar_hms(tabela_ag["Tempo Faturável (min)"].sum()))
            r2.metric("Capacidade Total do Dia (jornada + extras)", formatar_hms(tabela_ag["Capacidade do Dia (min)"].sum()))
            r3.metric("Tempo Faturado do Dia", formatar_hms(tabela_ag["Tempo Faturável Fechado (min)"].sum()))

            COLUNA_FATURAMENTO_DIA = "Tempo Faturável Fechado no Dia (min)"
            dia_dados = df_por_dia[df_por_dia["Dia"] == dia_sel]
            col_org, col_hist = st.columns(2)
            with col_org:
                st.markdown("**Produção do dia por Órgão** (tempo faturado, já fechado pela jornada)")
                res_org = faturamento_por_orgao(dia_dados, coluna=COLUNA_FATURAMENTO_DIA)
                if res_org.empty:
                    st.caption("Sem eventos faturáveis nesse dia.")
                else:
                    res_org_plot = res_org.copy()
                    res_org_plot["Tempo Faturado"] = res_org_plot[COLUNA_FATURAMENTO_DIA].apply(formatar_hms)
                    fig_org_dia = px.bar(
                        res_org_plot, x=COLUNA_FATURAMENTO_DIA, y="Sigla do Órgão", orientation="h",
                        text="Tempo Faturado", color=COLUNA_FATURAMENTO_DIA, color_continuous_scale="Teal",
                    )
                    fig_org_dia.update_layout(
                        yaxis={"categoryorder": "total ascending"}, coloraxis_showscale=False,
                        xaxis_title="Minutos faturados", yaxis_title="", height=320, margin=dict(t=10),
                    )
                    st.plotly_chart(fig_org_dia, use_container_width=True)
                    res_org_exibir = res_org.copy()
                    res_org_exibir["Tempo Faturado"] = res_org_exibir[COLUNA_FATURAMENTO_DIA].apply(formatar_hms)
                    res_org_exibir["Protocolos Únicos"] = res_org_exibir["Protocolos Únicos"].apply(formatar_numero)
                    res_org_tabela = res_org_exibir[["Sigla do Órgão", "Protocolos Únicos", "Eventos", "Tempo Faturado"]]
                    st.dataframe(
                        res_org_tabela,
                        hide_index=True, use_container_width=True, column_config=_col_centro(res_org_tabela),
                    )
            with col_hist:
                st.markdown("**Produção do dia por Histórico** (tempo faturado, já fechado pela jornada)")
                res_hist = faturamento_por_historico(dia_dados, coluna=COLUNA_FATURAMENTO_DIA)
                if res_hist.empty:
                    st.caption("Sem eventos faturáveis nesse dia.")
                else:
                    res_hist_plot = res_hist.copy()
                    res_hist_plot["Histórico"] = res_hist_plot["Histórico"].apply(formatar_nome)
                    res_hist_plot["Tempo Faturado"] = res_hist_plot[COLUNA_FATURAMENTO_DIA].apply(formatar_hms)
                    fig_hist_dia = px.bar(
                        res_hist_plot, x=COLUNA_FATURAMENTO_DIA, y="Histórico", orientation="h",
                        text="Tempo Faturado", color=COLUNA_FATURAMENTO_DIA, color_continuous_scale="Blues",
                    )
                    fig_hist_dia.update_layout(
                        yaxis={"categoryorder": "total ascending"}, coloraxis_showscale=False,
                        xaxis_title="Minutos faturados", yaxis_title="", height=320, margin=dict(t=10),
                    )
                    st.plotly_chart(fig_hist_dia, use_container_width=True)
                    res_hist_exibir = res_hist.copy()
                    res_hist_exibir["Histórico"] = res_hist_exibir["Histórico"].apply(formatar_nome)
                    res_hist_exibir["Tempo Faturado"] = res_hist_exibir[COLUNA_FATURAMENTO_DIA].apply(formatar_hms)
                    res_hist_exibir["Protocolos Únicos"] = res_hist_exibir["Protocolos Únicos"].apply(formatar_numero)
                    res_hist_tabela = res_hist_exibir[["Histórico", "Protocolos Únicos", "Eventos", "Tempo Faturado"]]
                    st.dataframe(
                        res_hist_tabela,
                        hide_index=True, use_container_width=True, column_config=_col_centro(res_hist_tabela),
                    )

            st.markdown("##### Abrir por agente - o que foi tratado")
            filtro_hist_agente = st.radio(
                "Mostrar no detalhamento por agente",
                ["Somente históricos faturáveis", "Todos os históricos"],
                horizontal=True, key=f"filtro_hist_agente_{dia_sel.isoformat()}",
            )
            for _, linha_ag in ag.iterrows():
                agente = linha_ag["Operador Tratamento"]
                fator = linha_ag.get("Fator de Fechamento", 1.0)
                marca = "⚠️ " if fator < 0.999 else ""
                tempo_fechado_ag = linha_ag.get("Tempo Faturável Fechado (min)", linha_ag["Tempo Faturável (min)"])
                titulo = (
                    f"{marca}{agente} — {formatar_numero(int(linha_ag['Protocolos Únicos']))} protocolo(s) único(s), "
                    f"{formatar_hms(tempo_fechado_ag)} fechados"
                )
                with st.expander(titulo):
                    det = detalhe_agente_dia(df_por_dia, dia_sel, agente)
                    if filtro_hist_agente == "Somente históricos faturáveis":
                        det = det[det["Faturável"] == "Sim"]
                    if det.empty:
                        st.caption("Nenhum evento nesse filtro.")
                        continue
                    colunas_det = [
                        "Protocolo da Solicitação", "Histórico", "Serviço", "Canal de Atendimento",
                        "Marco Inicial do Dia", "Marco Final do Dia", "Minutos no Dia", "Faturável",
                        "Tempo Faturável no Dia (min)",
                    ]
                    if "Tempo Faturável Fechado no Dia (min)" in det.columns:
                        colunas_det.append("Tempo Faturável Fechado no Dia (min)")
                    det_exibir = det[colunas_det].copy()
                    det_exibir["Histórico"] = det_exibir["Histórico"].apply(formatar_nome)
                    det_exibir["Marco Inicial do Dia"] = det_exibir["Marco Inicial do Dia"].apply(
                        lambda d: d.strftime("%d/%m/%Y %H:%M:%S") if pd.notna(d) else "-"
                    )
                    det_exibir["Marco Final do Dia"] = det_exibir["Marco Final do Dia"].apply(
                        lambda d: d.strftime("%d/%m/%Y %H:%M:%S") if pd.notna(d) else "-"
                    )
                    det_exibir["Tempo Gasto"] = det_exibir["Minutos no Dia"].apply(formatar_hms)
                    det_exibir["Tempo Faturável"] = det_exibir["Tempo Faturável no Dia (min)"].apply(formatar_hms)
                    colunas_remover = ["Minutos no Dia", "Tempo Faturável no Dia (min)"]
                    if "Tempo Faturável Fechado no Dia (min)" in det_exibir.columns:
                        det_exibir["Tempo Fechado"] = det_exibir["Tempo Faturável Fechado no Dia (min)"].apply(formatar_hms)
                        colunas_remover.append("Tempo Faturável Fechado no Dia (min)")
                    det_exibir = det_exibir.drop(columns=colunas_remover)
                    st.dataframe(det_exibir, hide_index=True, use_container_width=True, column_config=_col_centro(det_exibir))
                    st.caption(
                        "Marco Inicial/Final mostram sempre o horário real registrado. O expediente "
                        f"({expediente_inicio_sel.strftime('%H:%M')}-{expediente_fim_sel.strftime('%H:%M')}) "
                        "só limita a coluna 'Tempo Faturável' - uma ação fora dessa janela tem o horário "
                        "real exibido normalmente, mas Tempo Faturável fica em zero."
                        if expediente_inicio_sel and expediente_fim_sel else
                        "Sem restrição de horário: Marco Inicial/Final mostram o horário real, e todo o "
                        "tempo do evento conta como Tempo Faturável, não importa a hora do dia."
                    )

# --- Agentes ---------------------------------------------------------------------
with aba_agentes:
    st.markdown(
        "Visão por agente: o fechamento do período inteiro (soma do mês) por agente, e um lugar só "
        "para marcar horas extras em qualquer dia dele, sem precisar trocar o dia lá em cima."
    )

    st.markdown("##### Fechamento do período por agente")
    resumo_mensal = resumo_mensal_agentes(df_por_dia)
    if resumo_mensal.empty:
        st.info("Sem dados de agentes para montar essa visão.")
    else:
        tem_fech_mensal = "Tempo Faturado (min)" in resumo_mensal.columns
        rm_exibir = resumo_mensal.copy()
        rm_exibir["Dias com Atividade"] = rm_exibir["Dias com Atividade"].apply(formatar_numero)
        rm_exibir["Protocolos Únicos"] = rm_exibir["Protocolos Únicos"].apply(formatar_numero)
        rm_exibir["Tempo Real"] = rm_exibir["Tempo Real (min)"].apply(formatar_hms)
        colunas_mensal = ["Operador Tratamento", "Dias com Atividade", "Protocolos Únicos", "Tempo Real"]
        if tem_fech_mensal:
            rm_exibir["Capacidade do Período"] = rm_exibir["Capacidade do Período (min)"].apply(formatar_hms)
            rm_exibir["Tempo Faturado"] = rm_exibir["Tempo Faturado (min)"].apply(formatar_hms)
            rm_exibir["Tempo Médio Faturado/Dia"] = rm_exibir["Tempo Médio Faturado por Dia (min)"].apply(formatar_hms)
            rm_exibir["Aproveitamento"] = (
                (rm_exibir["Tempo Faturado (min)"] / rm_exibir["Capacidade do Período (min)"].replace(0, pd.NA) * 100)
                .fillna(0).round(0).astype(int).astype(str) + "%"
            )
            colunas_mensal += ["Capacidade do Período", "Tempo Faturado", "Aproveitamento", "Tempo Médio Faturado/Dia"]
        rm_tabela = rm_exibir[colunas_mensal]
        st.dataframe(rm_tabela, hide_index=True, use_container_width=True, column_config=_col_centro(rm_tabela))
        st.caption(
            "'Dias com Atividade' conta só os dias em que o agente teve pelo menos um evento em "
            "histórico faturável (dias só com histórico não faturável não entram). Tempo Faturado "
            "nunca passa da Capacidade do Período, porque já é a soma dos dias, cada um fechado na "
            "jornada daquele dia. Aproveitamento = Tempo Faturado dividido pela Capacidade do Período. "
            "Tempo Médio Faturado/Dia = Tempo Faturado dividido pelos dias com atividade faturável."
        )

    st.divider()
    st.markdown("##### Marcar horas extras de um agente, dia a dia")
    agentes_disponiveis = agentes_faturaveis(df)
    if not agentes_disponiveis:
        st.info("Nenhum agente com atividade faturável neste extrato.")
    else:
        agente_sel = st.selectbox("Agente", agentes_disponiveis, key="agente_sel_tela_agentes")
        res_ag_dia = resumo_agente_por_dia(df_por_dia, agente_sel)
        if res_ag_dia.empty:
            st.info("Esse agente não tem eventos nesta base.")
        else:
            tabela_ag_todos = res_ag_dia.copy()
            tabela_ag_todos["Horas Extras (h)"] = tabela_ag_todos["Dia"].apply(
                lambda d: st.session_state.horas_extras.get((d, agente_sel), 0.0)
            )
            tabela_ag_todos["Tempo Real"] = tabela_ag_todos["Tempo Real (min)"].apply(formatar_hms)
            tem_fech_ag = "Tempo Faturável Fechado (min)" in tabela_ag_todos.columns
            colunas_editor = ["Dia", "Protocolos Únicos", "Eventos", "Tempo Real", "Horas Extras (h)"]
            column_config_ag = {
                "Dia": st.column_config.DateColumn(disabled=True, format="DD/MM/YYYY", alignment="center"),
                "Protocolos Únicos": st.column_config.NumberColumn(disabled=True, alignment="center"),
                "Eventos": st.column_config.NumberColumn(disabled=True, alignment="center"),
                "Tempo Real": st.column_config.TextColumn(disabled=True, alignment="center"),
                "Horas Extras (h)": st.column_config.NumberColumn(
                    min_value=0.0, max_value=16.0, step=0.5, alignment="center",
                ),
            }
            if tem_fech_ag:
                tabela_ag_todos["Capacidade do Dia"] = tabela_ag_todos["Capacidade do Dia (min)"].apply(formatar_hms)
                tabela_ag_todos["Tempo Faturado"] = tabela_ag_todos["Tempo Faturável Fechado (min)"].apply(formatar_hms)
                colunas_editor = colunas_editor + ["Capacidade do Dia", "Tempo Faturado"]
                column_config_ag["Capacidade do Dia"] = st.column_config.TextColumn(disabled=True, alignment="center")
                column_config_ag["Tempo Faturado"] = st.column_config.TextColumn(disabled=True, alignment="center")

            editado_ag_todos = st.data_editor(
                tabela_ag_todos[colunas_editor],
                column_config=column_config_ag,
                hide_index=True, use_container_width=True, key=f"editor_extras_agente_{agente_sel}",
            )

            mudou_ag = False
            for _, r in editado_ag_todos.iterrows():
                dia_r = r["Dia"]
                if hasattr(dia_r, "date"):
                    dia_r = dia_r.date()
                chave = (dia_r, agente_sel)
                novo = float(r["Horas Extras (h)"]) if pd.notna(r["Horas Extras (h)"]) else 0.0
                antigo = st.session_state.horas_extras.get(chave, 0.0)
                if abs(novo - antigo) > 1e-9:
                    if novo == 0.0:
                        st.session_state.horas_extras.pop(chave, None)
                    else:
                        st.session_state.horas_extras[chave] = novo
                    mudou_ag = True
            if mudou_ag:
                st.rerun()

# --- Buscar Protocolo ---------------------------------------------------------
with aba_protocolo:
    st.markdown("Digite o número do protocolo para ver quem tratou, por qual canal e o que foi feito.")
    protocolo_str = st.text_input("Número do protocolo", placeholder="ex.: 6011389")

    if protocolo_str:
        protocolo_str = protocolo_str.strip()
        try:
            protocolo_num = int(protocolo_str)
        except ValueError:
            protocolo_num = None
            st.error("Digite só números.")

        if protocolo_num is not None:
            linha = rastreabilidade_protocolo(df, protocolo_num)
            if linha.empty:
                st.warning("Protocolo não encontrado neste extrato.")
            else:
                primeira = linha.iloc[0]
                operadores = ", ".join(sorted(linha["Operador Tratamento"].dropna().unique())) or "-"
                canais = ", ".join(sorted(linha["Canal de Atendimento"].dropna().unique()))
                orgaos = ", ".join(sorted(linha["Sigla do Órgão"].dropna().unique()))
                tempo_bruto = linha["Tempo Faturável (min)"].sum()
                tem_fechado = COLUNA_FATURAMENTO in linha.columns
                tempo_total = linha[COLUNA_FATURAMENTO].sum() if tem_fechado else tempo_bruto

                st.success(f"Protocolo {protocolo_num} encontrado - {formatar_numero(len(linha))} evento(s) no histórico.")

                b1, b2, b3, b4 = st.columns(4)
                b1.metric("Órgão", orgaos)
                b2.metric("Canal(is)", canais)
                b3.metric("Quem tratou", operadores if len(operadores) < 30 else f"{operadores[:27]}...")
                b4.metric("Tempo Faturável Fechado", formatar_hms(tempo_total))
                if tem_fechado and tempo_bruto > tempo_total + 0.01:
                    st.caption(
                        f"Bruto antes do fechamento: {formatar_hms(tempo_bruto)} - reduzido porque o "
                        "agente passou da capacidade do dia em algum desses eventos."
                    )

                st.markdown(f"**Serviço:** {primeira['Serviço']}")
                if len(linha["Canal de Atendimento"].unique()) > 1:
                    st.warning("⚠️ Este protocolo teve atendimento por mais de um canal.")
                if len(linha["Sigla do Órgão"].unique()) > 1:
                    st.warning("⚠️ Este protocolo passou por mais de um órgão.")
                if "Fora do Prazo" in linha.columns and linha["Fora do Prazo"].any():
                    dias_max = int(linha["Dias desde Abertura"].max())
                    st.warning(
                        f"⚠️ Este protocolo teve tratativa faturável até {dias_max} dias depois da "
                        f"abertura - acima do prazo definido ({int(prazo_dias)} dias)."
                    )

                st.markdown("##### Linha do tempo")
                colunas_linha_tempo = [
                    "Ordem", "Histórico", "Operador Tratamento", "Canal de Atendimento",
                    "Marco Inicial", "Marco Final", "Tempo Gasto (min)", "Faturável",
                    "Limite (min)", "Tempo Faturável (min)",
                ]
                if tem_fechado:
                    colunas_linha_tempo.append(COLUNA_FATURAMENTO)
                if "Fora do Prazo" in linha.columns:
                    colunas_linha_tempo.append("Fora do Prazo")
                exibir = linha[colunas_linha_tempo].copy()
                exibir["Histórico"] = exibir["Histórico"].apply(formatar_nome)
                exibir["Marco Inicial"] = exibir["Marco Inicial"].apply(
                    lambda d: d.strftime("%d/%m/%Y %H:%M:%S") if pd.notna(d) else "-"
                )
                exibir["Marco Final"] = exibir["Marco Final"].apply(
                    lambda d: d.strftime("%d/%m/%Y %H:%M:%S") if pd.notna(d) else "-"
                )
                exibir["Tempo Gasto"] = exibir["Tempo Gasto (min)"].apply(formatar_hms)
                exibir["Tempo Faturável"] = exibir["Tempo Faturável (min)"].apply(formatar_hms)
                colunas_remover = ["Tempo Gasto (min)", "Tempo Faturável (min)"]
                if tem_fechado:
                    exibir["Tempo Fechado"] = exibir[COLUNA_FATURAMENTO].apply(formatar_hms)
                    colunas_remover.append(COLUNA_FATURAMENTO)
                exibir = exibir.drop(columns=colunas_remover)
                st.dataframe(exibir, hide_index=True, use_container_width=True, column_config=_col_centro(exibir))

# --- Baixar Relatório ----------------------------------------------------------
with aba_baixar:
    st.markdown(
        "Gera o arquivo Excel completo (extrato detalhado + parâmetros + leia-me), já com os "
        "limites definidos acima **e com o fechamento por jornada** (jornada padrão + horas "
        "extras lançadas na aba \"Por Dia\"). **Sempre com a base inteira**, mesmo se houver "
        "filtro aplicado no Painel Geral - para não faltar nada no faturamento."
    )
    gerar = st.button("Gerar arquivo Excel", type="primary")

    if gerar:
        progress_bar = st.progress(0.0)
        status_text = st.empty()

        def progresso(frac, msg):
            progress_bar.progress(min(frac, 1.0))
            status_text.text(msg)

        with st.spinner("Montando o Excel..."):
            st.session_state.xlsx_bytes = montar_workbook(
                df,
                limites=limites,
                progresso=progresso,
                jornada_padrao_min=jornada_min,
                horas_extras=st.session_state.horas_extras,
                historicos_faturaveis=historicos_faturaveis,
                expediente_inicio=expediente_inicio_sel,
                expediente_fim=expediente_fim_sel,
                apenas_dias_uteis=apenas_dias_uteis_sel,
            )
        status_text.text("Concluído.")

    if st.session_state.xlsx_bytes:
        nome_saida = f"Extrato_Faturamento_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
        st.download_button(
            "⬇️ Baixar Extrato_Faturamento.xlsx",
            data=st.session_state.xlsx_bytes,
            file_name=nome_saida,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
        )
        st.caption(
            "Abra no Excel - a aba 'Parâmetros (Avaliar)' já vem preenchida com os limites que "
            "você definiu acima, e pode ser reajustada direto na planilha."
        )
