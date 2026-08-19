"""
Biblioteca compartilhada - Gerador de Extrato para Faturamento (MEC)
=====================================================================

Contém toda a lógica de processamento, cálculo de faturamento e montagem
do relatório, usada tanto pelo script de terminal
(gerar_relatorio_faturamento.py) quanto pelo app web (app.py).

REGRAS APLICADAS
-----------------
  - As linhas são ordenadas por Protocolo + Data de Atualização Completa.
  - Marco Inicial = Data de Atualização Completa do próprio histórico.
  - Marco Final = Data de Atualização Completa do PRÓXIMO histórico do
    mesmo protocolo, menos 1 segundo.
  - Tempo Gasto = duração real até o próximo evento (próximo Marco Inicial
    menos este Marco Inicial).
  - Para o ÚLTIMO histórico de cada protocolo (não há próximo evento):
    Marco Final = Marco Inicial e Tempo Gasto = 0.
  - Faturável = "Sim" apenas para os históricos listados em
    HISTORICOS_FATURAVEIS (edite a lista abaixo se a relação mudar).
  - Tempo Faturável = Tempo Gasto, limitado (capado) pelo Limite (min)
    definido para aquele histórico. Sem limite definido (branco ou 0) =
    usa o tempo real. Histórico não faturável = 0.
"""

import io
import time
from datetime import datetime
from datetime import time as dt_time
from typing import Optional

import numpy as np
import pandas as pd
from openpyxl import Workbook
from openpyxl.cell import WriteOnlyCell
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

# ---------------------------------------------------------------------------
# CONFIGURAÇÃO - ajuste aqui se a relação de históricos faturáveis mudar
# ---------------------------------------------------------------------------
HISTORICOS_FATURAVEIS = [
    "Aguardando retorno do demandante",
    "Análise Analista",
    "Análise Especialista",
    "Em processamento",
    "Finalizado Analista",
    "Finalizado Especialista",
    "RECLASSIFICADA",
    "Reencaminhamento de demanda Analista",
    "Reencaminhamento de demanda Especialista",
    "Resposta Parcial",
    "Tratamento aguardando retorno do órgão setor",
]

FONT_NAME = "Arial"
PARAM_SHEET_NAME = "Parâmetros (Avaliar)"

COLUNAS_OBRIGATORIAS = [
    "Protocolo da Solicitação", "Serviço", "Sigla do Órgão", "Data de Abertura",
    "Data de Atualização Completa", "Data de Finalização", "Operador Tratamento",
    "Canal de Atendimento", "Histórico",
]


# ---------------------------------------------------------------------------
# Utilitário de formatação (para exibição amigável ao usuário leigo)
# ---------------------------------------------------------------------------
def formatar_minutos(minutos) -> str:
    """Converte minutos (float) em algo tipo '2h 15min' ou '38min'."""
    if minutos is None or (isinstance(minutos, float) and np.isnan(minutos)):
        return "-"
    total_min = round(float(minutos))
    h, m = divmod(total_min, 60)
    if h > 0:
        return f"{h}h {m}min"
    return f"{m}min"


def formatar_hms(minutos) -> str:
    """Converte minutos (float) em 'hh:mm:ss', ex.: 135.5 -> '02:15:30'."""
    if minutos is None or (isinstance(minutos, float) and np.isnan(minutos)):
        return "-"
    total_segundos = int(round(float(minutos) * 60))
    h, rem = divmod(total_segundos, 3600)
    m, s = divmod(rem, 60)
    return f"{h:02d}:{m:02d}:{s:02d}"


def formatar_numero(n) -> str:
    """Formata um número inteiro no padrão brasileiro: 10.000 (ponto como
    separador de milhar). Use para contagens/quantidades - não para
    identificadores como número de protocolo."""
    if n is None or (isinstance(n, float) and np.isnan(n)):
        return "-"
    try:
        return f"{int(round(float(n))):,}".replace(",", ".")
    except (TypeError, ValueError):
        return str(n)


_CONECTORES_NOME = {"de", "da", "do", "das", "dos", "e"}


def formatar_nome(nome) -> str:
    """Normaliza nomes de pessoas (ex.: vindos em CAIXA ALTA do sistema) para
    'Primeira Letra Maiúscula', mantendo conectores (de/da/do/das/dos/e) em
    minúsculo. 'VIVIANE MAZETTI DE CASTRO' -> 'Viviane Mazetti de Castro'."""
    if nome is None or (isinstance(nome, float) and np.isnan(nome)):
        return nome
    palavras = str(nome).strip().split()
    if not palavras:
        return nome
    resultado = []
    for i, p in enumerate(palavras):
        pl = p.lower()
        if i > 0 and pl in _CONECTORES_NOME:
            resultado.append(pl)
        else:
            resultado.append(pl[:1].upper() + pl[1:])
    return " ".join(resultado)


# ---------------------------------------------------------------------------
# ETAPA 1 - processar o extrato (marcos, tempo gasto, faturável)
# ---------------------------------------------------------------------------
def processar_extrato(arquivo) -> pd.DataFrame:
    """arquivo: caminho (str/Path) ou objeto tipo arquivo (bytes) - ambos aceitos pelo pandas."""
    df = pd.read_excel(arquivo)

    faltando = [c for c in COLUNAS_OBRIGATORIAS if c not in df.columns]
    if faltando:
        raise ValueError(f"Colunas ausentes no arquivo de entrada: {faltando}")

    # tiebreaker estável para timestamps duplicados dentro do mesmo protocolo
    df["_ordem_original"] = np.arange(len(df))
    df = df.sort_values(
        ["Protocolo da Solicitação", "Data de Atualização Completa", "_ordem_original"],
        kind="mergesort",
    ).reset_index(drop=True)

    df["_proximo_marco"] = df.groupby("Protocolo da Solicitação")["Data de Atualização Completa"].shift(-1)
    ultimo = df["_proximo_marco"].isna()

    df["Marco Inicial"] = df["Data de Atualização Completa"]
    df["Marco Final"] = np.where(
        ultimo, df["Marco Inicial"], df["_proximo_marco"] - pd.Timedelta(seconds=1)
    )
    df["Marco Final"] = pd.to_datetime(df["Marco Final"])

    # Tempo Gasto = Marco Final - Marco Inicial, sempre - assim bate exatamente
    # com o que aparece nas colunas Marco Inicial/Marco Final (antes, Tempo
    # Gasto usava o próximo marco sem o ajuste de -1s, ficando 1 segundo à
    # frente do que os marcos exibidos mostravam).
    df["_tempo_delta"] = df["Marco Final"] - df["Marco Inicial"]
    df["Tempo Gasto (min)"] = (df["_tempo_delta"] / pd.Timedelta(minutes=1)).round(2)

    def fmt_hms(td):
        total = int(td.total_seconds())
        h, rem = divmod(total, 3600)
        m, s = divmod(rem, 60)
        return f"{h:02d}:{m:02d}:{s:02d}"

    df["Tempo Gasto (hh:mm:ss)"] = df["_tempo_delta"].apply(fmt_hms)
    df["Faturável"] = np.where(df["Histórico"].isin(HISTORICOS_FATURAVEIS), "Sim", "Não")

    # Nomes de agentes costumam vir em CAIXA ALTA do sistema de origem -
    # normaliza para leitura mais fácil (mantém em coluna própria, não mexe
    # no restante dos dados).
    df["Operador Tratamento"] = df["Operador Tratamento"].apply(formatar_nome)

    df = df.drop(columns=["_ordem_original", "_proximo_marco", "_tempo_delta"])
    return df


def historicos_distintos(df: pd.DataFrame) -> list:
    """Lista (ordenada, sem repetição) de todos os históricos encontrados no
    extrato - para o usuário escolher quais contam para o faturamento."""
    return sorted(df["Histórico"].dropna().unique().tolist())


def aplicar_faturaveis(df: pd.DataFrame, historicos_faturaveis: Optional[list] = None) -> pd.DataFrame:
    """Marca a coluna 'Faturável' (Sim/Não) conforme a lista de históricos
    escolhida (por padrão, HISTORICOS_FATURAVEIS). Chame de novo para
    sobrescrever a marcação feita em `processar_extrato`, por exemplo depois
    que o usuário ajustar a seleção na tela."""
    historicos_faturaveis = historicos_faturaveis if historicos_faturaveis is not None else HISTORICOS_FATURAVEIS
    df = df.copy()
    df["Faturável"] = np.where(df["Histórico"].isin(historicos_faturaveis), "Sim", "Não")
    return df


# ---------------------------------------------------------------------------
# ETAPA 2 - aplicar limites (caps) e calcular Tempo Faturável
# ---------------------------------------------------------------------------
def limites_padrao(historicos_faturaveis: Optional[list] = None) -> dict:
    """Dict histórico -> limite (min). None = sem limite."""
    historicos_faturaveis = historicos_faturaveis if historicos_faturaveis is not None else HISTORICOS_FATURAVEIS
    return {h: None for h in historicos_faturaveis}


def aplicar_limites(
    df: pd.DataFrame, limites: Optional[dict] = None, minimo_evento_min: float = 0.0
) -> pd.DataFrame:
    """Recebe o df já processado (com Tempo Gasto e Faturável) e adiciona
    'Limite (min)' e 'Tempo Faturável (min)'/'(hh:mm:ss)', usando a mesma
    regra da fórmula do Excel: sem limite (None/0/branco) = usa o tempo
    real; senão, usa o menor entre tempo real e o limite.

    `minimo_evento_min`, se > 0, é um piso: todo evento faturável passa a
    valer pelo menos esse tempo, mesmo que o cálculo real dê um valor menor
    (inclusive zero - comum em eventos que são a última linha do protocolo,
    sem um "próximo evento" para medir a duração real). Existe para não
    deixar de fora o tempo mínimo que leva pra registrar/fechar um
    protocolo. NOTA: para o piso realmente aparecer no Tempo Faturável
    Fechado final de um evento de duração zero, `expandir_por_dia` precisa
    creditar esse evento como "instantâneo" (ver lá) - só marcar aqui não
    é suficiente, porque o rateio por dia normalmente zera eventos sem
    duração real.

    Totalmente vetorizado (sem .apply linha a linha) - importante porque
    essa função roda de novo a cada interação na tela, e um extrato com
    centenas de milhares de linhas ficaria perceptivelmente lento com
    .apply(axis=1)."""
    limites = limites or {}
    df = df.copy()

    def limite_de(hist):
        v = limites.get(hist)
        return v if v not in (None, "", 0) else None

    df["Limite (min)"] = df["Histórico"].map(limite_de)

    lim_num = pd.to_numeric(df["Limite (min)"], errors="coerce")
    tempo_com_limite = np.minimum(df["Tempo Gasto (min)"], lim_num)
    tempo_sem_limite = df["Tempo Gasto (min)"]
    tempo_faturavel = np.where(lim_num.notna(), tempo_com_limite, tempo_sem_limite)
    tempo_faturavel = np.where(df["Faturável"] == "Sim", tempo_faturavel, 0.0)
    if minimo_evento_min and minimo_evento_min > 0:
        tempo_faturavel = np.where(
            df["Faturável"] == "Sim",
            np.maximum(tempo_faturavel, minimo_evento_min),
            tempo_faturavel,
        )
    df["Tempo Faturável (min)"] = np.round(tempo_faturavel, 2)

    total_seg = np.round(df["Tempo Faturável (min)"].to_numpy() * 60).astype(np.int64)
    h, rem = np.divmod(total_seg, 3600)
    mi, s = np.divmod(rem, 60)
    df["Tempo Faturável (hh:mm:ss)"] = (
        pd.Series(h, index=df.index).astype(str).str.zfill(2) + ":" +
        pd.Series(mi, index=df.index).astype(str).str.zfill(2) + ":" +
        pd.Series(s, index=df.index).astype(str).str.zfill(2)
    )
    return df


# ---------------------------------------------------------------------------
# ANALYTICS - resumo, agregações e rastreabilidade (para o dashboard)
# ---------------------------------------------------------------------------
def resumo_geral(df: pd.DataFrame, coluna: str = "Tempo Faturável (min)") -> dict:
    fat = df[df["Faturável"] == "Sim"]
    mc = df.groupby("Protocolo da Solicitação")["Canal de Atendimento"].nunique()
    mo = df.groupby("Protocolo da Solicitação")["Sigla do Órgão"].nunique()
    resumo = {
        "linhas": len(df),
        # só protocolos com pelo menos um evento faturável - bate com o
        # Consolidado e o Resumo Executivo, que usam o mesmo critério.
        "protocolos": int(fat["Protocolo da Solicitação"].nunique()),
        "faturaveis_sim": int(len(fat)),
        "faturaveis_nao": int(len(df) - len(fat)),
        "tempo_faturavel_total_min": float(df.get(coluna, pd.Series(dtype=float)).sum()),
        "protocolos_multicanal": int((mc > 1).sum()),
        "protocolos_multiunidade": int((mo > 1).sum()),
    }
    if "Fora do Prazo" in df.columns:
        fora = df[df["Fora do Prazo"]]
        resumo["eventos_fora_prazo"] = int(len(fora))
        resumo["protocolos_fora_prazo"] = int(fora["Protocolo da Solicitação"].nunique())
        resumo["tempo_fora_prazo_min"] = float(fora.get(coluna, pd.Series(dtype=float)).sum())
    return resumo


def faturamento_por_historico(df: pd.DataFrame, coluna: str = "Tempo Faturável (min)") -> pd.DataFrame:
    """Soma de Tempo Faturável (ou Tempo Faturável Fechado, se `coluna`
    apontar para ele) e contagem de eventos, por histórico faturável."""
    fat = df[df["Faturável"] == "Sim"]
    g = fat.groupby("Histórico").agg(
        Eventos=("Histórico", "count"),
        **{"Protocolos Únicos": ("Protocolo da Solicitação", "nunique")},
        **{coluna: (coluna, "sum")},
        **{"Tempo Médio (min)": (coluna, "mean")},
    ).reset_index()
    g = g.sort_values(coluna, ascending=False).reset_index(drop=True)
    return g


def faturamento_por_orgao(df: pd.DataFrame, coluna: str = "Tempo Faturável (min)") -> pd.DataFrame:
    fat = df[df["Faturável"] == "Sim"]
    g = fat.groupby("Sigla do Órgão").agg(
        Eventos=("Sigla do Órgão", "count"),
        **{"Protocolos Únicos": ("Protocolo da Solicitação", "nunique")},
        **{coluna: (coluna, "sum")},
    ).reset_index()
    g = g.sort_values(coluna, ascending=False).reset_index(drop=True)
    return g


def tempo_medio_por_historico(df: pd.DataFrame) -> pd.DataFrame:
    """Tempo médio real gasto (não capado) por histórico faturável - útil
    para calibrar os limites (caps)."""
    fat = df[df["Faturável"] == "Sim"]
    g = fat.groupby("Histórico").agg(
        Eventos=("Histórico", "count"),
        **{"Tempo Médio Real (min)": ("Tempo Gasto (min)", "mean")},
        **{"Tempo Máximo Real (min)": ("Tempo Gasto (min)", "max")},
    ).reset_index()
    g = g.sort_values("Tempo Médio Real (min)", ascending=False).reset_index(drop=True)
    return g


def protocolos_unicos(df: pd.DataFrame) -> pd.Series:
    return df["Protocolo da Solicitação"].drop_duplicates().sort_values()


def agentes_faturaveis(df: pd.DataFrame) -> list:
    """Lista (ordenada) só dos agentes que têm pelo menos um evento em
    histórico faturável - agente que só aparece em históricos não
    faturáveis não entra nas telas/relatórios por agente."""
    fat = df[df["Faturável"] == "Sim"]
    return sorted(fat["Operador Tratamento"].dropna().unique().tolist())


# ---------------------------------------------------------------------------
# Prazo máximo - sinaliza tratativas em protocolos "velhos demais"
# ---------------------------------------------------------------------------
PRAZO_PADRAO_DIAS = 90


def aplicar_prazo(df: pd.DataFrame, prazo_dias: Optional[int] = PRAZO_PADRAO_DIAS) -> pd.DataFrame:
    """Adiciona 'Dias desde Abertura' (Marco Inicial - Data de Abertura) e
    'Fora do Prazo' (True para eventos faturáveis tratados depois do prazo
    combinado). prazo_dias=None desliga a checagem (tudo False)."""
    df = df.copy()
    dias = (df["Marco Inicial"] - df["Data de Abertura"]).dt.days
    df["Dias desde Abertura"] = dias
    if prazo_dias:
        df["Fora do Prazo"] = (dias > prazo_dias) & (df["Faturável"] == "Sim")
    else:
        df["Fora do Prazo"] = False
    return df


def protocolos_fora_prazo(df: pd.DataFrame) -> pd.DataFrame:
    """Um resumo por protocolo dos casos com tratativa fora do prazo -
    para auditoria/justificativa junto ao cliente."""
    if "Fora do Prazo" not in df.columns:
        return pd.DataFrame()
    fora = df[df["Fora do Prazo"]]
    if fora.empty:
        return pd.DataFrame()
    g = fora.groupby("Protocolo da Solicitação").agg(
        Serviço=("Serviço", "first"),
        Órgão=("Sigla do Órgão", "first"),
        **{"Data de Abertura": ("Data de Abertura", "first")},
        **{"Eventos Fora do Prazo": ("Histórico", "count")},
        **{"Máximo de Dias": ("Dias desde Abertura", "max")},
        **{"Tempo Faturável Fora do Prazo (min)": ("Tempo Faturável (min)", "sum")},
    ).reset_index()
    return g.sort_values("Máximo de Dias", ascending=False).reset_index(drop=True)


# ---------------------------------------------------------------------------
# Divisão por dia - uma tratativa nem sempre começa e termina no mesmo dia
# (ex.: fica "Em processamento" das 23h50 até 00h10 do dia seguinte). Para
# não jogar o evento inteiro no dia do Marco Inicial, cada linha é recortada
# nos limites da meia-noite e o tempo é rateado proporcionalmente entre os
# dias que ela realmente cobre. É essa base "por dia" que alimenta a aba
# Por Dia e o fechamento por jornada.
# ---------------------------------------------------------------------------
def _dividir_intervalo_por_dia(ini, fim):
    """Recorta [ini, fim] nos limites da meia-noite. Devolve uma lista de
    (dia, marco_inicial_do_segmento, marco_final_do_segmento, minutos)."""
    if pd.isna(ini):
        return []
    if pd.isna(fim) or fim <= ini:
        return [(ini.date(), ini, fim if pd.notna(fim) else ini, 0.0)]
    segmentos = []
    cursor = ini
    while cursor < fim:
        proxima_meia_noite = pd.Timestamp(cursor.date() + pd.Timedelta(days=1))
        limite = min(fim, proxima_meia_noite)
        minutos = (limite - cursor).total_seconds() / 60
        segmentos.append((cursor.date(), cursor, limite, minutos))
        cursor = limite
    return segmentos


_COLUNAS_ID_DIA = [
    "Protocolo da Solicitação", "Serviço", "Histórico", "Operador Tratamento",
    "Canal de Atendimento", "Sigla do Órgão", "Faturável",
]

# Expediente padrão: todos os agentes entram às 08h e saem às 18h - dentro
# dessa janela de 10h é que cabem as 8h48min de jornada (o resto é
# intervalo). O "Marco Inicial"/"Marco Final" continuam mostrando a hora
# real em que a ação foi registrada (para rastreabilidade); só o tempo
# FATURÁVEL de cada dia é que passa a contar somente a parte que caiu
# dentro do expediente - ação registrada fora desse horário não é
# faturada, mesmo que o Tempo Gasto real seja maior.
EXPEDIENTE_INICIO_PADRAO = dt_time(8, 0)
EXPEDIENTE_FIM_PADRAO = dt_time(18, 0)

# Por padrão, sábado e domingo não têm expediente - mesmo que uma tratativa
# fique aberta atravessando o fim de semana (ex.: aberta sexta à tarde, só
# finalizada segunda de manhã, sem ninguém mexer no sábado/domingo), esses
# dois dias não geram Tempo Faturável nenhum, porque ninguém trabalhou
# neles. Sem essa checagem, o rateio por dia contaria sábado e domingo como
# se fossem dias normais de expediente, faturando tempo que não foi
# efetivamente trabalhado.
APENAS_DIAS_UTEIS_PADRAO = True


def _e_fim_de_semana(dia) -> bool:
    return dia.weekday() >= 5  # 5=sábado, 6=domingo


def _minutos_no_expediente(dia, ini, fim, expediente_inicio, expediente_fim, apenas_dias_uteis=APENAS_DIAS_UTEIS_PADRAO):
    """Minutos de [ini, fim] (já dentro de um único dia `dia`) que caem
    dentro da janela [expediente_inicio, expediente_fim] daquele dia. Se
    `apenas_dias_uteis` e `dia` for sábado/domingo, devolve 0 mesmo que o
    intervalo se sobreponha ao horário do expediente."""
    if expediente_inicio is None or expediente_fim is None:
        return max(0.0, (fim - ini).total_seconds() / 60)
    if apenas_dias_uteis and _e_fim_de_semana(dia):
        return 0.0
    janela_ini = pd.Timestamp.combine(dia, expediente_inicio)
    janela_fim = pd.Timestamp.combine(dia, expediente_fim)
    ini_c = max(ini, janela_ini)
    fim_c = min(fim, janela_fim)
    if fim_c <= ini_c:
        return 0.0
    return (fim_c - ini_c).total_seconds() / 60


def _clip_expediente(dia, ini, fim, expediente_inicio, expediente_fim, apenas_dias_uteis=APENAS_DIAS_UTEIS_PADRAO):
    """Recorta [ini, fim] (já dentro de um único dia `dia`) na janela do
    expediente. Devolve (marco_inicial_exibido, marco_final_exibido,
    minutos_dentro_do_expediente). O marco exibido é sempre o horário REAL
    registrado (`ini`/`fim`), mesmo quando parte do intervalo cai fora do
    expediente - o expediente só limita `minutos_dentro_do_expediente`
    (o que efetivamente vira Tempo Faturável), nunca o horário mostrado na
    tela. Se `apenas_dias_uteis` e `dia` for sábado/domingo, devolve 0
    minutos sempre - fim de semana não tem expediente, mesmo que uma
    tratativa aberta numa sexta só seja retomada na segunda."""
    if expediente_inicio is None or expediente_fim is None:
        return ini, fim, max(0.0, (fim - ini).total_seconds() / 60)
    if apenas_dias_uteis and _e_fim_de_semana(dia):
        return ini, fim, 0.0
    janela_ini = pd.Timestamp.combine(dia, expediente_inicio)
    janela_fim = pd.Timestamp.combine(dia, expediente_fim)
    ini_c = max(ini, janela_ini)
    fim_c = min(fim, janela_fim)
    if fim_c <= ini_c:
        return ini, fim, 0.0
    return ini, fim, (fim_c - ini_c).total_seconds() / 60


def expandir_por_dia(
    df: pd.DataFrame,
    expediente_inicio: Optional[dt_time] = EXPEDIENTE_INICIO_PADRAO,
    expediente_fim: Optional[dt_time] = EXPEDIENTE_FIM_PADRAO,
    apenas_dias_uteis: bool = APENAS_DIAS_UTEIS_PADRAO,
) -> pd.DataFrame:
    """Atribui cada evento inteiro ao dia da Data de Atualização (Marco
    Inicial) - não divide mais o evento entre os dias que ele atravessa,
    mesmo quando o Marco Final cai num dia seguinte. Isso evita "dias
    fantasma": quando um evento longo (ex.: um protocolo parado 23 dias
    num status faturável) é limitado por `limite_evento_min` em
    `aplicar_limites`, o tempo já capado (ex.: 10 min) deixava de
    representar trabalho contínuo - espalhar uma fração proporcional dele
    por cada um dos 23 dias que o intervalo bruto cobria criava dezenas de
    "dias com atividade" com frações insignificantes (segundos), quando na
    prática o trabalho aconteceu (ou pelo menos foi registrado) num único
    momento. Contar tudo no dia do registro é mais simples e evita esse
    efeito.

    Só conta como faturável o evento se `apenas_dias_uteis` (padrão True) e
    o dia da Data de Atualização não for sábado/domingo, e - se
    `expediente_inicio`/`expediente_fim` estiverem definidos (por padrão
    não estão mais no app) - se o horário registrado cair dentro dessa
    janela.

    Colunas devolvidas: '_idx' (índice da linha original em `df`), 'Dia'
    (data da Data de Atualização), 'Marco Inicial do Dia', 'Marco Final do
    Dia' (sempre o horário REAL registrado, sem recorte), 'Minutos no Dia'
    (duração real do evento, para conferir contra o extrato bruto - pode
    ultrapassar 24h se o evento levou dias até o próximo status, já que não
    dividimos mais entre dias), 'Tempo Faturável no Dia (min)' (o Tempo
    Faturável da linha original, em cheio, se o dia/horário do registro
    passar nas checagens acima, senão 0), 'Dividido entre Dias' (sempre
    False - mantido só por compatibilidade com telas/Excel antigos), mais
    as colunas de identificação (Protocolo, Serviço, Histórico, Operador,
    Canal, Órgão, Faturável)."""
    cols_id = [c for c in _COLUNAS_ID_DIA if c in df.columns]
    # seleciona só as colunas necessárias antes de copiar - evita carregar
    # dezenas de colunas do extrato original que não são usadas aqui,
    # importante em bases grandes (centenas de milhares de linhas)
    colunas_necessarias = ["Marco Inicial", "Marco Final", "Tempo Faturável (min)"] + cols_id
    d = df.dropna(subset=["Marco Inicial"])[colunas_necessarias].copy()
    if d.empty:
        return pd.DataFrame()
    d["_idx"] = d.index
    d["Dia"] = d["Marco Inicial"].dt.date
    d["Marco Inicial do Dia"] = d["Marco Inicial"]
    d["Marco Final do Dia"] = d["Marco Final"]
    d["Minutos no Dia"] = (d["Marco Final"] - d["Marco Inicial"]).dt.total_seconds() / 60

    if apenas_dias_uteis:
        dia_ts = pd.to_datetime(d["Dia"])
        conta = ~(dia_ts.dt.weekday >= 5)
    else:
        conta = pd.Series(True, index=d.index)

    if expediente_inicio is not None and expediente_fim is not None:
        dia_ts = pd.to_datetime(d["Dia"])
        janela_ini = dia_ts + pd.Timedelta(hours=expediente_inicio.hour, minutes=expediente_inicio.minute)
        janela_fim = dia_ts + pd.Timedelta(hours=expediente_fim.hour, minutes=expediente_fim.minute)
        # checa o horário de registro (Marco Inicial) contra a janela do
        # dia dele - não há mais um "Marco Final do mesmo dia" pra clipar,
        # já que o evento pode levar dias até o próximo status.
        dentro_expediente = (d["Marco Inicial"] >= janela_ini) & (d["Marco Inicial"] < janela_fim)
        conta = conta & dentro_expediente

    d["Tempo Faturável no Dia (min)"] = d["Tempo Faturável (min)"].where(conta, 0.0)
    d["Dividido entre Dias"] = False
    d = d.drop(columns=["Marco Inicial", "Marco Final", "Tempo Faturável (min)"])
    d["Minutos no Dia"] = d["Minutos no Dia"].round(4)
    d["Tempo Faturável no Dia (min)"] = d["Tempo Faturável no Dia (min)"].round(4)
    return d.reset_index(drop=True)


# ---------------------------------------------------------------------------
# Fechamento por jornada - o faturamento de um agente num dia não pode
# passar da capacidade real dele (jornada padrão + horas extras daquele dia)
# ---------------------------------------------------------------------------
JORNADA_PADRAO_MIN = 8 * 60 + 48  # 8h48min


def _fmt_hms_min(m) -> str:
    total = int(round(float(m) * 60))
    h, rem = divmod(total, 3600)
    mi, s = divmod(rem, 60)
    return f"{h:02d}:{mi:02d}:{s:02d}"


def expandir_e_fechar_por_dia(
    df: pd.DataFrame,
    jornada_padrao_min: float = JORNADA_PADRAO_MIN,
    horas_extras: Optional[dict] = None,
    expediente_inicio: Optional[dt_time] = EXPEDIENTE_INICIO_PADRAO,
    expediente_fim: Optional[dt_time] = EXPEDIENTE_FIM_PADRAO,
    apenas_dias_uteis: bool = APENAS_DIAS_UTEIS_PADRAO,
) -> pd.DataFrame:
    """Expande o extrato por dia (`expandir_por_dia`) e fecha cada (dia,
    agente) na capacidade real dele (jornada padrão + horas extras daquele
    dia). Essa é a base usada por todas as visões "por dia" do relatório -
    produção do dia, agentes do dia, detalhe do agente e o resumo de
    fechamento no Excel - já com o Marco Inicial/Final corretamente
    recortado nos dias que cada evento realmente cobre, só contando como
    faturável a parte de cada dia dentro do expediente (`expediente_inicio`-
    `expediente_fim`, padrão 08h-18h), e - se `apenas_dias_uteis` - nunca
    contando sábado/domingo, mesmo que uma tratativa aberta numa sexta só
    seja retomada na segunda.

    Adiciona 'Capacidade do Dia (min)', 'Fator de Fechamento' e 'Tempo
    Faturável Fechado no Dia (min)' à tabela expandida."""
    horas_extras = horas_extras or {}
    exp = expandir_por_dia(
        df, expediente_inicio=expediente_inicio, expediente_fim=expediente_fim,
        apenas_dias_uteis=apenas_dias_uteis,
    )
    if exp.empty:
        return exp
    exp["Operador Tratamento"] = exp["Operador Tratamento"].fillna("Não informado")

    soma = exp.groupby(["Dia", "Operador Tratamento"])["Tempo Faturável no Dia (min)"].sum() \
        .rename("_soma_bruta").reset_index()
    soma["Capacidade do Dia (min)"] = soma.apply(
        lambda r: jornada_padrao_min + (horas_extras.get((r["Dia"], r["Operador Tratamento"]), 0) or 0) * 60,
        axis=1,
    )
    soma["Fator de Fechamento"] = soma.apply(
        lambda r: min(1.0, r["Capacidade do Dia (min)"] / r["_soma_bruta"]) if r["_soma_bruta"] > 0 else 1.0,
        axis=1,
    )
    exp = exp.merge(soma[["Dia", "Operador Tratamento", "Capacidade do Dia (min)", "Fator de Fechamento"]],
                     on=["Dia", "Operador Tratamento"], how="left")
    exp["Tempo Faturável Fechado no Dia (min)"] = (
        exp["Tempo Faturável no Dia (min)"] * exp["Fator de Fechamento"]
    )

    # Garantia: a soma do Tempo Faturável Fechado por (Dia, Agente) nunca pode
    # passar da Capacidade do Dia - com muitas linhas para o mesmo agente/dia
    # (evento dividido por dia, vários eventos no mesmo dia), o arredondamento
    # de cada linha pode acumular um erro de fração de segundo e a soma passar
    # da capacidade por uma casa decimal mínima, o que aparecia na tela como
    # "Tempo Faturado" 1 segundo maior que "Capacidade do Dia". Se a soma do
    # grupo passar da capacidade, reescala as linhas daquele grupo
    # proporcionalmente para baterem exatamente com a capacidade.
    soma_grupo = exp.groupby(["Dia", "Operador Tratamento"])["Tempo Faturável Fechado no Dia (min)"].transform("sum")
    fator_correcao = np.where(soma_grupo > exp["Capacidade do Dia (min)"], exp["Capacidade do Dia (min)"] / soma_grupo, 1.0)
    # sem arredondar aqui de propósito: arredondar linha a linha reintroduziria
    # o mesmo erro acumulado que a correção acima acabou de eliminar. Cada
    # função que consome essa coluna já arredonda no final, depois de somar.
    exp["Tempo Faturável Fechado no Dia (min)"] = exp["Tempo Faturável Fechado no Dia (min)"] * fator_correcao
    return exp


def fechar_faturamento_por_jornada(
    df: pd.DataFrame,
    jornada_padrao_min: float = JORNADA_PADRAO_MIN,
    horas_extras: Optional[dict] = None,
    expediente_inicio: Optional[dt_time] = EXPEDIENTE_INICIO_PADRAO,
    expediente_fim: Optional[dt_time] = EXPEDIENTE_FIM_PADRAO,
    df_por_dia: Optional[pd.DataFrame] = None,
    apenas_dias_uteis: bool = APENAS_DIAS_UTEIS_PADRAO,
) -> pd.DataFrame:
    """Fecha o Tempo Faturável na capacidade real do agente por dia, já
    considerando que um evento pode atravessar a meia-noite (ver
    `expandir_e_fechar_por_dia`), que só conta como faturável a parte de
    cada dia dentro do expediente (`expediente_inicio`-`expediente_fim`,
    padrão 08h-18h - passe None nos dois para desligar essa checagem), e
    que - se `apenas_dias_uteis` - sábado/domingo nunca contam, mesmo que
    uma tratativa aberta numa sexta só seja retomada na segunda. Para cada
    (dia, agente): soma o Tempo Faturável (já só o que caiu dentro do
    expediente, em dia útil). Se ficar acima da capacidade (jornada padrão
    + horas extras daquele dia, informadas em `horas_extras` como
    {(dia, agente): horas}), reduz PROPORCIONALMENTE cada evento daquele
    agente naquele dia até a soma bater com a capacidade - preserva a
    proporção entre órgãos/históricos. Se a soma já estiver dentro da
    capacidade, usa o tempo faturável real (nunca infla para cima).

    `df_por_dia`: se você já tem o resultado de `expandir_e_fechar_por_dia`
    (mesmos parâmetros) à mão, passe aqui para não recalculá-lo de novo -
    é a etapa mais pesada do pipeline (evento a evento, dia a dia), então
    evitar rodá-la duas vezes importa bastante em extratos grandes.

    Adiciona ao `df` (nível de linha/evento): 'Dividido entre Dias',
    'Capacidade do Dia (min)', 'Fator de Fechamento', 'Tempo Faturável
    Fechado (min)', 'Tempo Faturável Fechado (hh:mm:ss)'. Para eventos que
    atravessam a meia-noite, 'Tempo Faturável Fechado (min)' é a soma do
    fechamento aplicado em cada dia."""
    df = df.copy()
    df["Dividido entre Dias"] = df["Marco Inicial"].dt.date != df["Marco Final"].dt.date

    exp = df_por_dia if df_por_dia is not None else expandir_e_fechar_por_dia(
        df, jornada_padrao_min=jornada_padrao_min, horas_extras=horas_extras,
        expediente_inicio=expediente_inicio, expediente_fim=expediente_fim,
        apenas_dias_uteis=apenas_dias_uteis,
    )
    if exp.empty:
        df["Capacidade do Dia (min)"] = jornada_padrao_min
        df["Fator de Fechamento"] = 1.0
        df["Tempo Faturável Fechado (min)"] = df["Tempo Faturável (min)"]
    else:
        por_linha = exp.groupby("_idx").agg(
            **{"Capacidade do Dia (min)": ("Capacidade do Dia (min)", "mean")},
            **{"Fator de Fechamento": ("Fator de Fechamento", "mean")},
            **{"Tempo Faturável Fechado (min)": ("Tempo Faturável Fechado no Dia (min)", "sum")},
        )
        df["Capacidade do Dia (min)"] = df.index.map(por_linha["Capacidade do Dia (min)"]).fillna(jornada_padrao_min)
        df["Fator de Fechamento"] = df.index.map(por_linha["Fator de Fechamento"]).fillna(1.0)
        df["Tempo Faturável Fechado (min)"] = df.index.map(por_linha["Tempo Faturável Fechado (min)"])
        df["Tempo Faturável Fechado (min)"] = df["Tempo Faturável Fechado (min)"].fillna(df["Tempo Faturável (min)"])

    df["Tempo Faturável Fechado (min)"] = df["Tempo Faturável Fechado (min)"].round(2)
    df["Tempo Faturável Fechado (hh:mm:ss)"] = df["Tempo Faturável Fechado (min)"].apply(_fmt_hms_min)
    return df


def resumo_fechamento_por_dia(df_por_dia: pd.DataFrame) -> pd.DataFrame:
    """Um resumo por (dia, agente): protocolos únicos, tempo bruto (já
    corretamente recortado por dia), capacidade do dia, tempo fechado e o
    fator aplicado - para auditoria do fechamento junto ao cliente.
    Recebe a tabela expandida de `expandir_e_fechar_por_dia`."""
    if df_por_dia is None or df_por_dia.empty or "Tempo Faturável Fechado no Dia (min)" not in df_por_dia.columns:
        return pd.DataFrame()
    d = df_por_dia.copy()
    d["Operador Tratamento"] = d["Operador Tratamento"].fillna("Não informado")
    # só (dia, agente) com Tempo Faturável no Dia > 0 - não basta o evento
    # estar marcado Faturável, porque um evento multi-dia pode "passar" por
    # um sábado/domingo (ou por fora do expediente) sem gerar nenhum
    # minuto faturável naquele dia especificamente.
    tem_fat = d.groupby(["Dia", "Operador Tratamento"])["Tempo Faturável no Dia (min)"].transform("sum") > 0
    d = d[tem_fat]
    if d.empty:
        return pd.DataFrame()
    g = d.groupby(["Dia", "Operador Tratamento"]).agg(
        **{"Protocolos Únicos": ("Protocolo da Solicitação", "nunique")},
        Eventos=("Histórico", "count"),
        **{"Tempo Bruto (min)": ("Tempo Faturável no Dia (min)", "sum")},
        **{"Capacidade do Dia (min)": ("Capacidade do Dia (min)", "first")},
        **{"Tempo Fechado (min)": ("Tempo Faturável Fechado no Dia (min)", "sum")},
        **{"Fator de Fechamento": ("Fator de Fechamento", "first")},
    ).reset_index()
    return g.sort_values(["Dia", "Tempo Bruto (min)"], ascending=[True, False]).reset_index(drop=True)


def capacidade_real_periodo(df_por_dia: pd.DataFrame) -> float:
    """Soma da Capacidade do Dia (min) de cada combinação (Dia, Agente) que
    teve pelo menos 1 minuto de Tempo Faturável no Dia de verdade.

    NÃO usa o flag de linha 'Faturável' (Sim/Não) para decidir quais dias
    entram na soma - esse flag é herdado do evento original e continua
    'Sim' em TODAS as fatias diárias de um evento longo (ex.: 'Aguardando
    retorno do demandante' aberto por 20 dias vira 20 linhas com
    Faturável='Sim', uma por dia), mesmo em dias-fatia que não geraram
    nenhum minuto faturável (caíram fora do expediente, num fim de semana,
    ou foram cortados pelo limite de evento). Contar por esse flag infla
    MUITO a capacidade em bases com esse tipo de evento - mesmo bug já
    corrigido em `resumo_fechamento_por_dia`/`resumo_mensal_agentes`."""
    if df_por_dia is None or df_por_dia.empty or "Capacidade do Dia (min)" not in df_por_dia.columns:
        return 0.0
    soma = df_por_dia.groupby(["Dia", "Operador Tratamento"])["Tempo Faturável no Dia (min)"].transform("sum")
    dias_ativos = df_por_dia[soma > 0].drop_duplicates(["Dia", "Operador Tratamento"])
    return float(dias_ativos["Capacidade do Dia (min)"].sum())


def _uniao_intervalos(pares):
    """Recebe lista de (inicio, fim) e devolve (minutos cobertos pela união,
    lista de intervalos já mesclados) - usado para medir sobreposição."""
    validos = [(i, f) for i, f in pares if pd.notna(i) and pd.notna(f)]
    if not validos:
        return 0.0, []
    ordenado = sorted(validos, key=lambda x: x[0])
    mesclados = [list(ordenado[0])]
    for ini, fim in ordenado[1:]:
        if ini <= mesclados[-1][1]:
            if fim > mesclados[-1][1]:
                mesclados[-1][1] = fim
        else:
            mesclados.append([ini, fim])
    total_min = sum((f - i).total_seconds() for i, f in mesclados) / 60
    return total_min, mesclados


def tratativas_por_dia(df_por_dia: pd.DataFrame) -> pd.DataFrame:
    """Quantidade de tratativas (evento x dia), protocolos e agentes
    envolvidos, por dia - já com eventos que atravessam a meia-noite
    contando nos dois dias que efetivamente cobrem. Recebe a tabela
    expandida de `expandir_por_dia` (ou `expandir_e_fechar_por_dia`)."""
    if df_por_dia is None or df_por_dia.empty:
        return pd.DataFrame(columns=["Dia", "Tratativas", "Faturáveis", "Protocolos Únicos", "Agentes"])
    d = df_por_dia.copy()
    g = d.groupby("Dia").agg(
        Tratativas=("Histórico", "count"),
        Faturáveis=("Faturável", lambda s: int((s == "Sim").sum())),
        **{"Protocolos Únicos": ("Protocolo da Solicitação", "nunique")},
        Agentes=("Operador Tratamento", lambda s: int(s.dropna().nunique())),
    ).reset_index().sort_values("Dia").reset_index(drop=True)
    return g


_DIAS_SEMANA_PT = {0: "Segunda", 1: "Terça", 2: "Quarta", 3: "Quinta", 4: "Sexta", 5: "Sábado", 6: "Domingo"}


def dias_sem_tratativa(df: pd.DataFrame) -> pd.DataFrame:
    """Lista os dias corridos entre o primeiro e o último Marco Inicial do
    extrato que NÃO têm nenhuma tratativa registrada - para conferir se
    algum dia do período ficou sem atendimento (pode ser fim de semana,
    feriado, ou uma lacuna real nos dados que vale investigar)."""
    datas_validas = df["Marco Inicial"].dropna()
    if datas_validas.empty:
        return pd.DataFrame(columns=["Dia", "Dia da Semana"])
    dia_min, dia_max = datas_validas.min().date(), datas_validas.max().date()
    todos_dias = pd.date_range(dia_min, dia_max, freq="D")
    dias_com_tratativa = set(datas_validas.dt.date.unique())
    faltando = [d for d in todos_dias if d.date() not in dias_com_tratativa]
    out = pd.DataFrame({"Dia": [d.date() for d in faltando]})
    out["Dia da Semana"] = out["Dia"].apply(lambda d: _DIAS_SEMANA_PT[d.weekday()])
    out["Fim de Semana"] = out["Dia"].apply(lambda d: d.weekday() >= 5)
    return out.sort_values("Dia").reset_index(drop=True)


def tendencia_diaria(df_por_dia: pd.DataFrame) -> pd.DataFrame:
    """Evolução dia a dia, para visão de período: tempo real dos históricos
    faturáveis, capacidade total (soma da jornada + horas extras de cada
    agente que atuou naquele dia) e tempo efetivamente faturado (fechado
    pela jornada). Recebe a tabela de `expandir_e_fechar_por_dia`."""
    if df_por_dia is None or df_por_dia.empty:
        return pd.DataFrame(columns=["Dia", "Tempo Real (min)", "Capacidade (min)", "Tempo Faturado (min)"])
    tem_fechamento = "Tempo Faturável Fechado no Dia (min)" in df_por_dia.columns
    linhas = []
    for dia, grupo in df_por_dia.groupby("Dia"):
        linha = {
            "Dia": dia,
            "Tempo Real (min)": round(float(grupo["Tempo Faturável no Dia (min)"].sum()), 2),
        }
        if tem_fechamento:
            capacidade = grupo.drop_duplicates("Operador Tratamento")["Capacidade do Dia (min)"].sum()
            linha["Capacidade (min)"] = round(float(capacidade), 2)
            linha["Tempo Faturado (min)"] = round(float(grupo["Tempo Faturável Fechado no Dia (min)"].sum()), 2)
        linhas.append(linha)
    out = pd.DataFrame(linhas).sort_values("Dia").reset_index(drop=True)
    return out


def agentes_do_dia(df_por_dia: pd.DataFrame, dia, jornada_min: float = JORNADA_PADRAO_MIN) -> pd.DataFrame:
    """Para um dia específico: cada agente que atuou, quantos protocolos
    únicos tratou, o tempo real gasto nos históricos faturáveis (já
    corretamente recortado por dia), a capacidade do dia (jornada + horas
    extras) e o tempo faturado - o menor entre o tempo real faturável e a
    capacidade do dia. Recebe a tabela de `expandir_e_fechar_por_dia`."""
    if df_por_dia is None or df_por_dia.empty:
        return pd.DataFrame()
    d = df_por_dia[df_por_dia["Dia"] == dia].copy()
    if d.empty:
        return pd.DataFrame()
    d["Operador Tratamento"] = d["Operador Tratamento"].fillna("Não informado")

    tem_fechamento = "Tempo Faturável Fechado no Dia (min)" in d.columns

    linhas = []
    for agente, grupo in d.groupby("Operador Tratamento"):
        soma_faturavel = grupo["Tempo Faturável no Dia (min)"].sum()
        if soma_faturavel <= 0:
            continue  # agente sem tempo faturável nesse dia (ex.: só evento não
            # faturável, ou um evento multi-dia que só "passou" pelo fim de
            # semana) - não entra na tela
        soma_gasto = grupo["Minutos no Dia"].sum()
        coberto_min, _ = _uniao_intervalos(list(zip(grupo["Marco Inicial do Dia"], grupo["Marco Final do Dia"])))
        linha = {
            "Operador Tratamento": agente,
            "Protocolos Únicos": int(grupo["Protocolo da Solicitação"].nunique()),
            "Eventos": int(len(grupo)),
            "Tempo Faturável (min)": round(float(soma_faturavel), 2),
            "Tempo Gasto Real (min)": round(float(soma_gasto), 2),
            "Período Coberto (min)": round(float(coberto_min), 2),
            "Sobreposição (min)": round(float(soma_gasto - coberto_min), 2),
            "Acima da Jornada": bool(soma_faturavel > jornada_min),
        }
        if tem_fechamento:
            linha["Capacidade do Dia (min)"] = round(float(grupo["Capacidade do Dia (min)"].iloc[0]), 2)
            linha["Fator de Fechamento"] = round(float(grupo["Fator de Fechamento"].iloc[0]), 4)
            linha["Tempo Faturável Fechado (min)"] = round(float(grupo["Tempo Faturável Fechado no Dia (min)"].sum()), 2)
        linhas.append(linha)
    out = pd.DataFrame(linhas)
    if out.empty:
        return out
    coluna_ordenacao = "Tempo Faturável Fechado (min)" if tem_fechamento else "Tempo Faturável (min)"
    return out.sort_values(coluna_ordenacao, ascending=False).reset_index(drop=True)


def detalhe_agente_dia(df_por_dia: pd.DataFrame, dia, agente: str) -> pd.DataFrame:
    """Lista de protocolos/históricos que um agente tratou em um dia
    específico - o 'o que foi tratado' detalhado, já com os marcos
    recortados no dia (eventos que atravessam a meia-noite aparecem com sua
    parcela em cada dia, sinalizados em 'Dividido entre Dias'). Recebe a
    tabela de `expandir_e_fechar_por_dia`."""
    if df_por_dia is None or df_por_dia.empty:
        return pd.DataFrame()
    d = df_por_dia[df_por_dia["Dia"] == dia].copy()
    d["Operador Tratamento"] = d["Operador Tratamento"].fillna("Não informado")
    sub = d[d["Operador Tratamento"] == agente].sort_values("Marco Inicial do Dia").reset_index(drop=True)
    return sub


def resumo_agente_por_dia(df_por_dia: pd.DataFrame, agente: str) -> pd.DataFrame:
    """Todos os dias em que um agente específico teve atividade: protocolos
    únicos, tempo real dos históricos faturáveis, capacidade do dia (jornada
    + horas extras) e tempo faturado - uma linha por dia, pensada para o
    usuário marcar horas extras de vários dias de um agente numa tela só,
    sem precisar trocar o dia selecionado repetidamente."""
    if df_por_dia is None or df_por_dia.empty:
        return pd.DataFrame()
    d = df_por_dia.copy()
    d["Operador Tratamento"] = d["Operador Tratamento"].fillna("Não informado")
    d = d[d["Operador Tratamento"] == agente]
    if d.empty:
        return pd.DataFrame()
    tem_fechamento = "Tempo Faturável Fechado no Dia (min)" in d.columns

    linhas = []
    for dia, grupo in d.groupby("Dia"):
        linha = {
            "Dia": dia,
            "Protocolos Únicos": int(grupo["Protocolo da Solicitação"].nunique()),
            "Eventos": int(len(grupo)),
            "Tempo Real (min)": round(float(grupo["Tempo Faturável no Dia (min)"].sum()), 2),
        }
        if tem_fechamento:
            linha["Capacidade do Dia (min)"] = round(float(grupo["Capacidade do Dia (min)"].iloc[0]), 2)
            linha["Fator de Fechamento"] = round(float(grupo["Fator de Fechamento"].iloc[0]), 4)
            linha["Tempo Faturável Fechado (min)"] = round(float(grupo["Tempo Faturável Fechado no Dia (min)"].sum()), 2)
        linhas.append(linha)
    out = pd.DataFrame(linhas).sort_values("Dia").reset_index(drop=True)
    return out


def resumo_mensal_agentes(df_por_dia: pd.DataFrame) -> pd.DataFrame:
    """Fechamento do período inteiro (ex.: o mês todo), por agente: dias com
    atividade FATURÁVEL (dias em que só houve histórico não faturável não
    contam), protocolos únicos, tempo real, capacidade e tempo faturado só
    desses dias, e o tempo médio faturado por dia trabalhado - a 'soma do
    mês' que fecha o faturamento de cada agente, sempre dentro da
    capacidade diária já aplicada."""
    if df_por_dia is None or df_por_dia.empty:
        return pd.DataFrame()
    d = df_por_dia.copy()
    d["Operador Tratamento"] = d["Operador Tratamento"].fillna("Não informado")
    tem_fechamento = "Tempo Faturável Fechado no Dia (min)" in d.columns

    linhas = []
    for agente, grupo in d.groupby("Operador Tratamento"):
        # dias com Tempo Faturável no Dia > 0 - não basta o evento estar
        # marcado Faturável, porque um evento multi-dia pode só "passar"
        # por um dia (fim de semana, ou fora do expediente) sem gerar
        # nenhum minuto faturável ali especificamente
        soma_por_dia = grupo.groupby("Dia")["Tempo Faturável no Dia (min)"].sum()
        dias_fat = soma_por_dia[soma_por_dia > 0].index
        if len(dias_fat) == 0:
            continue  # agente sem nenhum dia com tempo faturável no período - não entra na tela
        n_dias_fat = len(dias_fat)
        grupo_dias_fat = grupo[grupo["Dia"].isin(dias_fat)]
        capacidade_total = grupo_dias_fat.drop_duplicates(["Dia", "Operador Tratamento"])["Capacidade do Dia (min)"].sum() \
            if "Capacidade do Dia (min)" in grupo.columns else None
        tempo_faturado = round(float(grupo_dias_fat["Tempo Faturável Fechado no Dia (min)"].sum()), 2) if tem_fechamento else None
        linha = {
            "Operador Tratamento": agente,
            "Dias com Atividade": n_dias_fat,
            "Protocolos Únicos": int(grupo["Protocolo da Solicitação"].nunique()),
            "Tempo Real (min)": round(float(grupo_dias_fat["Tempo Faturável no Dia (min)"].sum()), 2),
        }
        if tem_fechamento:
            linha["Capacidade do Período (min)"] = round(float(capacidade_total), 2)
            linha["Tempo Faturado (min)"] = tempo_faturado
            linha["Tempo Médio Faturado por Dia (min)"] = round(tempo_faturado / n_dias_fat, 2) if n_dias_fat > 0 else 0.0
        linhas.append(linha)
    out = pd.DataFrame(linhas)
    if out.empty:
        return out
    coluna_ordenacao = "Tempo Faturado (min)" if tem_fechamento else "Tempo Real (min)"
    return out.sort_values(coluna_ordenacao, ascending=False).reset_index(drop=True)


def rastreabilidade_protocolo(df: pd.DataFrame, protocolo) -> pd.DataFrame:
    """Linha do tempo completa de um protocolo: quem tratou, qual canal,
    qual serviço, em qual histórico, quando e quanto tempo levou."""
    sub = df[df["Protocolo da Solicitação"] == protocolo].copy()
    if sub.empty:
        return sub
    sub = sub.sort_values("Marco Inicial").reset_index(drop=True)
    sub.insert(0, "Ordem", range(1, len(sub) + 1))
    return sub


def consolidado_faturamento(df: pd.DataFrame, coluna: str = "Tempo Faturável Fechado (min)") -> pd.DataFrame:
    """A tabela objetiva para fechar a fatura: uma linha por Órgão + Histórico
    + Protocolo, com o tempo já fechado pela jornada (soma dos dias). Sem
    detalhe evento a evento - é o consolidado para conferência e fechamento."""
    fat = df[df["Faturável"] == "Sim"]
    if fat.empty:
        return pd.DataFrame(columns=["Sigla do Órgão", "Histórico", "Protocolo da Solicitação", "Eventos", coluna])
    g = fat.groupby(["Sigla do Órgão", "Histórico", "Protocolo da Solicitação"]).agg(
        Eventos=(coluna, "count"),
        **{coluna: (coluna, "sum")},
    ).reset_index()
    g[coluna] = g[coluna].round(2)
    g = g.sort_values(
        ["Sigla do Órgão", "Histórico", coluna], ascending=[True, True, False]
    ).reset_index(drop=True)
    return g


# ---------------------------------------------------------------------------
# Resumo Executivo - visão de uma página, em linguagem simples, para quem
# não vai abrir o extrato detalhado nem acompanhar o passo a passo técnico.
# ---------------------------------------------------------------------------
def resumo_executivo(df: pd.DataFrame, df_por_dia: Optional[pd.DataFrame] = None) -> dict:
    """Monta um resumo em linguagem simples: período coberto, quanto foi
    faturado, quantos agentes/protocolos/órgãos, quantos dias tiveram algum
    agente acima da jornada (e por isso o faturamento foi reduzido), e os
    órgãos/históricos que mais pesaram. Usado na aba Excel 'Resumo
    Executivo', na aba inicial do app e no PDF de uma página."""
    tem_fechamento = "Tempo Faturável Fechado (min)" in df.columns
    coluna = "Tempo Faturável Fechado (min)" if tem_fechamento else "Tempo Faturável (min)"

    datas_validas = df["Marco Inicial"].dropna()
    periodo_ini = datas_validas.min() if not datas_validas.empty else None
    periodo_fim = datas_validas.max() if not datas_validas.empty else None

    total_faturado_min = float(df.get(coluna, pd.Series(dtype=float)).sum())
    total_bruto_min = float(df["Tempo Faturável (min)"].sum())

    fat = df[df["Faturável"] == "Sim"]
    n_agentes = len(agentes_faturaveis(df))
    # conta só protocolos/órgãos com pelo menos um evento faturável - bate
    # com o Consolidado (que também só lista protocolos com Faturável=Sim).
    # Contar todo protocolo do extrato, faturável ou não, dava um número
    # maior aqui do que no Consolidado, mesmo com o mesmo Tempo Faturado.
    n_protocolos = int(fat["Protocolo da Solicitação"].nunique())
    n_orgaos = int(fat["Sigla do Órgão"].dropna().nunique())

    dias_com_estouro = 0
    agentes_dia_estourado = 0
    if df_por_dia is not None and not df_por_dia.empty and "Fator de Fechamento" in df_por_dia.columns:
        pares = df_por_dia.drop_duplicates(["Dia", "Operador Tratamento"])[
            ["Dia", "Operador Tratamento", "Fator de Fechamento"]
        ]
        estourados = pares[pares["Fator de Fechamento"] < 0.999]
        dias_com_estouro = int(estourados["Dia"].nunique())
        agentes_dia_estourado = int(len(estourados))

    top_orgaos = faturamento_por_orgao(df, coluna=coluna).head(5)
    top_historicos = faturamento_por_historico(df, coluna=coluna).head(5)
    top_historicos = top_historicos.copy()
    top_historicos["Histórico"] = top_historicos["Histórico"].apply(formatar_nome)

    resumo = {
        "periodo_ini": periodo_ini,
        "periodo_fim": periodo_fim,
        "coluna": coluna,
        "total_faturado_min": total_faturado_min,
        "total_bruto_min": total_bruto_min,
        "reduzido": total_bruto_min > total_faturado_min + 0.01,
        "n_protocolos": n_protocolos,
        "n_agentes": n_agentes,
        "n_orgaos": n_orgaos,
        "dias_com_estouro": dias_com_estouro,
        "agentes_dia_estourado": agentes_dia_estourado,
        "top_orgaos": top_orgaos,
        "top_historicos": top_historicos,
        "tem_fechamento": tem_fechamento,
    }

    partes = []
    if periodo_ini is not None and periodo_fim is not None:
        partes.append(
            f"Entre {periodo_ini.strftime('%d/%m/%Y')} e {periodo_fim.strftime('%d/%m/%Y')}, foram "
            f"tratados {formatar_numero(n_protocolos)} protocolos únicos, por "
            f"{formatar_numero(n_agentes)} agentes, em {formatar_numero(n_orgaos)} órgãos."
        )
    partes.append(
        f"O tempo faturável total, já considerando a jornada de cada agente, foi de "
        f"{formatar_hms(total_faturado_min)}."
    )
    if resumo["reduzido"]:
        partes.append(
            f"Sem o ajuste pela jornada, o tempo somado seria {formatar_hms(total_bruto_min)} - a "
            f"diferença foi reduzida porque, em {formatar_numero(dias_com_estouro)} dia(s), pelo menos "
            "um agente registrou mais tempo em status faturáveis do que sua jornada disponível "
            "(jornada padrão + horas extras) permitia. Nesses casos, o sistema NUNCA fatura acima da "
            "capacidade real do agente."
        )
    else:
        partes.append(
            "Em nenhum dia o tempo faturável somado passou da capacidade (jornada + horas extras) "
            "dos agentes."
        )
    resumo["texto"] = " ".join(partes)
    return resumo


def gerar_resumo_pdf(
    df: pd.DataFrame,
    df_por_dia: Optional[pd.DataFrame] = None,
    jornada_padrao_min: Optional[float] = None,
    expediente_inicio: Optional[dt_time] = EXPEDIENTE_INICIO_PADRAO,
    expediente_fim: Optional[dt_time] = EXPEDIENTE_FIM_PADRAO,
    apenas_dias_uteis: bool = APENAS_DIAS_UTEIS_PADRAO,
) -> bytes:
    """Gera um PDF de uma página com o resumo executivo - pronto para
    imprimir ou anexar num e-mail para quem não vai abrir o Excel/app."""
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
    from reportlab.lib.units import cm
    from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

    r = resumo_executivo(df, df_por_dia)
    coluna_valor = r["coluna"]

    buf = io.BytesIO()
    doc = SimpleDocTemplate(
        buf, pagesize=A4,
        leftMargin=2 * cm, rightMargin=2 * cm, topMargin=1.5 * cm, bottomMargin=1.5 * cm,
    )
    styles = getSampleStyleSheet()
    titulo = ParagraphStyle("TituloRel", parent=styles["Title"], textColor=colors.HexColor("#1F4E78"), fontSize=18)
    subtitulo = ParagraphStyle(
        "SubtituloRel", parent=styles["Normal"], textColor=colors.HexColor("#666666"), fontSize=9, spaceAfter=14,
    )
    secao = ParagraphStyle(
        "SecaoRel", parent=styles["Heading2"], textColor=colors.HexColor("#1F4E78"), fontSize=12,
        spaceBefore=16, spaceAfter=6,
    )
    corpo = ParagraphStyle("CorpoRel", parent=styles["Normal"], fontSize=10, leading=15)

    elementos = [
        Paragraph("Resumo de Faturamento", titulo),
        Paragraph(f"Gerado em {datetime.now().strftime('%d/%m/%Y %H:%M')}", subtitulo),
        Paragraph(r["texto"], corpo),
        Spacer(1, 14),
    ]

    kpi_data = [
        ["Protocolos Únicos", "Agentes", "Órgãos", "Tempo Faturado"],
        [
            formatar_numero(r["n_protocolos"]), formatar_numero(r["n_agentes"]),
            formatar_numero(r["n_orgaos"]), formatar_hms(r["total_faturado_min"]),
        ],
    ]
    kpi_table = Table(kpi_data, colWidths=[4.2 * cm] * 4)
    kpi_table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1F4E78")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTSIZE", (0, 0), (-1, -1), 10),
        ("FONTNAME", (0, 1), (-1, 1), "Helvetica-Bold"),
        ("ALIGN", (0, 0), (-1, -1), "CENTER"),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#CCCCCC")),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 8),
        ("TOPPADDING", (0, 0), (-1, -1), 8),
    ]))
    elementos.append(kpi_table)

    def _tabela_top(titulo_secao, coluna_nome, dados):
        elems = [Paragraph(titulo_secao, secao)]
        linhas = [[coluna_nome, "Protocolos Únicos", "Tempo Faturado"]]
        for _, row in dados.iterrows():
            linhas.append([
                str(row[coluna_nome]), formatar_numero(row["Protocolos Únicos"]),
                formatar_hms(row[coluna_valor]),
            ])
        tab = Table(linhas, colWidths=[8 * cm, 4.5 * cm, 4.5 * cm])
        tab.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#DDEBF7")),
            ("FONTSIZE", (0, 0), (-1, -1), 9),
            ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#CCCCCC")),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
            ("TOPPADDING", (0, 0), (-1, -1), 5),
        ]))
        elems.append(tab)
        return elems

    if not r["top_orgaos"].empty:
        elementos += _tabela_top("Onde o tempo foi faturado - por órgão", "Sigla do Órgão", r["top_orgaos"])
    if not r["top_historicos"].empty:
        elementos += _tabela_top("Onde o tempo foi faturado - por histórico", "Histórico", r["top_historicos"])

    elementos.append(Spacer(1, 6))
    elementos.append(Paragraph("Como o faturamento é calculado", secao))
    jp = jornada_padrao_min if jornada_padrao_min else JORNADA_PADRAO_MIN
    jp_h, jp_m = divmod(int(round(jp)), 60)
    exp_txt = (
        f"das {expediente_inicio.strftime('%H:%M')} às {expediente_fim.strftime('%H:%M')}"
        if expediente_inicio and expediente_fim else "sem restrição de horário"
    )
    dias_uteis_txt = " em dias úteis (sábado e domingo nunca contam)" if apenas_dias_uteis else ""
    metodologia = (
        f"O tempo faturável é medido a partir do histórico real da demanda, contando só a parte "
        f"registrada dentro do expediente ({exp_txt}){dias_uteis_txt}. Todo dia, o total de cada agente "
        f"é comparado com sua jornada disponível ({jp_h}h{jp_m:02d}min padrão + horas extras informadas); "
        "se passar da capacidade, o sistema reduz proporcionalmente todos os eventos daquele dia - nunca "
        "fatura mais do que o agente efetivamente pôde trabalhar."
    )
    elementos.append(Paragraph(metodologia, corpo))

    doc.build(elementos)
    buf.seek(0)
    return buf.getvalue()


def gerar_resumo_html(
    df: pd.DataFrame,
    df_por_dia: Optional[pd.DataFrame] = None,
    jornada_padrao_min: Optional[float] = None,
    expediente_inicio: Optional[dt_time] = EXPEDIENTE_INICIO_PADRAO,
    expediente_fim: Optional[dt_time] = EXPEDIENTE_FIM_PADRAO,
    apenas_dias_uteis: bool = APENAS_DIAS_UTEIS_PADRAO,
) -> str:
    """Gera o mesmo Resumo Executivo do PDF, mas como uma página HTML
    autocontida (CSS inline, sem dependências externas) - pronta para
    encaminhar por e-mail/chat ou abrir em qualquer navegador."""
    import html as _html

    r = resumo_executivo(df, df_por_dia)
    coluna_valor = r["coluna"]

    def esc(s):
        return _html.escape(str(s))

    def linhas_tabela(dados, coluna_nome):
        linhas = ""
        for _, row in dados.iterrows():
            linhas += (
                f"<tr><td>{esc(row[coluna_nome])}</td>"
                f"<td class='num'>{esc(formatar_numero(row['Protocolos Únicos']))}</td>"
                f"<td class='num'>{esc(formatar_hms(row[coluna_valor]))}</td></tr>"
            )
        return linhas

    tabela_orgaos_html = ""
    if not r["top_orgaos"].empty:
        tabela_orgaos_html = f"""
        <h2>Onde o tempo foi faturado - por órgão</h2>
        <table>
          <thead><tr><th>Sigla do Órgão</th><th class='num'>Protocolos Únicos</th><th class='num'>Tempo Faturado</th></tr></thead>
          <tbody>{linhas_tabela(r["top_orgaos"], "Sigla do Órgão")}</tbody>
        </table>"""

    tabela_historicos_html = ""
    if not r["top_historicos"].empty:
        tabela_historicos_html = f"""
        <h2>Onde o tempo foi faturado - por histórico</h2>
        <table>
          <thead><tr><th>Histórico</th><th class='num'>Protocolos Únicos</th><th class='num'>Tempo Faturado</th></tr></thead>
          <tbody>{linhas_tabela(r["top_historicos"], "Histórico")}</tbody>
        </table>"""

    if r["reduzido"]:
        aviso_html = f"""<div class="aviso">⚠️ Sem o ajuste pela jornada, o tempo somado seria
        {esc(formatar_hms(r["total_bruto_min"]))} - a diferença foi reduzida porque, em
        {esc(formatar_numero(r["dias_com_estouro"]))} dia(s), pelo menos um agente registrou mais tempo em
        status faturáveis do que sua jornada disponível permitia. Nesses casos, o sistema NUNCA fatura
        acima da capacidade real do agente.</div>"""
    else:
        aviso_html = """<div class="ok">✅ Em nenhum dia o tempo faturável somado passou da capacidade
        (jornada + horas extras) dos agentes.</div>"""

    jp = jornada_padrao_min if jornada_padrao_min else JORNADA_PADRAO_MIN
    jp_h, jp_m = divmod(int(round(jp)), 60)
    exp_txt = (
        f"das {expediente_inicio.strftime('%H:%M')} às {expediente_fim.strftime('%H:%M')}"
        if expediente_inicio and expediente_fim else "sem restrição de horário"
    )
    dias_uteis_txt = " em dias úteis (sábado e domingo nunca contam)" if apenas_dias_uteis else ""
    metodologia = (
        f"O tempo faturável é medido a partir do histórico real da demanda, contando só a parte "
        f"registrada dentro do expediente ({exp_txt}){dias_uteis_txt}. Todo dia, o total de cada agente "
        f"é comparado com sua jornada disponível ({jp_h}h{jp_m:02d}min padrão + horas extras informadas); "
        "se passar da capacidade, o sistema reduz proporcionalmente todos os eventos daquele dia - nunca "
        "fatura mais do que o agente efetivamente pôde trabalhar."
    )

    html = f"""<!DOCTYPE html>
<html lang="pt-BR">
<head>
<meta charset="UTF-8">
<title>Resumo de Faturamento</title>
<style>
  body {{ font-family: -apple-system, Segoe UI, Arial, sans-serif; color: #222; max-width: 860px;
          margin: 32px auto; padding: 0 16px; line-height: 1.5; }}
  h1 {{ color: #1F4E78; margin-bottom: 2px; }}
  .subtitulo {{ color: #666; font-size: 13px; margin-bottom: 20px; }}
  .texto {{ font-size: 15px; margin-bottom: 20px; }}
  .kpis {{ display: flex; gap: 12px; margin-bottom: 20px; flex-wrap: wrap; }}
  .kpi {{ background: #1F4E78; color: #fff; border-radius: 8px; padding: 14px 18px; flex: 1; min-width: 140px; }}
  .kpi .label {{ font-size: 12px; opacity: .85; }}
  .kpi .valor {{ font-size: 22px; font-weight: 700; margin-top: 4px; }}
  .aviso {{ background: #FFF3CD; border: 1px solid #FFE69C; border-radius: 6px; padding: 12px 14px;
            font-size: 13px; margin-bottom: 20px; }}
  .ok {{ background: #D1E7DD; border: 1px solid #A3CFBB; border-radius: 6px; padding: 12px 14px;
         font-size: 13px; margin-bottom: 20px; }}
  h2 {{ color: #1F4E78; font-size: 16px; margin-top: 28px; margin-bottom: 8px; }}
  table {{ width: 100%; border-collapse: collapse; font-size: 13px; }}
  th, td {{ border: 1px solid #CCC; padding: 6px 10px; text-align: left; }}
  th {{ background: #DDEBF7; }}
  td.num, th.num {{ text-align: right; }}
  .metodologia {{ font-size: 13px; color: #333; margin-top: 8px; }}
  .rodape {{ font-size: 11px; color: #999; margin-top: 32px; }}
</style>
</head>
<body>
  <h1>Resumo de Faturamento</h1>
  <div class="subtitulo">Gerado em {esc(datetime.now().strftime('%d/%m/%Y %H:%M'))}</div>
  <div class="texto">{esc(r["texto"])}</div>

  <div class="kpis">
    <div class="kpi"><div class="label">Protocolos Únicos</div><div class="valor">{esc(formatar_numero(r["n_protocolos"]))}</div></div>
    <div class="kpi"><div class="label">Agentes</div><div class="valor">{esc(formatar_numero(r["n_agentes"]))}</div></div>
    <div class="kpi"><div class="label">Órgãos</div><div class="valor">{esc(formatar_numero(r["n_orgaos"]))}</div></div>
    <div class="kpi"><div class="label">Tempo Faturado</div><div class="valor">{esc(formatar_hms(r["total_faturado_min"]))}</div></div>
  </div>

  {aviso_html}
  {tabela_orgaos_html}
  {tabela_historicos_html}

  <h2>Como o faturamento é calculado</h2>
  <div class="metodologia">{esc(metodologia)}</div>

  <div class="rodape">Relatório gerado automaticamente.</div>
</body>
</html>"""
    return html


# ---------------------------------------------------------------------------
# ETAPA 3 - montar o workbook Excel (write-only, rápido para arquivos grandes)
# ---------------------------------------------------------------------------
def montar_workbook(
    df: pd.DataFrame,
    limites: Optional[dict] = None,
    progresso=None,
    jornada_padrao_min: Optional[float] = None,
    horas_extras: Optional[dict] = None,
    historicos_faturaveis: Optional[list] = None,
    expediente_inicio: Optional[dt_time] = EXPEDIENTE_INICIO_PADRAO,
    expediente_fim: Optional[dt_time] = EXPEDIENTE_FIM_PADRAO,
    apenas_dias_uteis: bool = APENAS_DIAS_UTEIS_PADRAO,
) -> bytes:
    """Monta o relatório e retorna os bytes do .xlsx (pronto para salvar ou
    oferecer como download). `limites`, se informado, pré-preenche a aba de
    Parâmetros com os valores escolhidos (ex.: no app web). Se `df` já tiver
    passado por `fechar_faturamento_por_jornada` (colunas 'Tempo Faturável
    Fechado (min)' presentes), o extrato ganha essas colunas extras e uma
    aba de auditoria 'Fechamento por Agente-Dia'. `progresso`, se informado,
    é uma função callback(fração_0_a_1, mensagem)."""
    limites = limites or {}
    historicos_faturaveis = historicos_faturaveis if historicos_faturaveis is not None else HISTORICOS_FATURAVEIS
    tem_fechamento = "Tempo Faturável Fechado (min)" in df.columns
    df_por_dia = None
    if tem_fechamento:
        df_por_dia = expandir_e_fechar_por_dia(
            df,
            jornada_padrao_min=jornada_padrao_min if jornada_padrao_min else JORNADA_PADRAO_MIN,
            horas_extras=horas_extras,
            expediente_inicio=expediente_inicio,
            expediente_fim=expediente_fim,
            apenas_dias_uteis=apenas_dias_uteis,
        )

    def _progresso(frac, msg):
        if progresso:
            progresso(frac, msg)

    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(name=FONT_NAME, bold=True, color="FFFFFF", size=10)
    base_font = Font(name=FONT_NAME, size=10)
    yellow_fill = PatternFill("solid", fgColor="FFFF00")
    blue_font = Font(name=FONT_NAME, size=10, color="0000FF")

    wb = Workbook(write_only=True)
    wb.calculation.fullCalcOnLoad = True
    for style in wb._named_styles:
        if style.name == "Normal":
            style.font = base_font

    def header_cell(ws, text):
        c = WriteOnlyCell(ws, value=text)
        c.font = header_font
        c.fill = header_fill
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        return c

    def date_cell(ws, value, fmt):
        c = WriteOnlyCell(ws, value=value)
        c.number_format = fmt
        return c

    # --- Resumo Executivo (primeira aba - visão de uma página) --------------
    _progresso(0.02, "Montando aba Resumo Executivo...")
    wsr = wb.create_sheet("Resumo Executivo")
    wsr.column_dimensions["A"].width = 34
    wsr.column_dimensions["B"].width = 34
    wsr.column_dimensions["C"].width = 34
    wsr.sheet_view.showGridLines = False
    r_exec = resumo_executivo(df, df_por_dia)
    titulo_font = Font(name=FONT_NAME, size=16, bold=True, color="1F4E78")
    corpo_font = Font(name=FONT_NAME, size=10)
    corpo_wrap = Alignment(wrap_text=True, vertical="top")
    kpi_label_font = Font(name=FONT_NAME, size=9, color="666666")
    kpi_valor_font = Font(name=FONT_NAME, size=16, bold=True, color="1F4E78")
    kpi_fill = PatternFill("solid", fgColor="EAF1F8")

    tcell = WriteOnlyCell(wsr, value="Resumo de Faturamento")
    tcell.font = titulo_font
    wsr.append([tcell])
    wsr.row_dimensions[1].height = 26

    sub = WriteOnlyCell(wsr, value=f"Gerado em {datetime.now().strftime('%d/%m/%Y %H:%M')}")
    sub.font = Font(name=FONT_NAME, size=9, italic=True, color="808080")
    wsr.append([sub])
    wsr.append([])

    txt = WriteOnlyCell(wsr, value=r_exec["texto"])
    txt.font = corpo_font
    txt.alignment = corpo_wrap
    wsr.append([txt])
    wsr.row_dimensions[4].height = 70
    wsr.append([])

    kpis = [
        ("Protocolos Únicos", formatar_numero(r_exec["n_protocolos"])),
        ("Agentes", formatar_numero(r_exec["n_agentes"])),
        ("Órgãos", formatar_numero(r_exec["n_orgaos"])),
        ("Tempo Faturado", formatar_hms(r_exec["total_faturado_min"])),
    ]
    linha_labels = []
    linha_valores = []
    for label, valor in kpis:
        lc = WriteOnlyCell(wsr, value=label)
        lc.font = kpi_label_font
        lc.fill = kpi_fill
        lc.alignment = Alignment(horizontal="center")
        linha_labels.append(lc)
        vc = WriteOnlyCell(wsr, value=valor)
        vc.font = kpi_valor_font
        vc.fill = kpi_fill
        vc.alignment = Alignment(horizontal="center")
        linha_valores.append(vc)
    # como só há 3 colunas de largura definida, escreve em duas linhas de 2 KPIs
    wsr.append(linha_labels[:2])
    wsr.append(linha_valores[:2])
    wsr.append([])
    wsr.append(linha_labels[2:])
    wsr.append(linha_valores[2:])
    wsr.append([])

    if not r_exec["top_orgaos"].empty:
        sec = WriteOnlyCell(wsr, value="Onde o tempo foi faturado - por órgão")
        sec.font = Font(name=FONT_NAME, size=12, bold=True, color="1F4E78")
        wsr.append([sec])
        wsr.append([header_cell(wsr, "Sigla do Órgão"), header_cell(wsr, "Protocolos Únicos"), header_cell(wsr, "Tempo Faturado")])
        for _, row in r_exec["top_orgaos"].iterrows():
            wsr.append([row["Sigla do Órgão"], int(row["Protocolos Únicos"]), formatar_hms(row[r_exec["coluna"]])])
        wsr.append([])

    if not r_exec["top_historicos"].empty:
        sec2 = WriteOnlyCell(wsr, value="Onde o tempo foi faturado - por histórico")
        sec2.font = Font(name=FONT_NAME, size=12, bold=True, color="1F4E78")
        wsr.append([sec2])
        wsr.append([header_cell(wsr, "Histórico"), header_cell(wsr, "Protocolos Únicos"), header_cell(wsr, "Tempo Faturado")])
        for _, row in r_exec["top_historicos"].iterrows():
            wsr.append([row["Histórico"], int(row["Protocolos Únicos"]), formatar_hms(row[r_exec["coluna"]])])
        wsr.append([])

    nota = WriteOnlyCell(wsr, value=(
        "Veja a aba 'Consolidado' para fechar a fatura (Órgão + Histórico + Protocolo + tempo "
        "faturado), 'Leia-me' para a explicação completa da metodologia, 'Extrato Detalhado' para "
        "o detalhe evento a evento, e 'Fechamento por Agente-Dia' / 'Faturamento Órgão x Histórico' "
        "para a auditoria do fechamento por jornada."
    ))
    nota.font = Font(name=FONT_NAME, size=9, italic=True, color="808080")
    nota.alignment = corpo_wrap
    wsr.append([nota])

    # --- Consolidado (a tabela objetiva para fechar a fatura) ---------------
    if tem_fechamento:
        _progresso(0.07, "Montando aba Consolidado...")
        wsc = wb.create_sheet("Consolidado")
        wsc.freeze_panes = "A2"
        widthsc = [14, 45, 16, 10, 18, 20]
        headersc = [
            "Sigla do Órgão", "Histórico", "Protocolo da Solicitação", "Eventos",
            "Tempo Faturável Fechado (min)", "Tempo Faturável Fechado (hh:mm:ss)",
        ]
        for c, w in enumerate(widthsc, start=1):
            wsc.column_dimensions[get_column_letter(c)].width = w
        wsc.append([header_cell(wsc, h) for h in headersc])
        wsc.row_dimensions[1].height = 30

        consolidado = consolidado_faturamento(df, coluna="Tempo Faturável Fechado (min)")
        for _, r in consolidado.iterrows():
            wsc.append([
                r["Sigla do Órgão"], r["Histórico"], r["Protocolo da Solicitação"], int(r["Eventos"]),
                round(float(r["Tempo Faturável Fechado (min)"]), 2),
                _fmt_hms_min(r["Tempo Faturável Fechado (min)"]),
            ])
        wsc.auto_filter.ref = f"A1:{get_column_letter(len(headersc))}{len(consolidado) + 1}"

    # --- Leia-me -----------------------------------------------------------
    _progresso(0.08, "Montando aba Leia-me...")
    ws3 = wb.create_sheet("Leia-me")
    ws3.column_dimensions["A"].width = 110
    ws3.sheet_view.showGridLines = False
    title_font = Font(name=FONT_NAME, size=13, bold=True, color="1F4E78")
    sec_font = Font(name=FONT_NAME, size=11, bold=True, color="1F4E78")
    body_wrap = Alignment(wrap_text=True, vertical="top")

    n_protocolos = df["Protocolo da Solicitação"].nunique()
    mc = df.groupby("Protocolo da Solicitação")["Canal de Atendimento"].nunique()
    mo = df.groupby("Protocolo da Solicitação")["Sigla do Órgão"].nunique()

    lines = [
        ("Extrato para Faturamento - Notas Metodológicas", title_font, 22),
        ("", base_font, 6),
        ("1. Marco Inicial / Marco Final / Tempo Gasto", sec_font, 16),
        ("Marco Inicial = data/hora de 'Data de Atualização Completa' do próprio histórico. "
         "Marco Final = data/hora do próximo histórico do mesmo protocolo, menos 1 segundo. "
         "Tempo Gasto = duração real até o próximo evento. Último histórico do protocolo: "
         "Marco Final = Marco Inicial e Tempo Gasto = 0.", base_font, 44),
        ("", base_font, 6),
        ("2. Histórico Faturável", sec_font, 16),
        ("Faturável = 'Sim' apenas para: " + ", ".join(historicos_faturaveis) + ".", base_font, 44),
        ("", base_font, 6),
        ("3. Limite (cap) de tempo por histórico", sec_font, 16),
        ("Edite as células amarelas da aba 'Parâmetros (Avaliar)' para limitar, em minutos, o "
         "tempo faturável de cada histórico. Em branco = sem limite (usa o tempo real). O "
         "extrato recalcula automaticamente.", base_font, 44),
        ("", base_font, 6),
        ("4. Achados sobre multicanal e multiunidade nesta base", sec_font, 16),
        (f"{len(df):,} linhas / {n_protocolos:,} protocolos. Protocolos com mais de um canal de "
         f"atendimento: {int((mc > 1).sum())}. Protocolos com mais de um órgão: "
         f"{int((mo > 1).sum())}.", base_font, 32),
        ("", base_font, 6),
        ("5. Próximos passos", sec_font, 16),
        ("Faturamento cumulativo por níveis (N1 = Analista, N2 = Especialista, N3 = retorno do "
         "órgão/setor) e faturamento mínimo/máximo do protocolo cumulativo dependem de definir "
         "com o cliente o mapeamento histórico -> nível.", base_font, 32),
    ]
    if tem_fechamento:
        jp = jornada_padrao_min if jornada_padrao_min else JORNADA_PADRAO_MIN
        jp_h, jp_m = divmod(int(round(jp)), 60)
        exp_txt = (
            f"das {expediente_inicio.strftime('%H:%M')} às {expediente_fim.strftime('%H:%M')}"
            if expediente_inicio and expediente_fim else "sem restrição de horário"
        )
        dias_uteis_txt = " Sábado e domingo nunca contam, mesmo que uma tratativa fique aberta atravessando o fim de semana." if apenas_dias_uteis else ""
        lines += [
            ("", base_font, 6),
            ("6. Fechamento por jornada (Tempo Faturável Fechado)", sec_font, 16),
            (f"Só conta como faturável a parte de cada tratativa registrada dentro do expediente "
             f"({exp_txt}) - ação registrada fora desse horário não é faturada, mesmo que o Tempo "
             f"Gasto real seja maior.{dias_uteis_txt} Dentro do expediente, o Tempo Faturável de cada agente é somado "
             f"por dia. Se ultrapassar a capacidade dele naquele dia (jornada padrão de {jp_h}h{jp_m:02d}min "
             "+ horas extras informadas), TODOS os eventos daquele agente naquele dia são reduzidos "
             "proporcionalmente até a soma bater com a capacidade - preservando a proporção entre "
             "órgãos e históricos. Se a soma já estiver dentro da capacidade, o valor não muda. Uma "
             "tratativa que começa em um dia e só termina no dia seguinte (ex.: 23h50 às 00h10) é "
             "dividida entre os dois dias, proporcionalmente ao tempo real de cada lado - veja a "
             "coluna 'Dividido entre Dias'. Veja a aba 'Fechamento por Agente-Dia' para o detalhe de "
             "cada dia/agente (capacidade, tempo bruto, fator aplicado) e a aba 'Faturamento Órgão x "
             "Histórico' para o resumo já fechado pela jornada.", base_font, 90),
        ]
    for idx, (text, font, height) in enumerate(lines, start=1):
        c = WriteOnlyCell(ws3, value=text)
        c.font = font
        c.alignment = body_wrap
        ws3.append([c])
        ws3.row_dimensions[idx].height = height

    # --- Extrato Detalhado ---------------------------------------------------
    _progresso(0.1, "Montando aba Extrato Detalhado...")
    ws = wb.create_sheet("Extrato Detalhado")
    ws.freeze_panes = "A2"

    widths = [16, 45, 12, 15, 26, 32, 10, 14, 18, 18, 15, 16, 14, 12, 16, 18]
    headers = [
        "Protocolo da Solicitação", "Serviço", "Sigla do Órgão", "Canal de Atendimento",
        "Operador Tratamento", "Histórico", "Faturável", "Data de Abertura",
        "Marco Inicial", "Marco Final", "Tempo Gasto (min)", "Tempo Gasto (hh:mm:ss)",
        "Data de Finalização", "Limite (min)", "Tempo Faturável (min)", "Tempo Faturável (hh:mm:ss)",
    ]
    cols = [
        "Protocolo da Solicitação", "Serviço", "Sigla do Órgão", "Canal de Atendimento",
        "Operador Tratamento", "Histórico", "Faturável", "Data de Abertura",
        "Marco Inicial", "Marco Final", "Tempo Gasto (min)", "Tempo Gasto (hh:mm:ss)",
        "Data de Finalização",
    ]
    if tem_fechamento:
        widths += [14, 16, 18, 12, 20, 22]
        headers += [
            "Dividido entre Dias", "Capacidade do Dia (min)", "Fator de Fechamento",
            "Tempo Faturável Fechado (min)", "Tempo Faturável Fechado (hh:mm:ss)",
        ]
        cols += ["Dividido entre Dias", "Capacidade do Dia (min)", "Fator de Fechamento",
                 "Tempo Faturável Fechado (min)", "Tempo Faturável Fechado (hh:mm:ss)"]

    for c, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(c)].width = w
    ws.append([header_cell(ws, h) for h in headers])
    ws.row_dimensions[1].height = 30

    data = df[cols].values.tolist()
    n = len(data)
    param_last_row = len(historicos_faturaveis) + 1

    t0 = time.time()
    for i, rec in enumerate(data, start=2):
        base = list(rec[:13])
        (protocolo, servico, orgao, canal, operador, historico, faturavel,
         abertura, marco_ini, marco_fim, tempo_min, tempo_hms, finalizacao) = base
        row = [
            protocolo, servico, orgao, canal, operador, historico, faturavel,
            date_cell(ws, abertura, "dd/mm/yyyy"),
            date_cell(ws, marco_ini, "dd/mm/yyyy hh:mm:ss"),
            date_cell(ws, marco_fim, "dd/mm/yyyy hh:mm:ss"),
            tempo_min,
            tempo_hms,
            date_cell(ws, finalizacao, "dd/mm/yyyy") if pd.notna(finalizacao) else None,
            f"=IFERROR(INDEX('{PARAM_SHEET_NAME}'!$B$2:$B${param_last_row},MATCH(F{i},'{PARAM_SHEET_NAME}'!$A$2:$A${param_last_row},0)),\"\")",
            f'=IF(G{i}="Sim",IF(OR(N{i}="",N{i}=0),K{i},MIN(K{i},N{i})),0)',
            f'=TEXT(ROUND(O{i}*60,0)/86400,"[h]:mm:ss")',
        ]
        if tem_fechamento:
            dividido, capacidade, fator, tempo_fechado, tempo_fechado_hms = rec[13:18]
            row += ["Sim" if dividido else "Não", capacidade, fator, tempo_fechado, tempo_fechado_hms]
        ws.append(row)
        if i % 50000 == 0:
            frac = 0.1 + 0.65 * (i / n)
            _progresso(frac, f"{i:,} de {n:,} linhas escritas...")

    last_row = n + 1
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{last_row}"

    # --- Parâmetros (Avaliar) ------------------------------------------------
    _progresso(0.9, "Montando aba Parâmetros (Avaliar)...")
    ws2 = wb.create_sheet(PARAM_SHEET_NAME)
    ws2.column_dimensions["A"].width = 42
    ws2.column_dimensions["B"].width = 20
    ws2.column_dimensions["C"].width = 45
    ws2.append([header_cell(ws2, h) for h in ["Histórico Faturável", "Limite Máximo (min)", "Observação"]])
    ws2.row_dimensions[1].height = 30

    for hist in historicos_faturaveis:
        c1 = WriteOnlyCell(ws2, value=hist)
        valor_limite = limites.get(hist)
        valor_limite = valor_limite if valor_limite not in (None, "", 0) else None
        c2 = WriteOnlyCell(ws2, value=valor_limite)
        c2.fill = yellow_fill
        c2.font = blue_font
        c2.alignment = Alignment(horizontal="center")
        c3 = WriteOnlyCell(ws2, value=None)
        ws2.append([c1, c2, c3])

    note_row = len(historicos_faturaveis) + 3
    note = WriteOnlyCell(ws2, value=(
        "Preencha em minutos o limite máximo de faturamento para cada histórico. Deixe em "
        "branco para não aplicar limite (usa o Tempo Gasto real). Ex.: um histórico com 300h "
        "de duração, com limite de 35, fatura só 35 min."
    ))
    note.font = Font(name=FONT_NAME, size=9, italic=True, color="808080")
    note.alignment = Alignment(wrap_text=True, vertical="top")
    ws2.append([note])
    ws2.row_dimensions[note_row].height = 45

    # --- Fechamento por Agente-Dia (auditoria) --------------------------------
    if tem_fechamento:
        _progresso(0.93, "Montando aba Fechamento por Agente-Dia...")
        ws4 = wb.create_sheet("Fechamento por Agente-Dia")
        widths4 = [14, 32, 16, 12, 16, 18, 16, 14]
        for c, w in enumerate(widths4, start=1):
            ws4.column_dimensions[get_column_letter(c)].width = w
        headers4 = [
            "Dia", "Operador Tratamento", "Protocolos Únicos", "Eventos",
            "Tempo Bruto (min)", "Capacidade do Dia (min)", "Tempo Fechado (min)", "Fator de Fechamento",
        ]
        ws4.append([header_cell(ws4, h) for h in headers4])
        ws4.row_dimensions[1].height = 30

        resumo_fech = resumo_fechamento_por_dia(df_por_dia)
        for _, r in resumo_fech.iterrows():
            dc = WriteOnlyCell(ws4, value=r["Dia"])
            dc.number_format = "dd/mm/yyyy"
            ws4.append([
                dc, r["Operador Tratamento"], int(r["Protocolos Únicos"]), int(r["Eventos"]),
                round(float(r["Tempo Bruto (min)"]), 2), round(float(r["Capacidade do Dia (min)"]), 2),
                round(float(r["Tempo Fechado (min)"]), 2), round(float(r["Fator de Fechamento"]), 4),
            ])
        ws4.auto_filter.ref = f"A1:{get_column_letter(len(headers4))}{len(resumo_fech) + 1}"

    # --- Faturamento por Órgão x Histórico (fechado pela jornada) ------------
    if tem_fechamento:
        _progresso(0.94, "Montando aba Faturamento por Órgão x Histórico...")
        wsp = wb.create_sheet("Faturamento Órgão x Histórico")
        fat_df = df[df["Faturável"] == "Sim"]
        pivot = fat_df.pivot_table(
            index="Sigla do Órgão", columns="Histórico",
            values="Tempo Faturável Fechado (min)", aggfunc="sum", fill_value=0.0,
        )
        historicos_presentes = [h for h in historicos_faturaveis if h in pivot.columns]
        pivot = pivot[historicos_presentes]
        pivot["Total"] = pivot.sum(axis=1)
        linha_total = pivot.sum(axis=0)

        colunas_pivot = historicos_presentes + ["Total"]
        widthsp = [26] + [16] * len(colunas_pivot)
        for c, w in enumerate(widthsp, start=1):
            wsp.column_dimensions[get_column_letter(c)].width = w
        wsp.freeze_panes = "B2"
        wsp.append([header_cell(wsp, "Sigla do Órgão")] + [header_cell(wsp, h) for h in colunas_pivot])
        wsp.row_dimensions[1].height = 40

        for orgao in pivot.sort_values("Total", ascending=False).index:
            vals = [round(float(pivot.loc[orgao, c]), 2) for c in colunas_pivot]
            wsp.append([orgao] + vals)

        total_cell = WriteOnlyCell(wsp, value="TOTAL")
        total_cell.font = Font(name=FONT_NAME, bold=True, size=10)
        linha_vals = []
        for c in colunas_pivot:
            vc = WriteOnlyCell(wsp, value=round(float(linha_total[c]), 2))
            vc.font = Font(name=FONT_NAME, bold=True, size=10)
            linha_vals.append(vc)
        wsp.append([total_cell] + linha_vals)
        wsp.auto_filter.ref = f"A1:{get_column_letter(len(colunas_pivot) + 1)}{len(pivot) + 1}"

    _progresso(0.95, "Salvando arquivo...")
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    _progresso(1.0, "Concluído.")
    return buf.getvalue()


def gerar_relatorio(arquivo, limites: Optional[dict] = None, progresso=None):
    """Função de conveniência: processa o extrato, aplica os limites e
    devolve (df_com_faturavel, xlsx_bytes, resumo)."""
    df = processar_extrato(arquivo)
    df = aplicar_limites(df, limites)
    xlsx_bytes = montar_workbook(df, limites=limites, progresso=progresso)
    resumo = resumo_geral(df)
    return df, xlsx_bytes, resumo
