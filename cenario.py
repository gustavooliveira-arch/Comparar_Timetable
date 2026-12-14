"""Gera um arquivo de cenário a partir do modelo e da TIMETABLE nova.

Versão otimizada: mesma regra de negócio da implementação original, com
o trabalho pesado (estilo do Excel, assinatura das viagens e resolução
de colunas) feito uma vez por coluna em vez de uma vez por célula.

Regras do POP "Construção de Cenário de FRETAMENTO" (rev. 04, 23/07/2025)
aplicadas neste módulo:

* Validar quantidade de frota e dados da Timetable  -> validar_timetable()
* Número de serviço (chave primária)                -> gerar_codigo_servico()
* Frota Real = PROCV(PREFIXO; FROTA!A:K; 11; 0)     -> build_cenario_excel()
* TP (tempo de preparo) por prefixo do LOCAL (REC.) -> TP_POR_PREFIXO
* INI VIGÊNCIA / FIM VIGÊNCIA                       -> build_cenario_excel()
* Código do cenário no OPT+z                        -> gerar_codigo_cenario()
* E-mail de conclusão do cenário                    -> texto_email_conclusao()
"""

from __future__ import annotations

import re
import unicodedata
from collections import Counter
from copy import copy
from datetime import date, datetime, time
from functools import lru_cache
from io import BytesIO
from pathlib import Path
from typing import Any, Iterable

import pandas as pd
from openpyxl import load_workbook
from openpyxl.cell.cell import Cell
from openpyxl.styles.cell_style import StyleArray
from openpyxl.worksheet.worksheet import Worksheet

from compare import _cell_str, _normalize_column_name


MODELO_CENARIO_PADRAO = Path(__file__).parent / "Modelo Cenario.xlsx"

HEADER_ROW = 2
DATA_START_ROW = 3

PREFERRED_SOURCES: dict[str, list[str]] = {
    # "Doc Linha" é outro nome para a mesma coluna de linha.
    "linha": [
        "codigo linha",
        "código linha",
        "doc linha",
        "doc. linha",
        "doc.linha",
        "linha",
    ],
    "frota": ["frota real", "frota", "frota teste", "classe"],
    "partida": ["1º embarque", "1o embarque", "primeiro embarque", "partida"],
    "chegada": [
        "último desembarque",
        "ultimo desembarque",
        "chegada",
    ],
    "local (lib.)": ["local (lib.)", "local (lib)"],
    "local (rec.)": ["local (rec.)", "local (rec)"],
    "d.o. (lib.)": ["d.o. (lib.)", "d.o. (lib)"],
    "d.o. (rec.)": ["d.o. (rec.)", "d.o. (rec)"],
    # Com e sem acento — a chave do dicionário também precisa casar
    "serviço": ["serviço", "servico"],
    "servico": ["serviço", "servico"],
    "t. e.": ["t. e.", "t.e.", "te"],
    "t.d.": ["t.d.", "td"],
}

# Colunas que definem as viagens de um serviço. Se o conjunto de viagens
# de um serviço mudar (linha, horários ou locais), o serviço antigo é
# excluído e substituído por um serviço novo, com nome novo.
COLUNAS_GATILHO_SERVICO: list[str] = [
    "linha",
    "partida",
    "chegada",
    "local (lib.)",
    "local (rec.)",
    "origem",
    "destino",
]

# POP – "Tempo de Preparo EXEMPLO" (padrão por início da sigla do LOCAL (REC.)):
#   GR... Garagens próprias      -> 01:30
#   GT... Garagens de terceiros  -> 00:45
#   GM... Garagens de motoristas -> 00:45
#   PF... Ponto de fretamento    -> 00:45
TP_POR_PREFIXO: list[tuple[str, time]] = [
    ("GR", time(1, 30)),
    ("GT", time(0, 45)),
    ("GM", time(0, 45)),
    ("PF", time(0, 45)),
]
TP_PADRAO = time(0, 45)

# Mantidos por compatibilidade com quem importa estes nomes.
TP_GR = time(1, 30)
TP_OUTROS = time(0, 45)

UM_MINUTO = time(0, 1)

# Tipo do serviço usado no cenário de fretamento (POP: "... & Tipo do serviço").
TIPO_SERVICO = "FTR"

MESES_ABREV = [
    "JAN", "FEV", "MAR", "ABR", "MAI", "JUN",
    "JUL", "AGO", "SET", "OUT", "NOV", "DEZ",
]

FORMATO_DATA = "DD/MM/YYYY"

# Ordem importa: a primeira regra que casar vence.
EMPRESA_SIGLAS: list[tuple[str, str]] = [
    ("COMETA", "COM"),
    ("CATARINENSE", "AVC"),
    ("OPÇÃO", "OPÇ"),
    ("OPCAO", "OPÇ"),  # variação sem acento/cedilha
]

# Nome de serviço = prefixo + número + sufixo (ex.: "S012", "1001-15A", "345").
_RE_SERVICO = re.compile(r"^(?P<prefixo>.*?)(?P<numero>\d+)(?P<sufixo>\D*)$")


# --------------------------------------------------------------------------
# Utilitários de normalização
# --------------------------------------------------------------------------

@lru_cache(maxsize=4096)
def _norm_str(name: str) -> str:
    return _normalize_column_name(name)


def _norm(name: Any) -> str:
    if isinstance(name, str):
        return _norm_str(name)
    return _normalize_column_name(name)


@lru_cache(maxsize=4096)
def _strip_accents(text: str) -> str:
    """Remove acentos para comparação tolerante (serviço ≈ servico)."""
    if text.isascii():
        return text
    nfkd = unicodedata.normalize("NFKD", text)
    return "".join(c for c in nfkd if not unicodedata.combining(c))


def _key(name: Any) -> str:
    """Chave compacta: minúscula, sem acento e sem espaços."""
    return _strip_accents(_norm(name)).lower().replace(" ", "")


def _chave_prefixo(value: Any) -> str:
    """Prefixo como texto comparável (15135, '15135' e 15135.0 viram '15135')."""
    text = _cell_str(value).strip()
    if text.endswith(".0"):
        text = text[:-2]
    return text


@lru_cache(maxsize=2048)
def _normalizar_empresa_texto(text: str) -> str:
    # O ".0" é removido mesmo quando o que sobra não é número ("ABC.0").
    if text.endswith(".0"):
        text = text[:-2]
    if text == "1001":
        return "1001"

    upper = text.upper()
    for trecho, sigla in EMPRESA_SIGLAS:
        if trecho in upper:
            return sigla
    return text


def normalizar_empresa(value: Any) -> Any:
    """Converte o nome da empresa para a sigla usada no cenário.

    - contém COMETA       -> COM
    - contém CATARINENSE  -> AVC
    - contém OPÇÃO        -> OPÇ
    - 1001                -> mantém 1001
    - qualquer outro valor é mantido como veio.
    """
    text = _cell_str(value).strip()
    if not text:
        return None
    return _normalizar_empresa_texto(text)


def _is_etapa(name: str) -> bool:
    n = _norm(name)
    return n == "etapa" or n.startswith("etapa/")


def _is_tp(name: str) -> bool:
    n = _norm(name).replace(" ", "")
    return n in {"t.p.", "t.p", "tp"}


def _is_te(name: str) -> bool:
    n = _norm(name).replace(" ", "")
    return n in {"t.e.", "t.e", "te"}


def _is_td(name: str) -> bool:
    n = _norm(name).replace(" ", "")
    return n in {"t.d.", "t.d", "td"}


def _is_do_rec(name: str) -> bool:
    n = _norm(name).replace(" ", "")
    return n in {"d.o.(rec.)", "d.o.(rec)"}


def _is_do_lib(name: str) -> bool:
    n = _norm(name).replace(" ", "")
    return n in {"d.o.(lib.)", "d.o.(lib)"}


def _is_tipo(name: str) -> bool:
    return _norm(name) == "tipo"


def _is_servico(name: str) -> bool:
    n = _strip_accents(_norm(name)).replace(" ", "")
    return n in {"servico"}


def _is_local_rec(name: str) -> bool:
    n = _norm(name).replace(" ", "")
    return n.startswith("local(rec")


def _is_local_lib(name: str) -> bool:
    n = _norm(name).replace(" ", "")
    return n.startswith("local(lib")


def _is_ini_vigencia(name: str) -> bool:
    """INI VIGÊNCIA / INÍCIO DE VIGÊNCIA (POP, Anexo 24)."""
    n = _key(name)
    return "vigencia" in n and n.startswith("ini")


def _is_fim_vigencia(name: str) -> bool:
    """FIM VIGÊNCIA / FIM DE VIGÊNCIA (POP, Anexo 24)."""
    n = _key(name)
    return "vigencia" in n and n.startswith("fim")


def _source_lookup(df: pd.DataFrame) -> dict[str, str]:
    return {_norm(col): col for col in df.columns}


def _find_col(df: pd.DataFrame, *aliases: str) -> str | None:
    wanted = {_key(a) for a in aliases}
    for col in df.columns:
        if _key(col) in wanted:
            return col
    return None


class _IndiceColunas:
    """Índice de `resolve_source_column` construído uma vez por TIMETABLE.

    A primeira coluna que casa continua vencendo, inclusive quando o
    coringa sem acento aparece antes do nome exato na ordem do arquivo.
    """

    __slots__ = ("lookup", "by_na", "compact_first", "compact_na_first")

    def __init__(self, lookup: dict[str, str]) -> None:
        self.lookup = lookup
        by_na: dict[str, str] = {}
        compact_first: dict[str, tuple[int, str]] = {}
        compact_na_first: dict[str, tuple[int, str]] = {}
        for idx, (key, original) in enumerate(lookup.items()):
            by_na.setdefault(_strip_accents(key), original)
            key_compact = key.replace(" ", "")
            compact_first.setdefault(key_compact, (idx, original))
            compact_na_first.setdefault(
                _strip_accents(key_compact),
                (idx, original),
            )
        self.by_na = by_na
        self.compact_first = compact_first
        self.compact_na_first = compact_na_first

    def resolve(self, scenario_col: str) -> str | None:
        n = _norm(scenario_col)
        preferred = PREFERRED_SOURCES.get(n)
        if preferred is None:
            preferred = PREFERRED_SOURCES.get(_strip_accents(n))

        if preferred:
            lookup = self.lookup
            by_na = self.by_na
            for alias in preferred:
                if alias in lookup:
                    return lookup[alias]
                encontrado = by_na.get(_strip_accents(alias))
                if encontrado is not None:
                    return encontrado

        lookup = self.lookup
        if n in lookup:
            return lookup[n]

        compact = n.replace(" ", "")
        exato = self.compact_first.get(compact)
        acento = self.compact_na_first.get(_strip_accents(compact))
        if exato is None:
            return None if acento is None else acento[1]
        if acento is None or exato[0] <= acento[0]:
            return exato[1]
        return acento[1]


def resolve_source_column(scenario_col: str, lookup: dict[str, str]) -> str | None:
    return _IndiceColunas(lookup).resolve(scenario_col)


def _listas_texto(df: pd.DataFrame) -> dict[str, list[str]]:
    """Equivalente ao dict de `_colunas_texto`, sem `Series.map`."""
    cell_str = _cell_str
    colunas: dict[str, list[str]] = {}
    for col in df.columns:
        colunas[_norm(col)] = [cell_str(v) for v in df[col].tolist()]
    return colunas


def _linhas_alteradas(
    timetable: pd.DataFrame,
    timetable_old: pd.DataFrame | None,
) -> list[bool]:
    """Mantida por compatibilidade com a prévia em app.py.

    Compara TODAS as colunas, por posição. Não é usada para decidir a
    recriação do Serviço (veja planejar_servicos).
    """
    n = len(timetable)
    if timetable_old is None or n == 0:
        return [False] * n

    novo = _listas_texto(timetable)
    antigo = _listas_texto(timetable_old)
    n_old = len(timetable_old)
    n_cmp = n if n < n_old else n_old
    flags = [False] * n_cmp
    flags.extend([True] * (n - n_cmp))

    # Linha que já difere não é comparada de novo nas colunas seguintes.
    pendentes = list(range(n_cmp))
    for chave in novo.keys() | antigo.keys():
        if not pendentes:
            break
        esquerda = novo.get(chave)
        direita = antigo.get(chave)
        ainda: list[int] = []
        if esquerda is None:
            for i in pendentes:
                if direita[i] != "":
                    flags[i] = True
                else:
                    ainda.append(i)
        elif direita is None:
            for i in pendentes:
                if esquerda[i] != "":
                    flags[i] = True
                else:
                    ainda.append(i)
        else:
            for i in pendentes:
                if esquerda[i] != direita[i]:
                    flags[i] = True
                else:
                    ainda.append(i)
        pendentes = ainda
    return flags


@lru_cache(maxsize=8192)
def _parse_time_text(text: str) -> time | None:
    """`strptime('%H:%M:%S')` / `'%H:%M'`, aceitando 1 ou 2 dígitos."""
    partes = text.split(":")
    quantidade = len(partes)
    if quantidade == 2:
        hora, minuto = partes
        segundo = "0"
    elif quantidade == 3:
        hora, minuto, segundo = partes
    else:
        return None
    if not (
        1 <= len(hora) <= 2
        and 1 <= len(minuto) <= 2
        and 1 <= len(segundo) <= 2
    ):
        return None
    if not (hora.isdigit() and minuto.isdigit() and segundo.isdigit()):
        return None
    h = int(hora)
    m = int(minuto)
    s = int(segundo)
    if h > 23 or m > 59 or s > 59:
        return None
    return time(h, m, s)


def _parse_time(value: Any) -> time | None:
    if value is None:
        return None
    if isinstance(value, time):
        return value
    if isinstance(value, datetime):
        return value.time()
    if isinstance(value, float) and pd.isna(value):
        return None
    text = _cell_str(value)
    if not text or ":" not in text:
        return None
    return _parse_time_text(text)


def _parse_data(value: Any) -> date | None:
    """Converte a vigência informada pelo Planejamento Tático em date."""
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    text = str(value).strip()
    if not text:
        return None
    for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%d/%m/%y"):
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            continue
    raise ValueError(
        f"Data de vigência inválida: {value!r}. Use o formato DD/MM/AAAA."
    )


def _parse_value(value: Any, sample: Any = None) -> Any:
    if isinstance(sample, time) or (
        hasattr(sample, "strftime") and not isinstance(sample, datetime)
    ):
        parsed_time = _parse_time(value)
        if parsed_time is not None:
            return parsed_time
    else:
        parsed_time = _parse_time(value)

    text = _cell_str(value)
    if text == "":
        return None
    if isinstance(sample, (int, float)) and not isinstance(sample, bool):
        numerico = text.replace(",", ".") if "," in text else text
        try:
            number = float(numerico)
        except ValueError:
            return text
        if number.is_integer():
            return int(number)
        return number
    if text.lstrip("-").isdigit():
        try:
            return int(text)
        except ValueError:
            return text
    if parsed_time is not None:
        return parsed_time
    return text


def _copy_style(source, target) -> None:
    if source.has_style:
        target.font = copy(source.font)
        target.border = copy(source.border)
        target.fill = copy(source.fill)
        target.alignment = copy(source.alignment)
        target.protection = copy(source.protection)
    target.number_format = source.number_format


def _headers(ws: Worksheet, header_row: int = HEADER_ROW) -> dict[str, int]:
    mapping: dict[str, int] = {}
    for col in range(1, (ws.max_column or 1) + 1):
        value = ws.cell(header_row, col).value
        if value is None or str(value).strip() == "":
            continue
        mapping[str(value).strip()] = col
    return mapping


def _centralizar_celulas(ws: Worksheet) -> None:
    """Centraliza (horizontal e vertical) as células já existentes na aba,
    incluindo os cabeçalhos, preservando as demais propriedades de
    alinhamento (quebra de texto, recuo etc.).

    Não materializa o retângulo vazio só para aplicar alinhamento: célula
    sem valor não muda o que se vê na planilha e dominava o tempo da geração.
    """
    for cell in list(ws._cells.values()):
        alinhamento = copy(cell.alignment)
        alinhamento.horizontal = "center"
        alinhamento.vertical = "center"
        cell.alignment = alinhamento


def _centralizar_restantes(
    ws: Worksheet,
    primeira_linha: int,
    ultima_linha: int,
    colunas_gravadas: set[int],
) -> None:
    """Centraliza o que `build_cenario_excel` não gravou (título e cabeçalho)."""
    for (row, col), cell in list(ws._cells.items()):
        if primeira_linha <= row <= ultima_linha and col in colunas_gravadas:
            continue
        alinhamento = copy(cell.alignment)
        alinhamento.horizontal = "center"
        alinhamento.vertical = "center"
        cell.alignment = alinhamento


def _id_alinhamento_central(wb: Any, alignment_id: int, cache: dict[int, int]) -> int:
    """Id de alinhamento igual ao original, com horizontal/vertical centralizados."""
    encontrado = cache.get(alignment_id)
    if encontrado is not None:
        return encontrado
    novo = copy(wb._alignments[alignment_id])
    novo.horizontal = "center"
    novo.vertical = "center"
    novo_id = wb._alignments.add(novo)
    cache[alignment_id] = novo_id
    return novo_id


# --------------------------------------------------------------------------
# Regras do POP
# --------------------------------------------------------------------------

def _local_rec_starts_with_gr(value: Any) -> bool:
    text = _cell_str(value).strip().casefold()
    return text.startswith("gr")


def tp_for_local_rec(local_rec: Any) -> time:
    """T.P. conforme o início da sigla do LOCAL (REC.) (POP, Anexo 23)."""
    text = _cell_str(local_rec).strip().upper()
    for prefixo, tempo in TP_POR_PREFIXO:
        if text.startswith(prefixo):
            return tempo
    return TP_PADRAO


def gerar_codigo_servico(base: str, sequencia: int) -> str:
    """Número do serviço (chave primária) — POP, "Adicionar Números de serviços".

    Formato: (Número da Empresa & Sigla do cliente & Underline & sequência).
    `base` = número da empresa + sigla do cliente, ex.: "7AMB" -> "7AMB_16".
    """
    return f"{base.strip().upper()}_{sequencia:02d}"


def gerar_codigo_cenario(
    sigla_empresa: Any,
    data_ref: date | datetime,
    versao: int = 1,
    tipo: str = TIPO_SERVICO,
) -> str:
    """Código do cenário no OPT+z (campo CÓDIGO da importação).

    Segue os exemplos do POP: 1001_25-AGO_01 FTR / COM_25-AGO_01 FTR.
    """
    sigla = normalizar_empresa(sigla_empresa) or ""
    return (
        f"{sigla}_{data_ref.year % 100:02d}-{MESES_ABREV[data_ref.month - 1]}"
        f"_{versao:02d} {tipo}"
    )


def texto_email_conclusao(
    nome_fretamento: str,
    inicio_vigencia: date | datetime | str,
) -> str:
    """Texto padrão do e-mail de conclusão do cenário (POP, última etapa)."""
    vig = _parse_data(inicio_vigencia)
    vig_txt = vig.strftime("%d/%m/%Y") if vig else "XX/XX/XXXX"
    return (
        "Prezados,\n"
        f"O fretamento {nome_fretamento} foi atualizado no sistema OPT+Z "
        "com base na Timetable.\n"
        "Anexo o arquivo original utilizado para a criação do cenário, o qual "
        "deverá ser utilizado como referência em futuras atualizações.\n\n"
        f"A vigência estabelecida para as alterações é {vig_txt} e todas as "
        "modificações realizadas serão refletidas no Cenário Planejado a "
        "partir desta data.\n\n"
        "ATENÇÃO\n"
        'Solicito que os dados contidos na coluna "SERVIÇO" não sejam '
        "apagados.\n\n"
        "Atenciosamente"
    )


# --------------------------------------------------------------------------
# Validação da Timetable (POP: "Validar quantidade frota e dados da Timetable")
# --------------------------------------------------------------------------

def _resumo_linhas(linhas: list[int], limite: int = 10) -> str:
    texto = ", ".join(str(n) for n in linhas[:limite])
    if len(linhas) > limite:
        texto += f" … (+{len(linhas) - limite})"
    return texto


def _minutos(t: time) -> int:
    return t.hour * 60 + t.minute


def validar_timetable(
    timetable: pd.DataFrame,
    frota: pd.DataFrame | None = None,
) -> list[str]:
    """Aplica as conferências do POP e devolve uma lista de mensagens.

    Prefixos "[ERRO]", "[ATENÇÃO]" e "[INFO]". Não bloqueia a geração:
    quem chama decide o que fazer com os avisos. Números de linha são a
    posição na TIMETABLE (1 = primeira linha de dados).
    """
    msgs: list[str] = []

    col_prefixo = _find_col(timetable, "prefixo")
    if col_prefixo is None:
        return ["[ERRO] Coluna PREFIXO não encontrada na TIMETABLE."]

    prefixos = timetable[col_prefixo].map(_chave_prefixo)

    # 1) Quantidade de prefixos (remover duplicatas e contar).
    unicos = sorted(set(prefixos) - {""})
    msgs.append(
        f"[INFO] {len(unicos)} prefixos únicos na TIMETABLE — confira com a "
        "quantidade do Controle e Movimentação de Frota."
    )
    vazios = [i + 1 for i, p in enumerate(prefixos) if p == ""]
    if vazios:
        msgs.append(f"[ATENÇÃO] PREFIXO vazio nas linhas: {_resumo_linhas(vazios)}.")

    # 2) FROTA REAL: todo prefixo precisa existir na aba FROTA (PROCV exato).
    if frota is not None and not frota.empty and frota.shape[1] >= 11:
        conhecidos = {_chave_prefixo(v) for v in frota.iloc[:, 0]}
        ausentes = [p for p in unicos if p not in conhecidos]
        if ausentes:
            msgs.append(
                f"[ATENÇÃO] {len(ausentes)} prefixo(s) sem correspondência na "
                f"aba FROTA (FROTA ficará vazia): {', '.join(ausentes[:20])}"
                + (" …" if len(ausentes) > 20 else "")
            )

    # 3) SERVIÇO é chave primária: não pode faltar nem repetir.
    col_serv = _find_col(timetable, "serviço", "servico")
    if col_serv is not None:
        servs = [_cell_str(v).strip() for v in timetable[col_serv].tolist()]
        sem = [i + 1 for i, s in enumerate(servs) if s == ""]
        if sem:
            msgs.append(
                f"[ATENÇÃO] SERVIÇO vazio nas linhas: {_resumo_linhas(sem)}."
            )
        contagem = Counter(servs)
        dup = sorted(s for s, c in contagem.items() if s and c > 1)
        if dup:
            msgs.append(
                "[ATENÇÃO] SERVIÇO duplicado (deveria ser chave primária): "
                + ", ".join(dup[:10])
                + (" …" if len(dup) > 10 else "")
            )

    # 4) Cabeceiras: o que chega deve ser igual ao que parte.
    #    Por prefixo, em ordem de LIBERAÇÃO: REC. de uma viagem = LIB. da
    #    seguinte e (ciclicamente) o último REC. = primeiro LIB.
    col_lib_loc = _find_col(timetable, "local (lib.)", "local (lib)")
    col_rec_loc = _find_col(timetable, "local (rec.)", "local (rec)")
    col_liberacao = _find_col(timetable, "liberação", "liberacao")
    if col_lib_loc and col_rec_loc:
        df = pd.DataFrame(
            {
                "p": prefixos,
                "ordem": (
                    timetable[col_liberacao].map(_parse_time).map(
                        lambda t: _minutos(t) if t else 10**6
                    )
                    if col_liberacao
                    else 0
                ),
                "lib": timetable[col_lib_loc].map(
                    lambda v: _cell_str(v).strip().upper()
                ),
                "rec": timetable[col_rec_loc].map(
                    lambda v: _cell_str(v).strip().upper()
                ),
            }
        )
        df = df[df["p"] != ""].sort_values("ordem", kind="mergesort")
        problemas: list[str] = []
        for prefixo, grupo in df.groupby("p", sort=True):
            lib = grupo["lib"].tolist()
            rec = grupo["rec"].tolist()
            n = len(grupo)
            if any(not x for x in lib + rec):
                continue
            quebras = [i for i in range(n) if rec[i] != lib[(i + 1) % n]]
            if quebras:
                problemas.append(str(prefixo))
        if problemas:
            msgs.append(
                "[ATENÇÃO] Cabeceiras que chegam diferentes das que partem "
                "(LOCAL REC. ≠ próximo LOCAL LIB.) nos prefixos: "
                + ", ".join(problemas[:20])
                + (" …" if len(problemas) > 20 else "")
            )

    # 5) Horários em ordem (LIBERAÇÃO → 1º EMBARQUE → ÚLTIMO DESEMBARQUE →
    #    RECOLHA). Vira de dia no máximo uma vez.
    col_h = [
        _find_col(timetable, "liberação", "liberacao"),
        _find_col(timetable, "1º embarque", "1o embarque", "primeiro embarque"),
        _find_col(timetable, "último desembarque", "ultimo desembarque"),
        _find_col(timetable, "recolha"),
    ]
    if all(col_h):
        listas_h = [timetable[c].tolist() for c in col_h]
        ausentes_h: list[int] = []
        fora_ordem: list[int] = []
        for i in range(len(timetable)):
            ts = [_parse_time(lista[i]) for lista in listas_h]
            if any(t is None for t in ts):
                ausentes_h.append(i + 1)
                continue
            mins = [_minutos(t) for t in ts]
            viradas = sum(1 for a, b in zip(mins, mins[1:]) if b < a)
            if viradas > 1:
                fora_ordem.append(i + 1)
        if ausentes_h:
            msgs.append(
                f"[ATENÇÃO] Horário ausente nas linhas: {_resumo_linhas(ausentes_h)}."
            )
        if fora_ordem:
            msgs.append(
                "[ATENÇÃO] Horários fora de ordem nas linhas: "
                f"{_resumo_linhas(fora_ordem)}."
            )

    # 6) Frequência: ao menos um dia marcado por linha.
    dias = [
        c
        for c in (
            _find_col(timetable, d)
            for d in ("seg", "ter", "qua", "qui", "sex", "sab", "sáb", "dom")
        )
        if c is not None
    ]
    if dias:
        listas_dias = [timetable[c].tolist() for c in dias]
        sem_freq = [
            i + 1
            for i in range(len(timetable))
            if all(_cell_str(lista[i]).strip() == "" for lista in listas_dias)
        ]
        if sem_freq:
            msgs.append(
                "[ATENÇÃO] Nenhum dia de FREQUÊNCIA marcado nas linhas: "
                f"{_resumo_linhas(sem_freq)}."
            )

    return msgs


# ---------------------------------------------------------------------------
# Serviço: detecção de alteração e substituição 1 por 1
# ---------------------------------------------------------------------------


def _texto_servico(value: Any) -> str:
    """Texto do serviço, sem o '.0' que o pandas adiciona em números."""
    text = _cell_str(value).strip()
    if text.endswith(".0") and text[:-2].lstrip("-").isdigit():
        text = text[:-2]
    return text


@lru_cache(maxsize=16384)
def _normalizar_texto_cmp(text: str) -> str:
    # Horário é testado no texto cru. Só o que não é hora passa por strip.
    if ":" in text:
        parsed = _parse_time_text(text)
        if parsed is not None:
            return f"{parsed.hour:02d}:{parsed.minute:02d}"
    text = text.strip()
    if text.endswith(".0") and text[:-2].lstrip("-").isdigit():
        text = text[:-2]
    return " ".join(text.split()).casefold()


def _valor_comparacao(value: Any) -> str:
    """Normaliza um valor para comparar TIMETABLE antiga x nova.

    Horários viram HH:MM (08:00 == 08:00:00), números perdem o '.0',
    espaços repetidos e maiúsculas/minúsculas são ignorados.
    """
    if isinstance(value, datetime):
        parsed = value.time()
        return f"{parsed.hour:02d}:{parsed.minute:02d}"
    if isinstance(value, time):
        return f"{value.hour:02d}:{value.minute:02d}"
    if isinstance(value, float) and pd.isna(value):
        text = _cell_str(value)
        return _normalizar_texto_cmp(text)
    if value is None:
        return _normalizar_texto_cmp(_cell_str(value))
    text = _cell_str(value)
    if not text:
        return ""
    return _normalizar_texto_cmp(text)


def _pares_gatilho(
    timetable: pd.DataFrame,
    timetable_old: pd.DataFrame,
) -> list[tuple[str, str]]:
    """Colunas de linha/horário/local presentes nas DUAS TIMETABLEs,
    como pares (coluna na nova, coluna na antiga)."""
    indice_new = _IndiceColunas(_source_lookup(timetable))
    indice_old = _IndiceColunas(_source_lookup(timetable_old))

    pares: list[tuple[str, str]] = []
    for nome in COLUNAS_GATILHO_SERVICO:
        col_new = indice_new.resolve(nome)
        col_old = indice_old.resolve(nome)
        if col_new is not None and col_old is not None:
            par = (col_new, col_old)
            if par not in pares:
                pares.append(par)
    return pares


def _assinaturas(df: pd.DataFrame, colunas: list[str]) -> list[tuple[str, ...]]:
    """Uma assinatura por linha, sem `DataFrame.iloc`."""
    n = len(df)
    if n == 0:
        return []
    if not colunas:
        return [()] * n
    comparar = _valor_comparacao
    colunas_txt = [
        [comparar(v) for v in df[coluna].tolist()]
        for coluna in colunas
    ]
    return list(zip(*colunas_txt))


def _assinatura(df: pd.DataFrame, colunas: list[str], i: int) -> tuple[str, ...]:
    """Identifica uma viagem pelos valores de linha, horários e locais."""
    linha = df.iloc[i]
    return tuple(_valor_comparacao(linha[c]) for c in colunas)


class GeradorServico:
    """Gera nomes de serviço novos seguindo o padrão dos existentes.

    O padrão é prefixo + número + sufixo (ex.: S012 -> S013, 1001-15A ->
    1001-16A, 345 -> 346). O número novo é sempre o maior já usado naquele
    padrão + 1, preservando zeros à esquerda, e nunca repete um nome que já
    exista nas TIMETABLEs ou que já tenha sido gerado.
    """

    def __init__(self, existentes: Iterable[str]) -> None:
        self._usados: set[str] = set()
        self._maximo: dict[tuple[str, str], int] = {}
        for nome in existentes:
            self._registrar(nome)

    def _registrar(self, nome: str) -> None:
        if not nome:
            return
        self._usados.add(nome.casefold())
        m = _RE_SERVICO.match(nome)
        if not m:
            return
        chave = (m["prefixo"].casefold(), m["sufixo"].casefold())
        self._maximo[chave] = max(self._maximo.get(chave, 0), int(m["numero"]))

    def novo(self, base: str) -> str:
        m = _RE_SERVICO.match(base)
        if m:
            prefixo, sufixo, largura = m["prefixo"], m["sufixo"], len(m["numero"])
        else:
            # Serviço sem número: vira BASE-01, BASE-02...
            prefixo, sufixo, largura = f"{base}-", "", 2

        chave = (prefixo.casefold(), sufixo.casefold())
        numero = self._maximo.get(chave, 0) + 1
        while True:
            nome = f"{prefixo}{numero:0{largura}d}{sufixo}"
            if nome.casefold() not in self._usados:
                break
            numero += 1

        self._registrar(nome)
        return nome


def _valor_servico(
    offset: int,
    src: pd.Series,
    timetable_old: pd.DataFrame | None,
    old_servico_source_col: str | None,
    lookup: dict[str, str],
    scenario_col_name: str,
) -> Any:
    """Obtém o valor de Serviço: prioritariamente da TIMETABLE nova,
    senão da TIMETABLE antiga (mesma posição). Nunca força branco.
    """
    # 1) TIMETABLE nova (fonte primária — chave atual do serviço)
    fallback_col = resolve_source_column(scenario_col_name, lookup)
    if fallback_col is not None:
        valor = src[fallback_col]
        if _cell_str(valor) != "":
            return valor

    # 2) TIMETABLE antiga (fallback, mesma posição)
    if (
        old_servico_source_col is not None
        and timetable_old is not None
        and offset < len(timetable_old)
    ):
        valor = timetable_old.iloc[offset][old_servico_source_col]
        if _cell_str(valor) != "":
            return valor

    return None


def _servicos_vigentes(
    timetable: pd.DataFrame,
    new_col: str | None,
) -> list[str]:
    """Serviço vigente de cada viagem.

    Prioridade: TIMETABLE nova. A antiga só entra se a nova estiver vazia
    naquela linha (não se associa por posição entre V5 e V6).
    """

    if new_col is None:
       return [""] * len(timetable)
    return [_texto_servico(v) for v in timetable[new_col].tolist()]


def planejar_servicos(
    timetable: pd.DataFrame,
    timetable_old: pd.DataFrame | None,
    servico_col_name: str = "Serviço",
) -> list[dict[str, Any]]:
    """Define o Serviço de cada viagem do cenário.

    Para cada viagem devolve:
        {"alterado": bool, "servico_antigo": str, "servico": valor final}

    Regras (alinhadas ao cenário gerado manualmente pelos analistas):
    - O SERVIÇO da TIMETABLE nova é a chave primária. Nunca é sobrescrito
      pelo da antiga por posição de linha.
    - Se o conjunto de viagens (linha, horários, locais) do serviço mudou
      em relação à TIMETABLE antiga, a viagem é marcada como alterada
      (servico_antigo preenchido), mas o código do serviço é MANTIDO.
      Não se gera 3AMB_33 / 3AMB_34 / etc.
    - Serviço que só existe na nova: mantido, alterado=False.
    - Viagem sem serviço em nenhuma TIMETABLE fica sem serviço
      (`build_cenario_excel` só gera chave do POP se receber base_servico).
    """
    lookup = _source_lookup(timetable)
    new_col = resolve_source_column(servico_col_name, lookup)
    old_col = (
        resolve_source_column(servico_col_name, _source_lookup(timetable_old))
        if timetable_old is not None
        else None
    )

    # Serviço vigente = da TIMETABLE nova (fallback antiga se vazio)
    atuais = _servicos_vigentes(timetable, new_col)

    # Sem TIMETABLE antiga (ou sem Serviço nela): nada a comparar.
    if timetable_old is None or old_col is None:
        return [
            {"alterado": False, "servico_antigo": s, "servico": s or None}
            for s in atuais
        ]

    pares = _pares_gatilho(timetable, timetable_old)
    cols_new = [c for c, _ in pares]
    cols_old = [c for _, c in pares]

    # Viagens de cada serviço na nova e na antiga (para flag "alterado")
    assinaturas_novas = _assinaturas(timetable, cols_new)
    viagens_novas: dict[str, Counter] = {}
    for servico, assinatura in zip(atuais, assinaturas_novas):
        if servico:
            chave = servico.casefold()
            contagem = viagens_novas.get(chave)
            if contagem is None:
                contagem = Counter()
                viagens_novas[chave] = contagem
            contagem[assinatura] += 1

    servicos_old = [_texto_servico(v) for v in timetable_old[old_col].tolist()]
    assinaturas_antigas = _assinaturas(timetable_old, cols_old)
    viagens_antigas: dict[str, Counter] = {}
    for servico, assinatura in zip(servicos_old, assinaturas_antigas):
        if servico:
            chave = servico.casefold()
            contagem = viagens_antigas.get(chave)
            if contagem is None:
                contagem = Counter()
                viagens_antigas[chave] = contagem
            contagem[assinatura] += 1

    # Serviços cujo conjunto de viagens mudou (só para marcar alterado)
    alterados = {
        chave
        for chave, viagens in viagens_novas.items()
        if chave in viagens_antigas and viagens_antigas[chave] != viagens
    }

    # Plano por viagem: MANTÉM o código da TIMETABLE nova.
    # Não chama GeradorServico.novo() — evita 3AMB_33, 3AMB_34, 3AMB_35.
    plano: list[dict[str, Any]] = []
    append = plano.append
    for servico in atuais:
        chave = servico.casefold() if servico else ""
        if chave and chave in alterados:
            append(
                {
                    "alterado": True,
                    "servico_antigo": servico,
                    "servico": servico,  # mantém o código da V6
                }
            )
        else:
            append(
                {
                    "alterado": False,
                    "servico_antigo": servico,
                    "servico": servico or None,
                }
            )
    return plano



# ---------------------------------------------------------------------------
# Geração do cenário
# ---------------------------------------------------------------------------


class _CacheSeries:
    __slots__ = ("df", "cache")

    def __init__(self, df: pd.DataFrame) -> None:
        self.df = df
        self.cache: dict[Any, list[Any]] = {}

    def lista(self, coluna: Any) -> list[Any]:
        if coluna not in self.cache:
            self.cache[coluna] = self.df[coluna].tolist()
        return self.cache[coluna]


def _aplicar_estilo(
    ws: Worksheet,
    wb: Any,
    cell: Cell | None,
    row: int,
    col_idx: int,
    proto: StyleArray,
    tem_estilo: bool,
    ids: tuple[int, ...],
    cache_alinhamento: dict[int, int],
) -> Cell:
    if cell is None or cell._style is None:
        if cell is None:
            cell = Cell(ws, row=row, column=col_idx, style_array=proto)
            ws._add_cell(cell)
        else:
            cell._style = StyleArray(proto)
        return cell

    if tem_estilo:
        fonte, preenchimento, borda, protecao, numfmt, alinhamento = ids
        estilo = copy(cell._style)
        estilo.fontId = fonte
        estilo.fillId = preenchimento
        estilo.borderId = borda
        estilo.protectionId = protecao
        estilo.numFmtId = numfmt
        estilo.alignmentId = alinhamento
        cell._style = estilo
        return cell

    estilo = copy(cell._style)
    estilo.numFmtId = ids[0]
    estilo.alignmentId = _id_alinhamento_central(
        wb,
        int(estilo.alignmentId),
        cache_alinhamento,
    )
    cell._style = estilo
    return cell


def _escrever_coluna(
    ws: Worksheet,
    wb: Any,
    col_idx: int,
    valores: list[Any],
    proto: StyleArray,
    tem_estilo: bool,
    ids: tuple[int, ...],
    cache_alinhamento: dict[int, int],
) -> None:
    """Grava a coluna inteira.

    A primeira linha de dados é a própria linha amostra. Escrevê-la pode
    trocar o formato numérico (hora em célula General vira h:mm:ss). As
    linhas seguintes copiam esse formato, não o formato original do modelo.
    """
    n = len(valores)
    if n == 0:
        return

    cells = ws._cells
    base = DATA_START_ROW
    cell = _aplicar_estilo(
        ws,
        wb,
        cells.get((base, col_idx)),
        base,
        col_idx,
        proto,
        tem_estilo,
        ids,
        cache_alinhamento,
    )
    cell.value = valores[0]
    if n == 1:
        return

    numfmt_escrito = int(cell._style.numFmtId) if cell._style is not None else 0
    if numfmt_escrito != int(proto.numFmtId):
        proto = StyleArray(proto)
        proto.numFmtId = numfmt_escrito
        if tem_estilo:
            ids = (ids[0], ids[1], ids[2], ids[3], numfmt_escrito, ids[5])
        else:
            ids = (numfmt_escrito,)

    for offset in range(1, n):
        row = base + offset
        cell = _aplicar_estilo(
            ws,
            wb,
            cells.get((row, col_idx)),
            row,
            col_idx,
            proto,
            tem_estilo,
            ids,
            cache_alinhamento,
        )
        cell.value = valores[offset]


def _aplicar_formato_data(ws: Worksheet, col_idx: int, n_rows: int) -> None:
    """Aplica FORMATO_DATA (DD/MM/YYYY) à coluna de vigência.

    O formato é resolvido pelo openpyxl uma vez (primeira linha) e o id
    resultante é reaproveitado nas demais, sem passar pelo setter por célula.
    """
    if n_rows == 0:
        return
    cells = ws._cells
    primeira = cells.get((DATA_START_ROW, col_idx))
    if primeira is None:
        return
    primeira.number_format = FORMATO_DATA
    numfmt = int(primeira._style.numFmtId)
    for offset in range(1, n_rows):
        cell = cells.get((DATA_START_ROW + offset, col_idx))
        if cell is None or cell._style is None:
            continue
        if int(cell._style.numFmtId) != numfmt:
            estilo = copy(cell._style)
            estilo.numFmtId = numfmt
            cell._style = estilo


def _valor_da_coluna(
    kind: str,
    i: int,
    amostra: Any,
    padrao: Any,
    tp_vals: list[time],
    frota_vals: list[Any],
    servicos: list[Any],
    empresas: list[Any],
    fonte: list[Any] | None,
) -> Any:
    if kind == "etapa":
        return 1
    if kind == "tp":
        return tp_vals[i]
    if kind == "tipo":
        return TIPO_SERVICO
    if kind == "te_td":
        return UM_MINUTO
    if kind == "frota":
        return _parse_value(frota_vals[i], amostra)
    if kind == "servico":
        return _parse_value(servicos[i], amostra)
    if kind == "empresa":
        valor = empresas[i]
        if valor is None:
            return padrao
        return _parse_value(valor, amostra)
    if kind == "source" and fonte is not None:
        return _parse_value(fonte[i], amostra)
    return padrao


def _montar_valores(
    kind: str,
    n: int,
    amostra_modelo: Any,
    padrao: Any,
    tp_vals: list[time],
    frota_vals: list[Any],
    servicos: list[Any],
    empresas: list[Any],
    fonte: list[Any] | None,
    envolve_rec: bool,
    envolve_lib: bool,
    do_rec_match: list[bool],
    do_lib_match: list[bool],
) -> list[Any]:
    """Valores da coluna.

    A linha amostra é a primeira viagem. Da segunda em diante, `_parse_value`
    vê o que foi escrito nessa primeira célula — é o efeito de ler
    `sample_cell.value` dentro do loop original.
    """
    if n == 0:
        return []
    if not envolve_rec and not envolve_lib:
        if kind == "etapa":
            return [1] * n
        if kind == "tipo":
            return [TIPO_SERVICO] * n
        if kind == "te_td":
            return [UM_MINUTO] * n
        if kind == "tp":
            return tp_vals
        if kind == "default":
            return [padrao] * n

    def um(i: int, amostra: Any) -> Any:
        if envolve_rec and do_rec_match[i]:
            return UM_MINUTO
        if envolve_lib and do_lib_match[i]:
            return UM_MINUTO
        return _valor_da_coluna(
            kind,
            i,
            amostra,
            padrao,
            tp_vals,
            frota_vals,
            servicos,
            empresas,
            fonte,
        )

    primeiro = um(0, amostra_modelo)
    if n == 1:
        return [primeiro]
    valores = [primeiro]
    append = valores.append
    for i in range(1, n):
        append(um(i, primeiro))
    return valores


def _mascaras_minuto(
    esquerda: list[Any],
    direita: list[Any],
) -> list[bool]:
    """True quando os dois textos batem e o da esquerda não é vazio.

    `None` na esquerda nunca casa — a comparação original exige
    `destino_value is not None` / `origem_value is not None`.
    """
    cell_str = _cell_str
    mascara: list[bool] = []
    append = mascara.append
    for a, b in zip(esquerda, direita):
        if a is None:
            append(False)
            continue
        texto = cell_str(a)
        append(texto != "" and texto == cell_str(b))
    return mascara


def _mapa_frota(frota: pd.DataFrame | None) -> dict[str, Any]:
    """PROCV(PREFIXO; FROTA!A:K; 11; 0): coluna A -> coluna K.

    O PROCV exato devolve a primeira ocorrência, então prefixo repetido
    não sobrescreve o anterior. A chave é comparável (15135 == '15135').
    """
    frota_por_prefixo: dict[str, Any] = {}
    if frota is None or frota.empty:
        return frota_por_prefixo
    if frota.shape[1] < 11:
        raise ValueError(
            "A aba FROTA precisa ter pelo menos 11 colunas "
            "(A = Prefixo e K = Frota)."
        )
    chave_prefixo = _chave_prefixo
    for prefixo, frota_valor in zip(
        frota.iloc[:, 0].tolist(),
        frota.iloc[:, 10].tolist(),
    ):
        prefixo_key = chave_prefixo(prefixo)
        if prefixo_key and prefixo_key not in frota_por_prefixo:
            frota_por_prefixo[prefixo_key] = frota_valor
    return frota_por_prefixo


def _proto_estilo(
    wb: Any,
    sample: Cell,
    cache_alinhamento: dict[int, int],
) -> tuple[bool, StyleArray, tuple[int, ...]]:
    """Estilo da linha modelo já centralizado, reutilizado por toda a coluna.

    Devolve `(tem_estilo, proto_para_celula_nova, ids)`.
    Célula que já existe no modelo não recebe o proto inteiro: preserva
    quotePrefix, pivotButton e o vínculo com estilo nomeado (`xfId`),
    que `_copy_style` também não sobrescreve.
    """
    estilo = sample._style
    tem_estilo = bool(sample.has_style)
    if estilo is None:
        fonte = preenchimento = borda = numfmt = protecao = alinhamento = 0
    else:
        fonte = int(estilo.fontId)
        preenchimento = int(estilo.fillId)
        borda = int(estilo.borderId)
        numfmt = int(estilo.numFmtId)
        protecao = int(estilo.protectionId)
        alinhamento = int(estilo.alignmentId)

    proto = StyleArray()
    proto.numFmtId = numfmt
    if tem_estilo:
        alinhamento = _id_alinhamento_central(wb, alinhamento, cache_alinhamento)
        proto.fontId = fonte
        proto.fillId = preenchimento
        proto.borderId = borda
        proto.protectionId = protecao
        proto.alignmentId = alinhamento
        ids: tuple[int, ...] = (
            fonte,
            preenchimento,
            borda,
            protecao,
            numfmt,
            alinhamento,
        )
    else:
        proto.alignmentId = _id_alinhamento_central(wb, 0, cache_alinhamento)
        ids = (numfmt,)
    return tem_estilo, proto, ids

_RE_SEQ = re.compile(r"(\d+)$")
def _completar_servicos(servicos: list[Any], base: str) -> list[Any]:
    """Preenche só as viagens sem serviço, com BASE_NN sem repetir código existente."""
    prefixo = f"{base.strip().upper()}_"
    usados = {
        _texto_servico(s).casefold() for s in servicos if _cell_str(s) != ""
    }
    maximo = 0
    for s in usados:
        if s.startswith(prefixo.casefold()):
            m = _RE_SEQ.search(s)
            if m:
                maximo = max(maximo, int(m.group(1)))
    resultado: list[Any] = []
    for s in servicos:
        if _cell_str(s) != "":
            resultado.append(s)
            continue
        while True:
            maximo += 1
            novo = f"{prefixo}{maximo:02d}"
            if novo.casefold() not in usados:
                break
        usados.add(novo.casefold())
        resultado.append(novo)
    return resultado



def build_cenario_excel(
    timetable: pd.DataFrame,
    modelo_path: str | Path | None = None,
    frota: pd.DataFrame | None = None,
    timetable_old: pd.DataFrame | None = None,
    inicio_vigencia: date | datetime | str | None = None,
    fim_vigencia: date | datetime | str | None = None,
    base_servico: str | None = None,
) -> bytes:
    """Monta o arquivo de cenário (modelo do OPT+z preenchido).

    Parâmetros novos (opcionais, não quebram quem já chama a função):

    inicio_vigencia / fim_vigencia
        Período informado pelo Planejamento Tático. Se dados, preenchem as
        colunas INI VIGÊNCIA e FIM VIGÊNCIA em todas as linhas.
    base_servico
        Número da empresa + sigla do cliente (ex.: "7AMB"). Só é usado para
        gerar SERVIÇO (ex.: 7AMB_16) quando a linha não tem Serviço nem na
        TIMETABLE antiga nem na nova. Sem isso, o campo fica como antes.
    """
    path = Path(modelo_path) if modelo_path else MODELO_CENARIO_PADRAO
    if not path.exists():
        raise FileNotFoundError(
            f"Modelo de cenário não encontrado: {path}"
        )

    ini_vig = _parse_data(inicio_vigencia)
    fim_vig = _parse_data(fim_vigencia)
    if ini_vig and fim_vig and fim_vig < ini_vig:
        raise ValueError(
            "FIM de vigência não pode ser anterior ao INÍCIO de vigência."
        )

    wb = load_workbook(path)
    ws = wb.active
    headers = _headers(ws)
    if not headers:
        raise ValueError("O modelo de cenário não tem cabeçalho na linha 2.")

    lookup = _source_lookup(timetable)
    indice = _IndiceColunas(lookup)
    cache_series = _CacheSeries(timetable)

    frota_por_prefixo = _mapa_frota(frota)

    # Localiza a coluna Prefixo na TIMETABLE.
    prefixo_source_col = None
    for col in timetable.columns:
        if _norm(col) == "prefixo":
            prefixo_source_col = col
            break

    sample_row = DATA_START_ROW
    last_template_row = ws.max_row or DATA_START_ROW

    local_rec_col_name = next(
        (name for name in headers if _is_local_rec(name)),
        None,
    )
    local_lib_col_name = next(
        (name for name in headers if _is_local_lib(name)),
        None,
    )
    origem_col_name = next(
        (name for name in headers if _norm(name) == "origem"),
        None,
    )
    destino_col_name = next(
        (name for name in headers if _norm(name) == "destino"),
        None,
    )
    frota_col_name = next(
        (name for name in headers if _norm(name) == "frota"),
        None,
    )
    servico_col_name = next(
        (name for name in headers if _is_servico(name)),
        None,
    )
    empresa_col_name = next(
        (name for name in headers if _norm(name) == "empresa"),
        None,
    )

    # SERVIÇO: planejado antes de escrever as linhas, porque um serviço
    # excluído afeta todas as viagens dele, não só a viagem alterada.
    plano_servicos = (
        planejar_servicos(timetable, timetable_old, servico_col_name)
        if servico_col_name is not None
        else []
    )
    servicos = [item["servico"] for item in plano_servicos]

    # Viagem que continua sem serviço e `base_servico` informado: gera a
    # chave primária do POP (Nº empresa & sigla cliente & "_" & sequência).
    if base_servico:
        servicos = _completar_servicos(servicos, base_servico)

    empresa_new_source_col = (
        indice.resolve(empresa_col_name) if empresa_col_name else None
    )
    empresa_old_source_col = None
    if empresa_col_name is not None and timetable_old is not None:
        empresa_old_source_col = resolve_source_column(
            empresa_col_name,
            _source_lookup(timetable_old),
        )

    n_rows = len(timetable)

    def _bruta(nome_cenario: str | None) -> list[Any]:
        if not nome_cenario or n_rows == 0:
            return [None] * n_rows
        origem = indice.resolve(nome_cenario)
        if origem is None:
            return [None] * n_rows
        return cache_series.lista(origem)

    local_rec_raw = _bruta(local_rec_col_name)
    local_lib_raw = _bruta(local_lib_col_name)
    origem_raw = _bruta(origem_col_name)
    destino_raw = _bruta(destino_col_name)
    tp_vals = [tp_for_local_rec(valor) for valor in local_rec_raw]
    do_rec_match = _mascaras_minuto(destino_raw, local_rec_raw)
    do_lib_match = _mascaras_minuto(origem_raw, local_lib_raw)

    # FROTA = PROCV(PREFIXO; FROTA!A:K; 11; 0)
    frota_vals = [None] * n_rows
    if prefixo_source_col is not None and frota_por_prefixo and n_rows:
        chave_prefixo = _chave_prefixo
        mapa = frota_por_prefixo
        for i, prefixo in enumerate(cache_series.lista(prefixo_source_col)):
            chave = chave_prefixo(prefixo)
            if chave in mapa:
                frota_vals[i] = mapa[chave]

    empresas: list[Any] = [None] * n_rows
    if n_rows and (empresa_new_source_col is not None or empresa_old_source_col is not None):
        novos = (
            cache_series.lista(empresa_new_source_col)
            if empresa_new_source_col is not None
            else None
        )
        antigos = (
            timetable_old[empresa_old_source_col].tolist()
            if (
                empresa_old_source_col is not None
                and timetable_old is not None
            )
            else None
        )
        n_old = len(antigos) if antigos is not None else 0
        normalizar = normalizar_empresa
        for i in range(n_rows):
            valor = normalizar(novos[i]) if novos is not None else None
            if valor is None and antigos is not None and i < n_old:
                valor = normalizar(antigos[i])
            empresas[i] = valor

    cache_alinhamento: dict[int, int] = {}
    colunas_gravadas: set[int] = set()
    colunas_data: list[int] = []

    # Estilo e valor padrão são lidos antes de apagar as linhas sobrando
    # do modelo. Apagar não desloca a linha amostra (as sobras ficam abaixo).
    planos: list[tuple[int, list[Any], bool, StyleArray, tuple[int, ...]]] = []
    for name, col_idx in headers.items():
        sample_cell = ws.cell(sample_row, col_idx)
        padrao = sample_cell.value
        tem_estilo, proto, ids = _proto_estilo(wb, sample_cell, cache_alinhamento)

        fonte_nome: str | None = None
        envolve_rec = envolve_lib = False

        if _is_etapa(name):
            kind = "etapa"
        elif _is_tp(name):
            kind = "tp"
        elif _is_tipo(name):
            kind = "tipo"
        elif _is_te(name) or _is_td(name):
            kind = "te_td"
        # INI / FIM VIGÊNCIA — período informado pelo Planejamento Tático.
        # Sem a data informada, a coluna segue o fluxo normal.
        elif ini_vig is not None and _is_ini_vigencia(name):
            kind = "ini_vig"
        elif fim_vig is not None and _is_fim_vigencia(name):
            kind = "fim_vig"
        else:
            # D.O. só vira 1 minuto quando origem/destino batem com o local.
            # Sem o bate-bola, a coluna segue o fluxo normal (frota, serviço,
            # empresa, TIMETABLE ou valor do modelo).
            envolve_rec = _is_do_rec(name)
            envolve_lib = _is_do_lib(name)
            if frota_col_name is not None and name == frota_col_name:
                kind = "frota"
            elif servico_col_name is not None and name == servico_col_name:
                kind = "servico"
            elif empresa_col_name is not None and name == empresa_col_name:
                kind = "empresa"
            else:
                fonte_nome = indice.resolve(name)
                kind = "source" if fonte_nome is not None else "default"

        if kind == "ini_vig":
            valores = [ini_vig] * n_rows
            colunas_data.append(col_idx)
        elif kind == "fim_vig":
            valores = [fim_vig] * n_rows
            colunas_data.append(col_idx)
        else:
            fonte = cache_series.lista(fonte_nome) if kind == "source" else None
            valores = _montar_valores(
                kind,
                n_rows,
                padrao,
                padrao,
                tp_vals,
                frota_vals,
                servicos,
                empresas,
                fonte,
                envolve_rec,
                envolve_lib,
                do_rec_match,
                do_lib_match,
            )

        planos.append((col_idx, valores, tem_estilo, proto, ids))
        colunas_gravadas.add(col_idx)

    target_last = DATA_START_ROW + n_rows - 1 if n_rows else DATA_START_ROW - 1
    if last_template_row > max(target_last, DATA_START_ROW - 1):
        ws.delete_rows(
            target_last + 1,
            last_template_row - target_last,
        )

    for col_idx, valores, tem_estilo, proto, ids in planos:
        _escrever_coluna(
            ws,
            wb,
            col_idx,
            valores,
            proto,
            tem_estilo,
            ids,
            cache_alinhamento,
        )

    # Vigência no formato DD/MM/AAAA (depois de gravar, pois gravar uma
    # data em célula General troca o formato para o padrão do openpyxl).
    for col_idx in colunas_data:
        _aplicar_formato_data(ws, col_idx, n_rows)

    # Cabeçalho, título e células fora das colunas do cenário.
    _centralizar_restantes(
        ws,
        DATA_START_ROW,
        target_last,
        colunas_gravadas,
    )

    out = BytesIO()
    wb.save(out)
    return out.getvalue()