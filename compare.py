"""
Compara a aba TIMETABLE de dois arquivos Excel.

Tipos de alterações de células:
- alterada: valor antigo != valor novo, ambos preenchidos
- adicionada: vazio -> valor
- removida: valor -> vazio

Também identifica:
- linhas adicionadas
- linhas removidas
- colunas exclusivas do arquivo antigo
- colunas exclusivas do arquivo novo
- colunas ocultas/visíveis
"""

from __future__ import annotations

from dataclasses import dataclass, field
from difflib import SequenceMatcher
from typing import Any

import numpy as np
import pandas as pd
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter


SHEET_NAME = "TIMETABLE"


# ============================================================
# UTILITÁRIOS
# ============================================================

def _cell_str(value: Any) -> str:
    """Converte o conteúdo de uma célula para texto comparável."""

    if value is None:
        return ""

    try:
        if pd.isna(value):
            return ""
    except Exception:
        pass

    if isinstance(value, pd.Timestamp):
        if value.hour or value.minute or value.second:
            return value.strftime("%Y-%m-%d %H:%M:%S")
        return value.strftime("%Y-%m-%d")

    text = str(value).strip()

    # Converte "1.0" para "1"
    if (
        text.endswith(".0")
        and text.replace(".", "", 1).replace("-", "", 1).isdigit()
    ):
        try:
            as_float = float(text)
            if as_float.is_integer():
                return str(int(as_float))
        except ValueError:
            pass

    return text


def _normalize_column_name(name: Any) -> str:
    """
    Normaliza o nome da coluna para comparação.

    Exemplo:
        " Teste " -> "teste"
        "TESTE"   -> "teste"
        "Teste  1" -> "teste 1"
    """

    text = str(name).strip()
    text = " ".join(text.split())
    return text.casefold()


# ============================================================
# COLUNAS
# ============================================================

@dataclass
class ColumnInfo:
    name: str
    hidden: bool = False

    @property
    def visibility(self) -> str:
        return "Oculta" if self.hidden else "Visível"


def _is_ghost_name(name: Any) -> bool:
    text = str(name).strip()
    lower = text.lower()

    return (
        text == ""
        or lower in {"nan", "none", "unnamed"}
        or lower.startswith("unnamed:")
        or lower.startswith("col_")
    )


def _drop_ghost_columns(df: pd.DataFrame) -> pd.DataFrame:
    keep = []
    for col in df.columns:
        if _is_ghost_name(col):
            continue
        keep.append(col)
    if not keep:
        return df.iloc[:, 0:0]
    return df[keep]


def _drop_blank_rows(df: pd.DataFrame) -> pd.DataFrame:
    """
    Remove linhas em que todas as células são vazias (após _cell_str).

    O `dropna(how="all")` só enxerga NaN. Linhas com apenas espaços,
    fórmulas que retornam "" ou conteúdo somente em colunas "fantasma"
    (removidas depois) só ficam vazias depois da limpeza, então precisam
    desta segunda passagem.
    """

    if df.empty:
        return df

    return df[(df != "").any(axis=1)]


def _unique_headers(names: list[Any]) -> list[str]:
    """
    Garante que nomes de colunas duplicados sejam únicos.

    Exemplo:
        Teste
        Teste
        Teste

    vira:

        Teste
        Teste_1
        Teste_2
    """

    result: list[str] = []
    counters: dict[str, int] = {}

    for raw_name in names:
        name = str(raw_name).strip()

        if name == "":
            name = "Coluna"

        if name not in counters:
            counters[name] = 0
            result.append(name)
        else:
            counters[name] += 1
            result.append(f"{name}_{counters[name]}")

    return result


# ============================================================
# CABEÇALHO / LEITURA DO EXCEL
# ============================================================

def detect_header_row(
    raw: pd.DataFrame,
    max_scan: int = 20,
) -> int:
    """
    Detecta a linha do cabeçalho.

    Retorna índice zero-based.
    """

    if raw.empty:
        return 0

    scan = min(max_scan, len(raw))

    best_row = 0
    best_score = -1

    for row_idx in range(scan):
        row = raw.iloc[row_idx]

        values = [
            _cell_str(value)
            for value in row.tolist()
            if _cell_str(value) != ""
        ]

        if not values:
            continue

        # Quanto mais células preenchidas, maior a chance de ser cabeçalho.
        unique_values = len(set(values))
        score = len(values) * 10 + unique_values

        if score > best_score:
            best_score = score
            best_row = row_idx

    return best_row


def normalize_frame(df: pd.DataFrame) -> pd.DataFrame:
    """Normaliza um DataFrame já carregado (testes e comparações manuais)."""
    out = df.copy()
    out.columns = _unique_headers(list(out.columns))
    out = out.dropna(how="all")
    for col in out.columns:
        out[col] = out[col].map(_cell_str)
    out = _drop_ghost_columns(out)
    out = _drop_blank_rows(out)
    return out.reset_index(drop=True)


def _frame_from_raw(
    raw: pd.DataFrame,
    header_idx: int,
) -> pd.DataFrame:

    if raw.empty:
        return pd.DataFrame()

    headers = _unique_headers(
        raw.iloc[header_idx].tolist()
    )

    data = raw.iloc[header_idx + 1:].copy()
    data.columns = headers
    data = data.dropna(how="all")

    for col in data.columns:
        data[col] = data[col].map(_cell_str)

    data = _drop_ghost_columns(data)
    data = _drop_blank_rows(data)

    return data.reset_index(drop=True)


def get_column_visibility(
    path_or_buffer,
    sheet_name: str,
) -> dict[str, bool]:
    """
    Retorna:
        {
            "Teste": False,
            "Coluna X": True
        }
    """

    try:
        if hasattr(path_or_buffer, "seek"):
            path_or_buffer.seek(0)

        wb = load_workbook(
            path_or_buffer,
            read_only=True,
            data_only=True,
            keep_links=False,
        )

        if sheet_name not in wb.sheetnames:
            wb.close()
            return {}

        ws = wb[sheet_name]

        max_col = ws.max_column or 1
        max_scan = min(ws.max_row or 1, 20)

        raw_rows = []

        for row in range(1, max_scan + 1):
            raw_rows.append(
                [
                    ws.cell(row, col).value
                    for col in range(1, max_col + 1)
                ]
            )

        raw = pd.DataFrame(raw_rows)

        header_idx = detect_header_row(raw)
        header_excel_row = header_idx + 1

        visibility: dict[str, bool] = {}

        original_headers = _unique_headers(
            raw.iloc[header_idx].tolist()
        )

        for col_idx, name in enumerate(
            original_headers,
            start=1,
        ):
            if _is_ghost_name(name):
                continue

            letter = get_column_letter(col_idx)

            visibility[name] = (
                ws.column_dimensions[letter].hidden is True
            )

        wb.close()
        return visibility

    except Exception:
        return {}


def _read_sheet_raw(path_or_buffer, sheet_name: str) -> tuple[pd.DataFrame, str]:
    last_error: Exception | None = None
    sheets = None

    for engine in ("calamine", None):
        try:
            if hasattr(path_or_buffer, "seek"):
                path_or_buffer.seek(0)
            kwargs: dict[str, Any] = {"sheet_name": None, "header": None}
            if engine:
                kwargs["engine"] = engine
            sheets = pd.read_excel(path_or_buffer, **kwargs)
            if isinstance(sheets, dict):
                break
        except Exception as exc:
            last_error = exc
            sheets = None

    if not isinstance(sheets, dict):
        raise ValueError(
            f"Não foi possível ler a aba '{sheet_name}': {last_error}"
        ) from last_error

    if sheet_name not in sheets:
        normalized = {
            str(name).strip().casefold(): name
            for name in sheets
        }
        found = normalized.get(str(sheet_name).strip().casefold())
        if found is None:
            raise ValueError(
                f"Aba '{sheet_name}' não encontrada. "
                f"Abas disponíveis: {', '.join(str(n) for n in sheets)}"
            )
        sheet_name = found

    return sheets[sheet_name], sheet_name


def load_timetable(
    path_or_buffer,
    sheet_name: str = SHEET_NAME,
    include_visibility: bool = False,
) -> pd.DataFrame:
    """Carrega a aba TIMETABLE."""

    try:
        raw, sheet_name = _read_sheet_raw(path_or_buffer, sheet_name)
    except ValueError:
        raise
    except Exception as exc:
        raise ValueError(
            f"Não foi possível ler a aba '{sheet_name}': {exc}"
        ) from exc

    header_idx = detect_header_row(raw)
    df = _frame_from_raw(raw, header_idx)
    df.attrs["header_row"] = header_idx + 1
    df.attrs["column_visibility"] = {}

    if include_visibility:
        try:
            if hasattr(path_or_buffer, "seek"):
                path_or_buffer.seek(0)
            df.attrs["column_visibility"] = get_column_visibility(
                path_or_buffer,
                sheet_name,
            )
        except Exception:
            df.attrs["column_visibility"] = {}

    return df


# ============================================================
# ALTERAÇÃO DE CÉLULA
# ============================================================

@dataclass
class CellChange:
    """
    Representa uma alteração de célula.

    row:
        posição da linha no DataFrame, começando em 0.

    column:
        nome da coluna.

    old:
        valor antigo.

    new:
        valor novo.

    change_type:
        "alterada"
        "adicionada"
        "removida"
    """

    row: int
    column: str
    old: str
    new: str
    change_type: str = "alterada"


# ============================================================
# RESULTADO
# ============================================================

@dataclass
class CompareResult:

    added_rows: pd.DataFrame
    removed_rows: pd.DataFrame

    modified: list[CellChange] = field(
        default_factory=list
    )

    added_cells: list[CellChange] = field(
        default_factory=list
    )

    removed_cells: list[CellChange] = field(
        default_factory=list
    )

    extra_columns_old: list[ColumnInfo] = field(
        default_factory=list
    )

    extra_columns_new: list[ColumnInfo] = field(
        default_factory=list
    )

    # Sequência visual do alinhamento: ("match"|"removed"|"added", old_idx, new_idx)
    alignment: list[tuple[str, int | None, int | None]] = field(
        default_factory=list
    )

    @property
    def all_cell_changes(self) -> list[CellChange]:
        return (
            self.modified
            + self.added_cells
            + self.removed_cells
        )

    @property
    def has_changes(self) -> bool:
        return bool(
            self.modified
            or self.added_cells
            or self.removed_cells
            or not self.added_rows.empty
            or not self.removed_rows.empty
            or self.extra_columns_old
            or self.extra_columns_new
        )

    def modified_frame(self) -> pd.DataFrame:

        rows = []

        for change in self.modified:
            rows.append(
                {
                    "linha": change.row + 1,
                    "coluna": change.column,
                    "tipo": "Alterada",
                    "valor antigo": change.old,
                    "valor novo": change.new,
                }
            )

        for change in self.added_cells:
            rows.append(
                {
                    "linha": change.row + 1,
                    "coluna": change.column,
                    "tipo": "Adicionada",
                    "valor antigo": change.old,
                    "valor novo": change.new,
                }
            )

        for change in self.removed_cells:
            rows.append(
                {
                    "linha": change.row + 1,
                    "coluna": change.column,
                    "tipo": "Removida",
                    "valor antigo": change.old,
                    "valor novo": change.new,
                }
            )

        return pd.DataFrame(rows)


# ============================================================
# COLUNAS EXCLUSIVAS
# ============================================================

def _column_info(
    df: pd.DataFrame,
    column_name: str,
) -> ColumnInfo:

    visibility = df.attrs.get(
        "column_visibility",
        {},
    )

    hidden = bool(
        visibility.get(column_name, False)
    )

    return ColumnInfo(
        name=column_name,
        hidden=hidden,
    )


def _extra_columns(
    old: pd.DataFrame,
    new: pd.DataFrame,
) -> tuple[list[ColumnInfo], list[ColumnInfo]]:

    old_map = {
        _normalize_column_name(c): c
        for c in old.columns
    }

    new_map = {
        _normalize_column_name(c): c
        for c in new.columns
    }

    old_only = []

    for normalized, original in old_map.items():
        if normalized not in new_map:
            old_only.append(
                _column_info(old, original)
            )

    new_only = []

    for normalized, original in new_map.items():
        if normalized not in old_map:
            new_only.append(
                _column_info(new, original)
            )

    return old_only, new_only


# ============================================================
# COMPARAÇÃO COM ALINHAMENTO DE LINHAS
# ============================================================

# Similaridade mínima (0 a 1) para duas linhas serem consideradas "a mesma
# linha, editada". Abaixo disso, viram uma linha removida + uma adicionada.
ROW_MATCH_THRESHOLD = 0.3

# Limite de (linhas antigas x linhas novas) por bloco alterado para usar o
# pareamento por similaridade. Acima disso, cai no pareamento por ordem.
MAX_BLOCK_CELLS = 4_000_000


def _similarity_matrix(
    old_block: list[tuple],
    new_block: list[tuple],
) -> np.ndarray:
    """
    Matriz n x m com a similaridade (0 a 1) entre cada linha antiga e cada
    linha nova: fração de células preenchidas (em pelo menos uma das duas
    linhas) que são iguais.
    """

    n, m = len(old_block), len(new_block)
    k = len(old_block[0]) if n else 0

    if k == 0:
        return np.ones((n, m))

    vocab: dict[str, int] = {"": 0}

    def encode(rows: list[tuple]) -> np.ndarray:
        return np.array(
            [[vocab.setdefault(v, len(vocab)) for v in row] for row in rows],
            dtype=np.int64,
        ).reshape(len(rows), k)

    old_codes = encode(old_block)
    new_codes = encode(new_block)

    equal = np.zeros((n, m))
    total = np.zeros((n, m))

    for c in range(k):
        o = old_codes[:, c][:, None]
        w = new_codes[:, c][None, :]
        either = (o != 0) | (w != 0)
        total += either
        equal += (o == w) & either

    return np.where(total > 0, equal / np.maximum(total, 1), 1.0)


def _align_block(
    sim: np.ndarray,
    threshold: float = ROW_MATCH_THRESHOLD,
) -> tuple[
    list[tuple[int, int]],
    list[int],
    list[int],
    list[tuple[str, int | None, int | None]],
]:
    """
    Alinha duas sequências de linhas maximizando a similaridade total
    (programação dinâmica, estilo Needleman-Wunsch).

    Retorna (pares, removidas_old, adicionadas_new, ops), índices relativos ao bloco.
    ops está na ordem visual (topo -> baixo).
    """

    n, m = sim.shape
    s = sim.tolist()

    dp = [[0.0] * (m + 1) for _ in range(n + 1)]

    for a in range(1, n + 1):
        prev = dp[a - 1]
        row = dp[a]
        srow = s[a - 1]
        for b in range(1, m + 1):
            best = prev[b] if prev[b] >= row[b - 1] else row[b - 1]
            sc = srow[b - 1]
            if sc >= threshold:
                diag = prev[b - 1] + sc
                if diag > best:
                    best = diag
            row[b] = best

    ops: list[tuple[str, int | None, int | None]] = []

    a, b = n, m
    while a > 0 and b > 0:
        sc = s[a - 1][b - 1]
        if sc >= threshold and abs(dp[a][b] - (dp[a - 1][b - 1] + sc)) < 1e-9:
            ops.append(("match", a - 1, b - 1))
            a -= 1
            b -= 1
        elif abs(dp[a][b] - dp[a - 1][b]) < 1e-9:
            ops.append(("removed", a - 1, None))
            a -= 1
        else:
            ops.append(("added", None, b - 1))
            b -= 1

    while a > 0:
        ops.append(("removed", a - 1, None))
        a -= 1
    while b > 0:
        ops.append(("added", None, b - 1))
        b -= 1

    ops.reverse()

    pairs = [(i, j) for t, i, j in ops if t == "match" and i is not None and j is not None]
    removed = [i for t, i, _ in ops if t == "removed" and i is not None]
    added = [j for t, _, j in ops if t == "added" and j is not None]

    return pairs, removed, added, ops


def compare_positional(
    old: pd.DataFrame,
    new: pd.DataFrame,
) -> CompareResult:
    """
    Compara duas planilhas alinhando as linhas (como um diff).

    Se uma linha for removida/inserida no meio da planilha, as demais
    linhas continuam casando corretamente, em vez de tudo "deslocar".

    Convenção dos índices (base 0) nos resultados:
    - células alteradas/adicionadas: índice da linha no arquivo NOVO
    - células removidas: índice da linha no arquivo ANTIGO
    - added_rows / removed_rows: "_linha_excel" segue a mesma regra
    """

    old = old.reset_index(drop=True)
    new = new.reset_index(drop=True)

    old_only_cols, new_only_cols = _extra_columns(old, new)

    old_map = {_normalize_column_name(c): c for c in old.columns}
    new_map = {_normalize_column_name(c): c for c in new.columns}

    shared = [
        (old_map[key], new_map[key])
        for key in old_map
        if key in new_map
    ]

    # --------------------------------------------------------
    # 1) Linhas como tuplas de texto (apenas colunas em comum)
    # --------------------------------------------------------

    if shared:
        old_rows = list(
            zip(*[old[oc].map(_cell_str).tolist() for oc, _ in shared])
        )
        new_rows = list(
            zip(*[new[nc].map(_cell_str).tolist() for _, nc in shared])
        )
    else:
        old_rows = [()] * len(old)
        new_rows = [()] * len(new)

    # --------------------------------------------------------
    # 2) Alinhamento das linhas
    # --------------------------------------------------------

    matcher = SequenceMatcher(None, old_rows, new_rows, autojunk=False)

    alignment: list[tuple[str, int | None, int | None]] = []
    matched_pairs: list[tuple[int, int]] = []   # (idx_old, idx_new)
    diff_pairs: list[tuple[int, int]] = []      # pares que precisam de comparação célula a célula
    removed_idx: list[int] = []
    added_idx: list[int] = []

    for tag, i1, i2, j1, j2 in matcher.get_opcodes():

        if tag == "equal":
            for i, j in zip(range(i1, i2), range(j1, j2)):
                alignment.append(("match", i, j))
                matched_pairs.append((i, j))

        elif tag == "delete":
            for i in range(i1, i2):
                alignment.append(("removed", i, None))
                removed_idx.append(i)

        elif tag == "insert":
            for j in range(j1, j2):
                alignment.append(("added", None, j))
                added_idx.append(j)

        else:  # replace
            n_old, n_new = i2 - i1, j2 - j1

            if shared and n_old * n_new <= MAX_BLOCK_CELLS:
                # Pareia por similaridade: sobrevive a renumeração, linhas
                # removidas/inseridas dentro do bloco, etc.
                sim = _similarity_matrix(old_rows[i1:i2], new_rows[j1:j2])
                rel_pairs, rel_removed, rel_added, rel_ops = _align_block(sim)

                pairs = [(i1 + a, j1 + b) for a, b in rel_pairs]
                removed_idx.extend(i1 + a for a in rel_removed)
                added_idx.extend(j1 + b for b in rel_added)
                for t, a, b in rel_ops:
                    alignment.append((
                        t,
                        i1 + a if a is not None else None,
                        j1 + b if b is not None else None,
                    ))
            else:
                n = min(n_old, n_new)
                pairs = list(zip(range(i1, i1 + n), range(j1, j1 + n)))
                removed_idx.extend(range(i1 + n, i2))
                added_idx.extend(range(j1 + n, j2))
                for k in range(n):
                    alignment.append(("match", i1 + k, j1 + k))
                for i in range(i1 + n, i2):
                    alignment.append(("removed", i, None))
                for j in range(j1 + n, j2):
                    alignment.append(("added", None, j))

            matched_pairs.extend(pairs)
            diff_pairs.extend(pairs)

    # --------------------------------------------------------
    # 3) Linhas adicionadas / removidas
    # --------------------------------------------------------

    added_rows = pd.DataFrame()
    if added_idx:
        added_rows = new.iloc[added_idx].copy()
        added_rows.insert(0, "_linha_excel", [j + 1 for j in added_idx])

    removed_rows = pd.DataFrame()
    if removed_idx:
        removed_rows = old.iloc[removed_idx].copy()
        removed_rows.insert(0, "_linha_excel", [i + 1 for i in removed_idx])

    modified: list[CellChange] = []
    added_cells: list[CellChange] = []
    removed_cells: list[CellChange] = []

    # --------------------------------------------------------
    # 4) Células das linhas pareadas com diferença (replace)
    # --------------------------------------------------------

    for i, j in diff_pairs:
        for k, (old_col, new_col) in enumerate(shared):

            old_value = old_rows[i][k]
            new_value = new_rows[j][k]

            if old_value == new_value:
                continue

            if old_value == "" and new_value != "":
                added_cells.append(
                    CellChange(j, new_col, old_value, new_value, "adicionada")
                )
            elif old_value != "" and new_value == "":
                removed_cells.append(
                    CellChange(i, old_col, old_value, new_value, "removida")
                )
            else:
                modified.append(
                    CellChange(j, new_col, old_value, new_value, "alterada")
                )

    # --------------------------------------------------------
    # 5) Colunas exclusivas (somente em linhas pareadas)
    # --------------------------------------------------------

    for key, new_col in new_map.items():
        if key in old_map:
            continue

        values = new[new_col].map(_cell_str).tolist()

        for _, j in matched_pairs:
            if values[j] != "":
                added_cells.append(
                    CellChange(j, new_col, "", values[j], "adicionada")
                )

    for key, old_col in old_map.items():
        if key in new_map:
            continue

        values = old[old_col].map(_cell_str).tolist()

        for i, _ in matched_pairs:
            if values[i] != "":
                removed_cells.append(
                    CellChange(i, old_col, values[i], "", "removida")
                )

    return CompareResult(
        added_rows=added_rows.reset_index(drop=True),
        removed_rows=removed_rows.reset_index(drop=True),
        modified=modified,
        added_cells=added_cells,
        removed_cells=removed_cells,
        extra_columns_old=old_only_cols,
        extra_columns_new=new_only_cols,
        alignment=alignment,
    )


def kept_timetables(
    old: pd.DataFrame,
    new: pd.DataFrame,
    result: CompareResult,
    include_added: bool = True,
) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Linhas do cenário na ordem da comparação.

    Retorna (novo_mantido, antigo_alinhado): o antigo fica na mesma
    posição do novo, para Serviço/Empresa por posição no cenário.

    Inclui as linhas pareadas e, com `include_added=True`, também as
    linhas adicionadas no novo. Para elas, a linha "antiga" alinhada
    é vazia (não existe equivalente), o que permite ao cenário
    identificar que são linhas novas.
    """

    pairs: list[tuple[int | None, int]] = []

    for kind, i, j in result.alignment:
        if kind == "match" and i is not None and j is not None:
            pairs.append((i, j))
        elif include_added and kind == "added" and j is not None:
            pairs.append((None, j))

    if not pairs:
        return new.iloc[0:0].copy(), old.iloc[0:0].copy()

    new_idx = [j for _, j in pairs]
    new_kept = new.iloc[new_idx].reset_index(drop=True)

    empty_old = {col: "" for col in old.columns}
    old_rows = [
        old.iloc[i].to_dict() if i is not None else dict(empty_old)
        for i, _ in pairs
    ]
    old_kept = pd.DataFrame(old_rows, columns=old.columns)

    return new_kept, old_kept


def _project_row(
    row: pd.Series,
    source_columns: pd.Index,
    target_columns: pd.Index,
) -> dict[str, Any]:
    source_map = {
        _normalize_column_name(col): col
        for col in source_columns
    }
    projected: dict[str, Any] = {}
    for target in target_columns:
        source = source_map.get(_normalize_column_name(target))
        projected[target] = row[source] if source is not None else ""
    return projected


def build_aligned_preview(
    old: pd.DataFrame,
    new: pd.DataFrame,
    result: CompareResult,
) -> tuple[pd.DataFrame, pd.DataFrame, list[str]]:
    """Monta as duas prévias com o mesmo número de linhas.

    Linhas excluídas do novo entram na prévia Nova (conteúdo do antigo)
    para ficar na mesma posição da prévia Antiga.
    """

    old = old.reset_index(drop=True)
    new = new.reset_index(drop=True)

    alignment = result.alignment
    if not alignment:
        return old, new, ["match"] * max(len(old), len(new))

    old_rows: list[dict[str, Any]] = []
    new_rows: list[dict[str, Any]] = []
    kinds: list[str] = []

    empty_old = {col: "" for col in old.columns}
    empty_new = {col: "" for col in new.columns}

    for kind, old_idx, new_idx in alignment:
        kinds.append(kind)

        if kind == "match":
            old_rows.append(old.iloc[old_idx].to_dict())
            new_rows.append(new.iloc[new_idx].to_dict())
        elif kind == "removed":
            old_row = old.iloc[old_idx]
            old_rows.append(old_row.to_dict())
            new_rows.append(
                _project_row(old_row, old.columns, new.columns)
            )
        else:  # added
            old_rows.append(dict(empty_old))
            new_rows.append(new.iloc[new_idx].to_dict())

    return (
        pd.DataFrame(old_rows, columns=old.columns),
        pd.DataFrame(new_rows, columns=new.columns),
        kinds,
    )