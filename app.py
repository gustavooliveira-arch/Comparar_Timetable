import io
from pathlib import Path
import streamlit as st
import pandas as pd
from pandas.api.types import (
    is_categorical_dtype,
    is_datetime64_any_dtype,
    is_numeric_dtype,
    is_object_dtype,
)

from compare import (
    SHEET_NAME,
    build_aligned_preview,
    compare_positional,
    kept_timetables,
    load_timetable,
)

from export import (
    build_diff_only_excel,
    build_updated_excel,
)
from cenario import build_cenario_excel, _linhas_alteradas

# ============================================================
# CONFIGURAÇÃO
# ============================================================

st.set_page_config(
    page_title="Comparar TIMETABLE",
    page_icon=str(Path(__file__).parent / "icone.png"),
    layout="wide",
)

# Remove o ícone de âncora/link dos títulos
# e deixa o spinner sem fundo (evita o "quadrado" durante
# o carregamento das planilhas)
st.markdown(
    """
    <style>
    /* Remove o ícone de âncora/link de TODOS os títulos */
    h1 a, h2 a, h3 a, h4 a, h5 a, h6 a,
    [data-testid="stHeaderActionElements"],
    [data-testid="stHeadingActionElements"] {
        display: none !important;
    }

    /* Spinner sem fundo */
    div[data-testid="stSpinner"],
    div[data-testid="stSpinner"] > div {
        background: transparent !important;
        background-color: transparent !important;
        box-shadow: none !important;
        border: none !important;
    }

    /* ======================================================
       TEMA FORÇADO
       fundo = #0e1117 | divs = #262730 | letras = #fafafa
       ====================================================== */

    :root {
        color-scheme: dark;
    }

    /* Fundo da página e cor das letras */
    .stApp,
    [data-testid="stAppViewContainer"],
    [data-testid="stHeader"] {
        background-color: #0e1117 !important;
        color: #fafafa !important;
    }

    /* Centraliza todos os títulos e cabeçalhos de seção */
    .stApp h1, .stApp h2, .stApp h3,
    .stApp h4, .stApp h5, .stApp h6 {
        text-align: center !important;
    }

    /* Textos */
    .stApp label,
    .stApp p,
    [data-testid="stMarkdownContainer"],
    [data-testid="stCaptionContainer"],
    [data-testid="stMetricLabel"],
    [data-testid="stMetricValue"] {
        color: #fafafa !important;
    }

    /* Fundo das divs / elementos de apoio */
    [data-testid="stSidebar"],
    [data-testid="stExpander"],
    [data-testid="stFileUploaderDropzone"],
    [data-testid="stTextInput"] input,
    [data-testid="stMultiSelect"] > div,
    [data-testid="stSelectbox"] > div > div,
    [data-testid="stNumberInput"] input,
    [data-testid="stDateInput"] input,
    [data-testid="stBaseButton-secondary"],
    [data-testid="stBaseButton-secondaryFormSubmit"] {
        background-color: #262730 !important;
        color: #fafafa !important;
    }

   /* Centralizar cabeçalhos dos DataFrames */
    [data-testid="stDataFrame"] [role="columnheader"] {
        display: flex !important;
        justify-content: center !important;
        align-items: center !important;
        text-align: center !important;
    }
    
    /* Centralizar o texto dentro dos cabeçalhos */
    [data-testid="stDataFrame"] [role="columnheader"] div {
        justify-content: center !important;
        text-align: center !important;
        width: 100% !important;
    }

    /* Fundo do corpo das tabelas */
   [data-testid="stDataFrame"] tbody tr td {
     background-color: #0e1117 !important;
     color: #fafafa !important;
    } 

    /* ======================================================
       BOTÃO COMPARAR — cor #3275fa
       (restrito à key "btn_comparar" para não afetar os
       demais botões primários)
       ====================================================== */

    .st-key-btn_comparar button {
        background-color: #3275fa !important;
        border-color: #3275fa !important;
        color: #ffffff !important;
    }

    .st-key-btn_comparar button:hover,
    .st-key-btn_comparar button:focus:not(:active) {
        background-color: #2a64d6 !important;
        border-color: #2a64d6 !important;
        color: #ffffff !important;
    }

    .st-key-btn_comparar button:active {
        background-color: #2255b8 !important;
        border-color: #2255b8 !important;
        color: #ffffff !important;
    }

    /* Abas do resultado: botões vermelhos com cantos arredondados */
        [data-testid="stTabs"] [data-testid="stTab"] {
        flex: 1 1 0 !important;             /* divide a largura por igual */
        display: flex !important;
        justify-content: center !important; /* centro horizontal */
        align-items: center !important;     /* centro vertical */
        height: 2.75rem !important;
        padding: 0 1.15rem !important;
        background-color: #e53935 !important;
        border: none !important;
        border-radius: 8px !important;      /* antes era 25px */
    }

    [data-testid="stTabs"] [data-testid="stTab"] p {
        color: #ffffff !important;
        margin: 0 !important;
        line-height: 1 !important;
    }

    /* Remove a linha cinza e o sublinhado da aba selecionada */
    [data-testid="stTabs"] [role="tablist"]::after,
    [data-testid="stTabs"] .react-aria-SelectionIndicator,
    [data-testid="stTabs"] [data-baseweb="tab-highlight"],
    [data-testid="stTabs"] [data-baseweb="tab-border"] {
        display: none !important;
    }

    [data-testid="stTabs"] [data-testid="stTab"] {
        background-color: #e53935 !important;
        border: none !important;
        border-radius: 12px !important;
        padding: 0 1.15rem !important;
    }

    [data-testid="stTabs"] [data-testid="stTab"] p {
        color: #ffffff !important;
    }

    [data-testid="stTabs"] [data-testid="stTab"]:hover {
        background-color: #c62828 !important;
    }

    [data-testid="stTabs"] [data-testid="stTab"][aria-selected="true"] {
        background-color: #b71c1c !important;
        
    }

    </style>
    """,
    unsafe_allow_html=True,
)

st.title("Comparar TIMETABLE")
st.write("")
# ============================================================
# UPLOAD DOS ARQUIVOS
# ============================================================

col_old, col_new = st.columns(2)

with col_old:
    file_old = st.file_uploader(
        "Arquivo antigo",
        type=["xlsx", "xls"],
        key="old",
    )

with col_new:
    file_new = st.file_uploader(
        "Arquivo novo",
        type=["xlsx", "xls"],
        key="new",
    )

# ============================================================
# ABA
# ============================================================

sheet = SHEET_NAME

# ============================================================
# VERIFICAÇÃO DOS UPLOADS
# ============================================================

if not file_old or not file_new:
    st.session_state.pop("compare", None)
    st.stop()

arquivos_atuais = (file_old.file_id, file_new.file_id)

if st.session_state.get("arquivos_ids") != arquivos_atuais:
    for chave in (
        "compare",
        "cenario_bytes",
        "cenario_error",
        "preview_old",
        "preview_new",
        "_excel_cache_key",
        "_style_cache_key",
    ):
        st.session_state.pop(chave, None)

    st.session_state.arquivos_ids = arquivos_atuais
# ============================================================
# CARREGAMENTO (com cache)
#
# Sem cache, `load_timetable` reprocessava os dois arquivos Excel
# inteiros a CADA interação da página (zoom, seleção de célula etc.),
# porque o Streamlit reexecuta o script do início a cada rerun.
#
# `st.cache_data` guarda o resultado por conteúdo (hash dos bytes +
# nome da aba), então o parsing do Excel só roda de novo se o
# arquivo ou a aba realmente mudarem.
# ============================================================


@st.cache_data(show_spinner="Lendo planilha...")
def _carregar_timetable_cache(conteudo: bytes, sheet_name: str):
    return load_timetable(
        io.BytesIO(conteudo),
        sheet_name=sheet_name,
    )


@st.cache_data(show_spinner="Lendo aba FROTA...")
def _carregar_frota_cache(conteudo: bytes):
    """Aba FROTA (sem cabeçalho) do arquivo novo.

    Cachead pelos bytes do arquivo: sem isso, o Excel inteiro era
    reparsed a CADA interação da página (zoom, clique numa célula
    da prévia), deixando a navegação lenta para arquivos grandes.
    """
    return pd.read_excel(
        io.BytesIO(conteudo),
        sheet_name="FROTA",
        header=None,
    )


file_old.seek(0)
file_new.seek(0)

try:
    df_old = _carregar_timetable_cache(
        file_old.getvalue(),
        sheet,
    )

    df_new = _carregar_timetable_cache(
        file_new.getvalue(),
        sheet,
    )

    # A aba FROTA também vem do arquivo novo.
    # Não alteramos df_new: ele continua sendo a TIMETABLE usada
    # na comparação e na prévia.
    df_FROTA = _carregar_frota_cache(
        file_new.getvalue(),
    )

except Exception as exc:
    st.error(str(exc))
    st.stop()

# ============================================================
# INFORMAÇÕES DOS ARQUIVOS
# ============================================================

st.success(
    f"Arquivo Antigo: "
    f"{len(df_old)} linhas × "
    f"{len(df_old.columns)} colunas  ·  "
    f"Arquivo Novo: "
    f"{len(df_new)} linhas × "
    f"{len(df_new.columns)} colunas"
)

# ============================================================
# UTILITÁRIOS
# ============================================================

# Cor base das células das tabelas de prévia (fundo e texto).
CSS_BASE = "background-color: #0e1117; color: #fafafa;"


def normalize_column_name(name):
    return str(name).strip().casefold()


def _estilo_fundo_padrao(df):
    """Fundo #0e1117 e texto #fafafa em todas as células do DataFrame."""
    return df.style.set_properties(
        **{
            "background-color": "#0e1117",
            "color": "#fafafa",
        }
    )


def destacar_diferencas_novo(df, result, kinds=None):
    """
    Destaca diferenças somente no arquivo NOVO.

    Cores:
    Base     = #0e1117 (células sem diferença)
    Amarelo  = célula alterada
    Verde    = célula adicionada / linha nova
    Vermelho = célula removida / linha excluída (alinhada)
    """
    df_view = df.copy()

    # Todas as células começam com a cor base; os destaques
    # abaixo sobrescrevem só as células que mudaram.
    estilos = pd.DataFrame(
        CSS_BASE,
        index=df_view.index,
        columns=df_view.columns,
    )

    new_to_preview = {}
    old_to_preview = {}
    if result.alignment:
        for preview_i, (kind, old_idx, new_idx) in enumerate(result.alignment):
            if new_idx is not None:
                new_to_preview[new_idx] = preview_i
            if old_idx is not None:
                old_to_preview[old_idx] = preview_i

    def _pintar(linha, coluna, css):
        if linha in df_view.index and coluna in df_view.columns:
            estilos.loc[linha, coluna] = css

    css_alterado = "background-color: #ffb84f;color: #000000;"
    css_adicionado = "background-color: #4ac58a;color: #000000;"
    css_removido = "background-color: #d83c61;color: #000000;"

    # =========================================
    # CÉLULAS ALTERADAS
    # =========================================
    for change in result.modified:
        linha = new_to_preview.get(change.row, change.row)
        _pintar(linha, change.column, css_alterado)

    # =========================================
    # CÉLULAS ADICIONADAS
    # =========================================
    for change in result.added_cells:
        linha = new_to_preview.get(change.row, change.row)
        _pintar(linha, change.column, css_adicionado)

    # =========================================
    # CÉLULAS REMOVIDAS
    # =========================================
    for change in result.removed_cells:
        linha = old_to_preview.get(change.row, change.row)
        coluna = change.column
        if coluna not in df_view.columns:
            alvo = str(coluna).strip().casefold()
            for nome in df_view.columns:
                if str(nome).strip().casefold() == alvo:
                    coluna = nome
                    break
        _pintar(linha, coluna, css_removido)

    # =========================================
    # LINHAS NOVAS / EXCLUÍDAS (prévia alinhada)
    # =========================================
    if kinds is not None:
        for linha, kind in enumerate(kinds):
            if linha not in df_view.index:
                continue
            if kind == "added":
                for coluna in df_view.columns:
                    estilos.loc[linha, coluna] = css_adicionado
            elif kind == "removed":
                for coluna in df_view.columns:
                    estilos.loc[linha, coluna] = css_removido
    else:
        for _, _, new_idx in (
                (k, o, n)
                for k, o, n in result.alignment
                if k == "added" and n is not None
        ):
            if new_idx in df_view.index:
                for coluna in df_view.columns:
                    estilos.loc[new_idx, coluna] = css_adicionado

    return df_view.style.apply(
        lambda _: estilos,
        axis=None,
    )


def _coluna_correspondente(coluna, origem, destino):
    if coluna in destino.columns:
        return coluna

    alvo = normalize_column_name(coluna)

    for nome in destino.columns:
        if normalize_column_name(nome) == alvo:
            return nome

    origem_cols = list(origem.columns)
    destino_cols = list(destino.columns)

    if coluna in origem_cols:
        indice = origem_cols.index(coluna)
        if indice < len(destino_cols):
            return destino_cols[indice]

    return None


def _montar_mapa_colunas(origem, destino):
    """Pré-computa a coluna correspondente em `destino` para cada
    coluna de `origem` (mesmo nome, nome normalizado ou mesma
    posição).

    Mesmo comportamento de `_coluna_correspondente`, mas calculado
    UMA VEZ por comparação. Sem isso, cada clique numa célula da
    prévia refazia esse mapeamento (análise de nomes + busca linear)
    para sincronizar a seleção na outra planilha.
    """
    destino_set = set(destino.columns)
    dest_norm = {
        normalize_column_name(n): n
        for n in destino.columns
    }
    destino_list = list(destino.columns)
    origem_list = list(origem.columns)

    mapa = {}

    for i, col in enumerate(origem_list):
        if col in destino_set:
            mapa[col] = col
            continue

        norm = normalize_column_name(col)

        if norm in dest_norm:
            mapa[col] = dest_norm[norm]
        elif i < len(destino_list):
            mapa[col] = destino_list[i]
        else:
            mapa[col] = None

    return mapa


def _linha_correspondente(linha, origem, destino):
    if linha is None or linha < 0 or linha >= len(origem):
        return None

    if linha < len(destino):
        return linha

    return None


def _celula_correspondente(celula, origem, destino, col_map=None):
    if not celula or len(celula) != 2:
        return None

    linha, coluna = celula[0], celula[1]

    if col_map is not None:
        coluna_dest = col_map.get(coluna)
    else:
        coluna_dest = _coluna_correspondente(coluna, origem, destino)

    linha_dest = _linha_correspondente(linha, origem, destino)

    if coluna_dest is None or linha_dest is None:
        return None

    return [linha_dest, coluna_dest]


def _celulas_do_widget(chave_widget):
    estado = st.session_state.get(chave_widget)

    if not estado:
        return []

    try:
        return list(estado["selection"]["cells"])
    except (KeyError, TypeError):
        return []


def _sincronizar_selecao_previa(
        origem_key,
        destino_key,
        origem,
        destino,
        col_map=None,
):
    celulas = _celulas_do_widget(origem_key)

    if not celulas:
        st.session_state[destino_key] = {
            "selection": {"cells": []}
        }
        return

    correspondente = _celula_correspondente(
        celulas[0],
        origem,
        destino,
        col_map,
    )

    st.session_state[destino_key] = {
        "selection": {
            "cells": [correspondente] if correspondente else []
        }
    }


def _config_colunas_centralizadas(df, largura=None):
    """Centraliza as células e, de forma aproximada, os títulos."""
    config = {}

    for coluna in df.columns:
        nome = str(coluna)
        px_titulo = sum(8.5 if c.isupper() else 6.5 for c in nome)
        px_coluna = largura or max(150, int(px_titulo) + 32)

        # Cada espaço não separável ocupa cerca de 2,8 px
        recuo = max(0, int(((px_coluna - px_titulo) / 2 - 8) / 2.8))

        config[coluna] = {
            "label": "\u00a0" * recuo + nome,
            "width": px_coluna,
            "alignment": "center",
        }

    return config


def filter_aligned_preview(
        old_df: pd.DataFrame,
        new_df: pd.DataFrame,
        key_prefix: str = "previa",
) -> tuple[pd.DataFrame, pd.DataFrame, pd.Series]:
    """
    UI de filtragem por coluna (estilo Excel) aplicada de forma
    sincronizada nas duas planilhas alinhadas.

    Retorna (old_filtrado, new_filtrado, máscara_boolean).
    """
    if old_df.empty or new_df.empty:
        return old_df, new_df, pd.Series(True, index=old_df.index)

    # Usa as colunas do Novo como referência (tem os destaques)
    cols = list(new_df.columns)

    with st.expander("☰ Filtrar por coluna", expanded=False):
        col_sel, col_btn = st.columns([4, 1])

        with col_sel:
            to_filter = st.multiselect(
                "Colunas para filtrar",
                options=cols,
                key=f"{key_prefix}_cols",
            )

        with col_btn:
            st.markdown(
                "<div style='height: 27px;'></div>",
                unsafe_allow_html=True
            )
            if st.button(
                    "Limpar filtros",
                    key=f"{key_prefix}_clear",
                    use_container_width=True,
            ):
                # Sua lógica para limpar os filtros
                # Limpa as chaves de filtro
                for c in cols:
                    for suffix in ("_cat", "_num", "_txt", "_date"):
                        k = f"{key_prefix}_{c}{suffix}"
                        if k in st.session_state:
                            del st.session_state[k]
                if f"{key_prefix}_cols" in st.session_state:
                    del st.session_state[f"{key_prefix}_cols"]
                st.rerun()

        mask = pd.Series(True, index=new_df.index)

        if to_filter:
            st.caption("Filtros ativos (aplicados em Antigo e Novo):")

            for column in to_filter:
                left, right = st.columns([1, 6])
                left.write(f"**{column}**")

                series = new_df[column]

                # Categorical / poucos valores únicos
                if (
                        is_categorical_dtype(series)
                        or series.nunique(dropna=True) < 25
                ):
                    uniques = series.dropna().unique().tolist()
                    try:
                        uniques = sorted(
                            uniques, key=lambda x: str(x).casefold()
                        )
                    except Exception:
                        pass

                    selected = right.multiselect(
                        f"Valores de {column}",
                        options=uniques,
                        default=uniques,
                        key=f"{key_prefix}_{column}_cat",
                        label_visibility="collapsed",
                    )
                    if selected:
                        mask &= series.isin(selected) | series.isna()
                    else:
                        mask &= False

                # Numérico
                elif is_numeric_dtype(series):
                    _min = (
                        float(series.min())
                        if not series.isna().all()
                        else 0.0
                    )
                    _max = (
                        float(series.max())
                        if not series.isna().all()
                        else 0.0
                    )
                    if _min == _max:
                        right.write(f"Valor único: {_min}")
                    else:
                        step = (_max - _min) / 100 or 0.01
                        user_num = right.slider(
                            f"Intervalo de {column}",
                            min_value=_min,
                            max_value=_max,
                            value=(_min, _max),
                            step=step,
                            key=f"{key_prefix}_{column}_num",
                            label_visibility="collapsed",
                        )
                        mask &= (
                                series.between(user_num[0], user_num[1])
                                | series.isna()
                        )

                # Data
                elif is_datetime64_any_dtype(series):
                    min_date = series.min()
                    max_date = series.max()
                    if pd.isna(min_date) or pd.isna(max_date):
                        right.write("Sem datas válidas")
                    else:
                        user_date = right.date_input(
                            f"Período de {column}",
                            value=(min_date.date(), max_date.date()),
                            key=f"{key_prefix}_{column}_date",
                            label_visibility="collapsed",
                        )
                        if (
                                isinstance(user_date, (list, tuple))
                                and len(user_date) == 2
                        ):
                            start, end = user_date
                            mask &= (
                                            (series.dt.date >= start)
                                            & (series.dt.date <= end)
                                    ) | series.isna()

                # Texto (padrão)
                else:
                    text = right.text_input(
                        f"Contém (texto) em {column}",
                        key=f"{key_prefix}_{column}_txt",
                        placeholder="Digite para filtrar…",
                        label_visibility="collapsed",
                    )
                    if text:
                        mask &= series.astype(str).str.contains(
                            text, case=False, na=False
                        )

        n_filtradas = int(mask.sum())
        n_total = len(new_df)
        if n_filtradas < n_total:
            st.info(
                f"Mostrando **{n_filtradas}** de **{n_total}** linhas "
                f"(filtro ativo)."
            )

    old_f = old_df.loc[mask].reset_index(drop=True)
    new_f = new_df.loc[mask].reset_index(drop=True)

    return old_f, new_f, mask


# ============================================================
# COMPARAR
# ============================================================

# Botão Comparar + botões de download lado a lado.
#
# Container horizontal: cada botão ocupa só a largura do próprio texto
# e o espaço entre eles é sempre o mesmo (`gap`). Antes, com colunas
# proporcionais, o espaço variava conforme a largura de cada coluna.
#
# Os downloads são adicionados a este mesmo container mais abaixo
# (depois que os Excels são gerados), logo à direita do "Comparar".
barra_botoes = st.container(horizontal=True, gap="small")

# O botão "Comparar" só aparece enquanto não houver um resultado
if "compare" not in st.session_state:
    with barra_botoes:
        comparar_clicado = st.button(
            "Comparar",
            type="primary",
            key="btn_comparar",
        )

    if comparar_clicado:
        try:
            result = compare_positional(df_old, df_new)
        except Exception as exc:
            st.error(f"Erro ao comparar os arquivos: {exc}")
            st.stop()

        # Versão da comparação: usada como chave de cache dos Excels/estilos
        st.session_state.compare_version = (
            st.session_state.get("compare_version", 0) + 1
        )

        st.session_state.compare = {
            "result": result,
            "old_bytes": file_old.getvalue(),
            "sheet": sheet,
            "col_old_to_new": _montar_mapa_colunas(df_old, df_new),
            "col_new_to_old": _montar_mapa_colunas(df_new, df_old),
            "version": st.session_state.compare_version,
        }

        # Recarrega a página já sem o botão "Comparar"
        st.rerun()
# ============================================================
# RESULTADO DA COMPARAÇÃO
# ============================================================

compare = st.session_state.get("compare")

if not compare:
    with st.expander("Prévia das planilhas"):
        left, right = st.columns(2)

        with left:
            st.subheader("Antigo")
            st.dataframe(
                _estilo_fundo_padrao(df_old.head(65)),
                width="content",
                hide_index=True,
                column_config=_config_colunas_centralizadas(df_old),
            )

        with right:
            st.subheader("Novo")
            st.dataframe(
                _estilo_fundo_padrao(df_new.head(65)),
                width="content",
                hide_index=True,
                column_config=_config_colunas_centralizadas(df_new),
            )

    st.stop()

# ============================================================
# RESULTADO
# ============================================================

result = compare["result"]

# ============================================================
# MÉTRICAS
# ============================================================

metricas = [
    ("Células Alteradas", len(result.modified), "#ffb84f"),
    ("Linhas Adicionadas", len(result.added_rows), "#4ac58a"),
    ("Linhas Removidas", len(result.removed_rows), "#d83c61"),
]

c1, c2, c3 = st.columns(3, gap="medium")

for coluna, (titulo, valor, cor) in zip((c1, c2, c3), metricas):
    with coluna:
        st.markdown(
            f'''
            <div style="
                background-color: #262730;
                border: 1px solid #3a3b45;
                border-top: 4px solid {cor};
                border-radius: 12px;
                padding: 22px 16px;
                min-height: 125px;
                display: flex;
                flex-direction: column;
                align-items: center;
                justify-content: center;
                text-align: center;
                box-sizing: border-box;
            ">
                <div style="
                    color: #FAFAFA;
                    font-size: 15px;
                    font-weight: 600;
                    margin-bottom: 10px;
                    text-align: center;
                    width: 100%;
                ">{titulo}</div>
                <div style="
                    color: #FAFAFA;
                    font-size: 32px;
                    font-weight: 700;
                    line-height: 1.2;
                    text-align: center;
                    width: 100%;
                ">{valor:,}</div>
            </div>
            ''',
            unsafe_allow_html=True,
        )

    # Espaçamento entre os cards e a tabela
    st.markdown(
        "<div style='height: 15px;'></div>",
        unsafe_allow_html=True,
    )

# ============================================================
# NENHUMA ALTERAÇÃO
# ============================================================

if not result.has_changes and not (
        result.extra_columns_old or result.extra_columns_new
):
    st.success("Nenhuma diferença encontrada na aba TIMETABLE.")
    st.stop()

# ============================================================
# GERAÇÃO DOS EXCELS (com cache por versão da comparação)
#
# Antes, esses dois arquivos eram reconstruídos do zero em TODA
# interação da página (zoom, clique em célula, gerar cenário...).
# Agora só são regenerados quando uma nova comparação é feita
# (`compare["version"]` muda), e ficam guardados em session_state
# no restante do tempo.
# ============================================================

excel_cache_key = compare["version"]

if st.session_state.get("_excel_cache_key") != excel_cache_key:
    with st.spinner("Gerando arquivos Excel para download..."):
        st.session_state.xlsx_bytes = build_updated_excel(
            compare["old_bytes"],
            result,
            compare["sheet"],
        )
        st.session_state.diff_only_bytes = build_diff_only_excel(
            compare["old_bytes"],
            result,
            compare["sheet"],
        )
    st.session_state._excel_cache_key = excel_cache_key

xlsx_bytes = st.session_state.xlsx_bytes
diff_only_bytes = st.session_state.diff_only_bytes

# ============================================================
# DOWNLOAD
# ============================================================

# Botões renderizados ao lado do botão "Comparar" (container criado acima).
with barra_botoes:
    st.download_button(
        "Baixar Excel atualizado",
        data=xlsx_bytes,
        file_name="timetable_atualizado.xlsx",
        mime=(
            "application/"
            "vnd.openxmlformats-officedocument."
            "spreadsheetml.sheet"
        ),
        type="primary",
        help=(
            "Cópia do arquivo antigo, "
            "com a TIMETABLE já alterada. "
            "Amarelo = célula mudou, "
            "verde = linha nova."
        ),
    )

    st.download_button(
        "Baixar apenas alterações",
        data=diff_only_bytes,
        file_name="timetable_apenas_alteracoes.xlsx",
        mime=(
            "application/"
            "vnd.openxmlformats-officedocument."
            "spreadsheetml.sheet"
        ),
        help=(
            "Mesma configuração da tabela antiga, "
            "mas só com as células que mudaram "
            "ou linhas novas. "
            "Sem linhas removidas."
        ),
    )

# ============================================================
# ABAS DO RESULTADO
# ============================================================

tab_mod, tab_add, tab_rem, tab_col, tab_prev = st.tabs(
    [
        "Alterações",
        "Adicionadas",
        "Removidas",
        "Colunas diferentes",
        "Prévia das planilhas",
    ]
)

# ============================================================
# ALTERAÇÕES
# ============================================================

with tab_mod:
    modified = result.modified_frame()

    if modified.empty:
        st.write("Nenhuma célula alterada nas colunas em comum.")
    else:
        st.dataframe(
            modified,
            width="stretch",
            hide_index=True,
            column_config=_config_colunas_centralizadas(modified),
        )

# ============================================================
# LINHAS ADICIONADAS
# ============================================================

with tab_add:
    if result.added_rows.empty:
        st.write("Nenhuma linha adicionada.")
    else:
        st.dataframe(
            result.added_rows,
            width="content",
            hide_index=True,
            column_config=_config_colunas_centralizadas(result.added_rows),
        )

# ============================================================
# LINHAS REMOVIDAS
# ============================================================

with tab_rem:
    if result.removed_rows.empty:
        st.write("Nenhuma linha removida.")
    else:
        st.dataframe(
            result.removed_rows,
            width="content",
            hide_index=True,
            column_config=_config_colunas_centralizadas(result.removed_rows),
        )

# ============================================================
# COLUNAS DIFERENTES
# ============================================================

with tab_col:
    if not result.extra_columns_old and not result.extra_columns_new:
        st.success("Não existem colunas diferentes entre os arquivos.")

    else:
        column_rows = []

        for column in result.extra_columns_old:
            column_rows.append(
                {
                    "Coluna": column.name,
                    "Arquivo": "Antigo",
                    "Visibilidade": column.visibility,
                }
            )

        for column in result.extra_columns_new:
            column_rows.append(
                {
                    "Coluna": column.name,
                    "Arquivo": "Novo",
                    "Visibilidade": column.visibility,
                }
            )

        if column_rows:
            df_columns = pd.DataFrame(column_rows)

            st.dataframe(
                df_columns,
                width="stretch",
                hide_index=True,
                column_config=_config_colunas_centralizadas(df_columns),
            )

# ============================================================
# PRÉVIA
# ============================================================

with tab_prev:
    st.markdown(
        """
        <style>
        .block-container {
            max-width: 96% !important;
            padding-left: 1.4rem;
            padding-right: 1.4rem;
        }
        </style>
        """,
        unsafe_allow_html=True,
    )

    if "preview_zoom" not in st.session_state:
        st.session_state.preview_zoom = 110

    z1, z2, z3, z4 = st.columns([1.1, 1.1, 1.1, 1.1])

    with z1:
        if st.button(
                "Diminuir zoom",
                key="preview_zoom_out",
                use_container_width=True,
        ):
            st.session_state.preview_zoom = max(
                80, st.session_state.preview_zoom - 10
            )

    with z2:
        if st.button(
                "Aumentar zoom",
                key="preview_zoom_in",
                use_container_width=True,
        ):
            st.session_state.preview_zoom = min(
                180, st.session_state.preview_zoom + 10
            )

    zoom_pct = st.session_state.preview_zoom
    zoom = zoom_pct / 100
    row_height = max(24, int(36 * zoom))
    col_width = max(90, int(160 * zoom))
    table_height = max(520, int(560 * zoom))

    with z3:
        gerar = st.button(
            "Gerar Novo Cenário",
            key="gerar_cenario",
            type="primary",
            use_container_width=True,
        )

    if gerar:
        try:
            df_kept_new, df_kept_old = kept_timetables(
                df_old,
                df_new,
                result,
            )
            st.session_state.cenario_bytes = build_cenario_excel(
                df_kept_new,
                frota=df_FROTA,
                timetable_old=df_kept_old,
            )
            st.session_state.cenario_error = None
        except Exception as exc:
            st.session_state.cenario_bytes = None
            st.session_state.cenario_error = str(exc)

    with z4:
        if st.session_state.get("cenario_bytes"):
            st.download_button(
                "Baixar novo cenário",
                data=st.session_state.cenario_bytes,
                file_name="novo_cenario.xlsx",
                mime=(
                    "application/"
                    "vnd.openxmlformats-officedocument."
                    "spreadsheetml.sheet"
                ),
                key="dl_cenario",
                use_container_width=True,
            )

    if st.session_state.get("cenario_error"):
        st.error(st.session_state.cenario_error)

    # Cache de estilo / alinhamento
    style_cache_key = compare["version"]

    if st.session_state.get("_style_cache_key") != style_cache_key:
        old_aligned, new_aligned, kinds = build_aligned_preview(
            df_old,
            df_new,
            result,
        )

        st.session_state.df_old_preview = old_aligned
        st.session_state.df_new_preview = new_aligned
        st.session_state.preview_kinds = kinds
        st.session_state.df_new_styled = destacar_diferencas_novo(
            new_aligned,
            result,
            kinds,
        )
        st.session_state._style_cache_key = style_cache_key

    old_preview = st.session_state.df_old_preview
    new_preview = st.session_state.df_new_preview
    kinds_full = st.session_state.preview_kinds

    # --------------------------------------------------------
    # FILTRO POR COLUNA (estilo Excel) — sincronizado
    # --------------------------------------------------------
    old_f, new_f, mask = filter_aligned_preview(
        old_preview,
        new_preview,
        key_prefix="previa",
    )

    # Reaplica o estilo apenas nas linhas que passaram no filtro
    if mask is not None and not mask.all():
        kinds_filtrados = [
            kinds_full[i]
            for i, m in enumerate(mask)
            if m
        ]
        df_new_styled_f = destacar_diferencas_novo(
            new_f,
            result,
            kinds_filtrados,
        )
    else:
        # Sem filtro ativo → usa o Styler já cacheado
        df_new_styled_f = st.session_state.df_new_styled

    old_cfg = _config_colunas_centralizadas(old_f, col_width)
    new_cfg = _config_colunas_centralizadas(new_f, col_width)

    left, right = st.columns(2, gap="small")

    # =========================================
    # ARQUIVO ANTIGO — SEM DESTAQUE (fundo #262730)
    # =========================================
    with left:
        st.subheader("Antigo")

        st.dataframe(
            _estilo_fundo_padrao(old_f),
            width="content",
            hide_index=True,
            key="preview_old",
            on_select=lambda: _sincronizar_selecao_previa(
                "preview_old",
                "preview_new",
                old_f,
                new_f,
                compare.get("col_old_to_new"),
            ),
            selection_mode="single-cell",
            height=table_height,
            row_height=row_height,
            column_config=old_cfg,
        )

    # =========================================
    # ARQUIVO NOVO — COM DESTAQUE (base #262730)
    # =========================================
    with right:
        st.subheader("Novo")

        st.dataframe(
            df_new_styled_f,
            width="content",
            hide_index=True,
            key="preview_new",
            on_select=lambda: _sincronizar_selecao_previa(
                "preview_new",
                "preview_old",
                new_f,
                old_f,
                compare.get("col_new_to_old"),
            ),
            selection_mode="single-cell",
            height=table_height,
            row_height=row_height,
            column_config=new_cfg,
        )

    # =========================================
    # LEGENDA
    # =========================================
    st.markdown(
        """
        **Legenda:**

        🟨 Alterado &nbsp;&nbsp;&nbsp;
        🟩 Adicionado &nbsp;&nbsp;&nbsp;
        🟥 Removido
        """
    )