"""Módulo responsável pelo mapeamento de nomes para códigos (CNES).

Funções principais:
- map_file: lê uma planilha Excel, identifica colunas CNES/nome, realiza busca
  exata e aproximada na base de referência e grava um arquivo resultante.
"""
from __future__ import annotations

from dataclasses import dataclass
from typing import Optional, List, Tuple, Dict, Any
from pathlib import Path
import pandas as pd
from rapidfuzz import process, fuzz


@dataclass
class MappingResult:
    output_path: Path
    total: int
    exact_matches: int
    fuzzy_matches: int
    no_matches: int


def _load_reference(ref_path: Optional[Path] = None) -> pd.DataFrame:
    """Carrega uma base de referência de unidades.

    Se `ref_path` for None, cria uma pequena base de exemplo.
    A base resultante deve ter colunas: 'codigo' e 'nome'.
    """
    if ref_path is None:
        # Exemplo mínimo
        return pd.DataFrame(
            [
                {"codigo": "1000", "nome": "Hospital Central"},
                {"codigo": "1001", "nome": "Unidade de Saúde Bairro A"},
                {"codigo": "1002", "nome": "Clínica Municipal"},
            ]
        )

    ref_path = Path(ref_path)
    if ref_path.suffix.lower() in (".xls", ".xlsx"):
        df = pd.read_excel(ref_path)
    else:
        df = pd.read_csv(ref_path)

    # Normalizar nomes de colunas para encontrar 'codigo' e 'nome'
    cols = {str(c).lower(): c for c in df.columns}
    # identificar coluna de código (procura por nomes comuns)
    codigo_col = cols.get("codigo") or cols.get("cod") or cols.get("cnes")
    # identificar coluna de nome/estabelecimento (procura por várias variantes)
    nome_candidates = ("nome", "nome_unidade", "unidade", "estabelecimento", "estab", "estabelec")
    nome_col = None
    for cand in nome_candidates:
        if cand in cols:
            nome_col = cols[cand]
            break

    # se ainda não encontrou, usar heurística: se encontrou codigo_col, escolher a outra coluna como nome
    if codigo_col and nome_col is None:
        other_cols = [c for c in df.columns if c != codigo_col]
        if other_cols:
            nome_col = other_cols[0]
        else:
            nome_col = codigo_col

    # se não encontrou codigo_col, assumir primeira coluna é codigo e segunda é nome (fallback)
    if codigo_col is None:
        if len(df.columns) >= 1:
            codigo_col = df.columns[0]
        if nome_col is None:
            nome_col = df.columns[1] if len(df.columns) > 1 else df.columns[0]

    out = df.rename(columns={codigo_col: "codigo", nome_col: "nome"})[["codigo", "nome"]]
    # Garantir que os nomes sejam strings (evita erros ao chamar .str.lower())
    out["nome"] = out["nome"].astype(str)
    return out


def map_file(
    input_path: Path,
    reference_path: Optional[Path] = None,
    nome_col: Optional[str] = None,
    cnes_col: Optional[str] = None,
    output_path: Optional[Path] = None,
    threshold: int = 80,
    fill_cnes_if_empty: bool = True,
    top_n: int = 3,
) -> MappingResult:
    """Mapeia os nomes na planilha de entrada para códigos da base de referência.

    Args:
        input_path: caminho para arquivo Excel de entrada.
        reference_path: caminho para base de referência (CSV ou Excel). Se None, usa exemplo.
        nome_col: nome da coluna que contém o nome da unidade. Se None, o usuário deve
            confirmar manualmente (esta função tenta inferir automaticamente por heurística).
        cnes_col: nome da coluna que contém o CNES (pode estar vazia). Se None, tenta inferir.
        output_path: caminho para gravar o Excel resultante. Se None, usa input_path_parent / inputname_mapped.xlsx
        threshold: score mínimo (0-100) para aceitar uma correspondência fuzzy.
        fill_cnes_if_empty: se True, preenche a coluna CNES apenas quando estiver vazia; se False, escreve em nova coluna.

    Returns:
        MappingResult com estatísticas e caminho do arquivo gerado.
    """
    input_path = Path(input_path)
    df = pd.read_excel(input_path)

    # Use the dataframe-based mapper and then write file
    mapped_df, stats = map_dataframe(
        df,
        reference_path=reference_path,
        nome_col=nome_col,
        cnes_col=cnes_col,
        threshold=threshold,
        top_n=top_n,
        fill_cnes_if_empty=fill_cnes_if_empty,
    )

    # grava arquivo resultante
    if output_path is None:
        output_path = input_path.with_name(f"{input_path.stem}_mapped{input_path.suffix}")

    mapped_df.to_excel(output_path, index=False)

    return MappingResult(
        output_path=output_path,
        total=stats["total"],
        exact_matches=stats["exact"],
        fuzzy_matches=stats["fuzzy"],
        no_matches=stats["none"],
    )


def map_dataframe(
    df: pd.DataFrame,
    reference_path: Optional[Path] = None,
    reference_df: Optional[pd.DataFrame] = None,
    nome_col: Optional[str] = None,
    cnes_col: Optional[str] = None,
    threshold: int = 80,
    top_n: int = 3,
    fill_cnes_if_empty: bool = True,
) -> Tuple[pd.DataFrame, Dict[str, int]]:
    """Mapeia um DataFrame em memória, retornando o DataFrame modificado e estatísticas.

    Além de preencher `CNES_mapeado` com o melhor código, também cria uma coluna
    `matches` contendo uma lista de tuples (nome_ref, codigo, score) com top_n candidatas.
    """
    # Inferência simples de colunas
    lower_cols = {str(c).lower(): c for c in df.columns}
    if nome_col is None:
        for cand in ("nome", "nome_unidade", "unidade", "nome da unidade"):
            if cand in lower_cols:
                nome_col = lower_cols[cand]
                break
        if nome_col is None:
            nome_col = df.columns[1]

    if cnes_col is None:
        for cand in ("cnes", "codigo", "cnpj", "cod"):
            if cand in lower_cols:
                cnes_col = lower_cols[cand]
                break
        if cnes_col is None:
            cnes_col = df.columns[0]

    # carregar base de referência: preferir reference_df se fornecida
    if reference_df is not None:
        ref_df = reference_df.copy()
    else:
        ref_df = _load_reference(reference_path)
    nomes_ref = ref_df["nome"].astype(str).tolist()

    mapped_col_name = "CNES_mapeado"
    df = df.copy()
    df[mapped_col_name] = ""
    df["matches"] = [[] for _ in range(len(df))]

    exact = 0
    fuzzy = 0
    none = 0

    for idx, row in df.iterrows():
        nome_val = str(row.get(nome_col, ""))
        if not nome_val or nome_val.strip() == "":
            df.at[idx, mapped_col_name] = ""
            df.at[idx, "matches"] = []
            none += 1
            continue

        # busca exata case-insensitive (garantir strings)
        matches = ref_df[ref_df["nome"].astype(str).str.lower() == nome_val.lower()]
        if not matches.empty:
            matched_row = matches.iloc[0]
            codigo = matched_row["codigo"]
            exact += 1
            df.at[idx, mapped_col_name] = codigo
            df.at[idx, "matches"] = [(matched_row["nome"], codigo, 100)]
            # preencher CNES somente se estiver vazio / nulo
            if fill_cnes_if_empty:
                val = row.get(cnes_col)
                if pd.isna(val) or str(val).strip() == "":
                    df.at[idx, cnes_col] = codigo
            continue

        # busca fuzzy - obter top_n
        extracted: List[Tuple[str, int, int]] = []
        results = process.extract(nome_val, nomes_ref, scorer=fuzz.WRatio, limit=top_n)
        for name_match, score, _ in results:
            # achar código correspondente
            matched_row = ref_df[ref_df["nome"] == name_match].iloc[0]
            codigo = matched_row["codigo"]
            extracted.append((name_match, codigo, int(score)))

        df.at[idx, "matches"] = extracted

        if extracted and extracted[0][2] >= threshold:
            fuzzy += 1
            df.at[idx, mapped_col_name] = extracted[0][1]
            if fill_cnes_if_empty:
                val = row.get(cnes_col)
                if pd.isna(val) or str(val).strip() == "":
                    df.at[idx, cnes_col] = extracted[0][1]
        else:
            none += 1
            df.at[idx, mapped_col_name] = ""

    # Criar colunas explícitas com top-1 e tipo de match para facilitar relatório
    matched_names = []
    matched_codes = []
    matched_scores = []
    match_types = []

    for idx, row in df.iterrows():
        matches_list = df.at[idx, "matches"]
        if matches_list:
            top = matches_list[0]
            matched_names.append(top[0])
            matched_codes.append(top[1])
            matched_scores.append(top[2])
            if top[2] == 100:
                match_types.append("exact")
            elif top[2] >= threshold:
                match_types.append("fuzzy")
            else:
                match_types.append("none")
        else:
            matched_names.append("")
            matched_codes.append("")
            matched_scores.append(0)
            match_types.append("none")

    df["matched_name"] = matched_names
    df["matched_code"] = matched_codes
    df["matched_score"] = matched_scores
    df["match_type"] = match_types

    # Adicionar colunas separadas para top-N matches: match1_name, match1_code, match1_score, ...
    for n in range(1, top_n + 1):
        names_col = []
        codes_col = []
        scores_col = []
        for lst in df["matches"]:
            if len(lst) >= n:
                names_col.append(lst[n - 1][0])
                codes_col.append(lst[n - 1][1])
                scores_col.append(lst[n - 1][2])
            else:
                names_col.append("")
                codes_col.append("")
                scores_col.append(0)
        df[f"match{n}_name"] = names_col
        df[f"match{n}_code"] = codes_col
        df[f"match{n}_score"] = scores_col

    stats = {"total": len(df), "exact": exact, "fuzzy": fuzzy, "none": none}
    return df, stats


def validate_dataframe_for_mapping(
    df: pd.DataFrame, nome_col: Optional[str] = None, cnes_col: Optional[str] = None
) -> Tuple[str, str]:
    """Valida um DataFrame de entrada para mapeamento.

    Tenta inferir `nome_col` e `cnes_col` se não fornecidos. Levanta ValueError
    com mensagem legível se a validação falhar.

    Retorna (nome_col, cnes_col) inferidos/confirmados.
    """
    if not isinstance(df, pd.DataFrame):
        raise ValueError("O arquivo enviado não pôde ser lido como planilha (DataFrame).")

    lower_cols = {str(c).lower(): c for c in df.columns}
    if nome_col is None:
        for cand in ("nome", "nome_unidade", "unidade", "nome da unidade"):
            if cand in lower_cols:
                nome_col = lower_cols[cand]
                break
        if nome_col is None:
            # fallback para segunda coluna se existir
            nome_col = df.columns[1] if len(df.columns) > 1 else df.columns[0]

    if nome_col not in df.columns:
        raise ValueError(f"Coluna de nome '{nome_col}' não encontrada na planilha.")

    # verificar que há pelo menos um valor não vazio quando convertido para str
    sample = df[nome_col].dropna().astype(str).str.strip()
    if sample.empty or (sample == "").all():
        raise ValueError(f"A coluna '{nome_col}' não contém valores de nome válidos.")

    if cnes_col is None:
        for cand in ("cnes", "codigo", "cnpj", "cod"):
            if cand in lower_cols:
                cnes_col = lower_cols[cand]
                break
        if cnes_col is None:
            cnes_col = df.columns[0]

    if cnes_col not in df.columns:
        # se não existir, é aceitável — o mapeamento criará coluna nova
        # retornamos o cnes_col sugerido
        return nome_col, cnes_col

    return nome_col, cnes_col
