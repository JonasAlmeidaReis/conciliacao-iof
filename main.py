from __future__ import annotations

import argparse
import json
from dataclasses import dataclass
from pathlib import Path
from typing import Iterable

import pandas as pd
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter


@dataclass(frozen=True)
class InputConfig:
    arquivo_razao: Path
    aba_razao: str
    arquivo_consulta: Path
    separador_consulta: str
    encoding_consulta: str


@dataclass(frozen=True)
class OutputConfig:
    arquivo_comparacao: Path
    aba_saida: str


@dataclass(frozen=True)
class BusinessRulesConfig:
    coluna_descricao_razao: str
    coluna_data_razao: str
    coluna_valor_razao: str
    descricoes_validas_razao: tuple[str, ...]
    coluna_data_consulta: str
    coluna_valor_consulta: str


@dataclass(frozen=True)
class AppConfig:
    entrada: InputConfig
    saida: OutputConfig
    regras: BusinessRulesConfig


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Compara valores de IOF entre Razão e Consulta Detalhada.")
    parser.add_argument(
        "--config",
        default="config.json",
        help="Caminho para o arquivo de configuração JSON (padrão: config.json).",
    )
    return parser.parse_args()


def resolve_path(base_dir: Path, raw_path: str) -> Path:
    path = Path(raw_path)
    return path if path.is_absolute() else base_dir / path


def load_config(config_path: Path) -> AppConfig:
    if not config_path.exists():
        raise FileNotFoundError(
            f"Arquivo de configuração não encontrado em '{config_path}'. "
            "Copie 'config.example.json' para 'config.json' e ajuste os caminhos."
        )

    config_data = json.loads(config_path.read_text(encoding="utf-8-sig"))
    base_dir = config_path.parent.resolve()

    try:
        entrada = config_data["entrada"]
        saida = config_data["saida"]
        regras = config_data["regras_negocio"]
    except KeyError as exc:
        raise ValueError(f"Chave obrigatória ausente no config: {exc}") from exc

    return AppConfig(
        entrada=InputConfig(
            arquivo_razao=resolve_path(base_dir, entrada["arquivo_razao"]),
            aba_razao=entrada["aba_razao"],
            arquivo_consulta=resolve_path(base_dir, entrada["arquivo_consulta"]),
            separador_consulta=entrada.get("separador_consulta", ";"),
            encoding_consulta=entrada.get("encoding_consulta", "utf-8"),
        ),
        saida=OutputConfig(
            arquivo_comparacao=resolve_path(base_dir, saida["arquivo_comparacao"]),
            aba_saida=saida.get("aba_saida", "Comparacao"),
        ),
        regras=BusinessRulesConfig(
            coluna_descricao_razao=regras["coluna_descricao_razao"],
            coluna_data_razao=regras["coluna_data_razao"],
            coluna_valor_razao=regras["coluna_valor_razao"],
            descricoes_validas_razao=tuple(regras["descricoes_validas_razao"]),
            coluna_data_consulta=regras["coluna_data_consulta"],
            coluna_valor_consulta=regras["coluna_valor_consulta"],
        ),
    )


def ensure_columns(df: pd.DataFrame, required: Iterable[str], source_name: str) -> None:
    missing_columns = [column for column in required if column not in df.columns]
    if missing_columns:
        missing = ", ".join(missing_columns)
        raise ValueError(f"{source_name}: colunas obrigatórias ausentes ({missing}).")


def normalize_brazilian_number(series: pd.Series) -> pd.Series:
    if pd.api.types.is_numeric_dtype(series):
        return pd.to_numeric(series, errors="coerce").fillna(0.0)

    normalized = series.astype(str).str.strip()
    normalized = normalized.str.replace("R$", "", regex=False).str.replace(" ", "", regex=False)

    # Trata separadores de milhar/decimal em formatos como "1.234,56" e "1234.56".
    has_comma = normalized.str.contains(",", regex=False)
    has_dot = normalized.str.contains(".", regex=False)
    has_both = has_comma & has_dot

    normalized = normalized.where(~has_both, normalized.str.replace(".", "", regex=False))
    normalized = normalized.str.replace(",", ".", regex=False)

    return pd.to_numeric(normalized, errors="coerce").fillna(0.0)


def process_razao(config: AppConfig) -> pd.DataFrame:
    print("1/4 - Lendo arquivo de Razão...")
    df = pd.read_excel(config.entrada.arquivo_razao, sheet_name=config.entrada.aba_razao)

    ensure_columns(
        df,
        (
            config.regras.coluna_descricao_razao,
            config.regras.coluna_data_razao,
            config.regras.coluna_valor_razao,
        ),
        source_name="Razão",
    )

    description_column = config.regras.coluna_descricao_razao
    date_column = config.regras.coluna_data_razao
    amount_column = config.regras.coluna_valor_razao

    df[description_column] = df[description_column].fillna("").astype(str).str.strip()
    df = df[df[description_column].isin(config.regras.descricoes_validas_razao)].copy()

    df[date_column] = pd.to_datetime(df[date_column], errors="coerce")
    df[amount_column] = normalize_brazilian_number(df[amount_column])
    df = df.dropna(subset=[date_column])

    summary = df.groupby(date_column, as_index=False)[amount_column].sum()
    summary.rename(columns={date_column: "Data", amount_column: "Total Razao"}, inplace=True)
    summary["Total Razao"] = summary["Total Razao"].round(2)
    return summary


def process_consulta(config: AppConfig) -> pd.DataFrame:
    print("2/4 - Lendo arquivo de Consulta Detalhada...")
    df = pd.read_csv(
        config.entrada.arquivo_consulta,
        sep=config.entrada.separador_consulta,
        dtype=str,
        encoding=config.entrada.encoding_consulta,
    )

    ensure_columns(
        df,
        (config.regras.coluna_data_consulta, config.regras.coluna_valor_consulta),
        source_name="Consulta Detalhada",
    )

    date_column = config.regras.coluna_data_consulta
    amount_column = config.regras.coluna_valor_consulta

    df[date_column] = pd.to_datetime(df[date_column], errors="coerce", dayfirst=True)
    df[amount_column] = normalize_brazilian_number(df[amount_column])
    df = df.dropna(subset=[date_column])

    summary = df.groupby(date_column, as_index=False)[amount_column].sum()
    summary.rename(columns={date_column: "Data", amount_column: "Total Consulta Detalhada"}, inplace=True)
    summary["Total Consulta Detalhada"] = summary["Total Consulta Detalhada"].round(2)
    return summary


def compare_dataframes(df_razao: pd.DataFrame, df_consulta: pd.DataFrame) -> pd.DataFrame:
    print("3/4 - Comparando os totais por data...")
    comparison = pd.merge(df_razao, df_consulta, on="Data", how="outer").fillna(0)
    comparison["Data"] = pd.to_datetime(comparison["Data"])
    comparison["Diferenca"] = (comparison["Total Razao"] - comparison["Total Consulta Detalhada"]).round(2)

    comparison = comparison.sort_values("Data").reset_index(drop=True)
    return comparison


def style_worksheet(writer: pd.ExcelWriter, sheet_name: str) -> None:
    sheet = writer.sheets[sheet_name]
    sheet.sheet_view.showGridLines = False

    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True)

    for cell in sheet[1]:
        cell.fill = header_fill
        cell.font = header_font

    for column_index, column in enumerate(sheet.columns, start=1):
        max_length = max(len(str(cell.value)) if cell.value is not None else 0 for cell in column)
        column_letter = get_column_letter(column_index)
        sheet.column_dimensions[column_letter].width = min(max_length + 2, 45)

    # Aplica formatos por nome de coluna para manter resiliência a mudança de ordem.
    header_map = {cell.value: cell.column for cell in sheet[1]}
    date_column = header_map.get("Data")
    if date_column:
        for row in range(2, sheet.max_row + 1):
            sheet.cell(row=row, column=date_column).number_format = "dd/mm/yyyy"

    for column_name in ("Total Razao", "Total Consulta Detalhada", "Diferenca"):
        column_index = header_map.get(column_name)
        if not column_index:
            continue
        for row in range(2, sheet.max_row + 1):
            sheet.cell(row=row, column=column_index).number_format = "#,##0.00"


def save_to_excel(df: pd.DataFrame, config: AppConfig) -> Path:
    print("4/4 - Gerando planilha de saída...")
    output_path = config.saida.arquivo_comparacao
    output_path.parent.mkdir(parents=True, exist_ok=True)

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name=config.saida.aba_saida, index=False)
        style_worksheet(writer, config.saida.aba_saida)

    return output_path


def run(config_path: Path) -> Path:
    config = load_config(config_path.resolve())

    for input_file in (config.entrada.arquivo_razao, config.entrada.arquivo_consulta):
        if not input_file.exists():
            raise FileNotFoundError(f"Arquivo de entrada não encontrado: '{input_file}'.")

    df_razao = process_razao(config)
    df_consulta = process_consulta(config)
    df_comparacao = compare_dataframes(df_razao, df_consulta)
    return save_to_excel(df_comparacao, config)


def main() -> None:
    args = parse_args()
    try:
        output_path = run(Path(args.config))
    except Exception as exc:
        raise SystemExit(f"Falha na execução: {exc}") from exc

    print(f"Arquivo gerado com sucesso: {output_path}")


if __name__ == "__main__":
    main()
