"""Módulo principal do template.

Contém comandos de exemplo e o subcomando `map` para mapeamento de códigos.
"""
from __future__ import annotations

import argparse
from pathlib import Path
from typing import Optional

from src.mapping import map_file


def saudacao(nome: str) -> str:
    """Retorna uma saudação para o nome fornecido.

    Levanta ValueError se o nome for vazio.
    """
    if nome is None:
        raise ValueError("O nome não pode ser None")
    nome = str(nome).strip()
    if not nome:
        raise ValueError("O nome não pode ser vazio")
    return f"Olá, {nome}!"


def cmd_map(args: argparse.Namespace) -> int:
    try:
        input_path = Path(args.input)
        ref = Path(args.reference) if args.reference else None
        res = map_file(
            input_path=input_path,
            reference_path=ref,
            nome_col=args.nome_col,
            cnes_col=args.cnes_col,
            output_path=Path(args.output) if args.output else None,
            threshold=int(args.threshold),
            fill_cnes_if_empty=not args.no_fill_cnes,
        )
        print(f"Arquivo gerado: {res.output_path}")
        print(f"Total: {res.total}, exatas: {res.exact_matches}, fuzzy: {res.fuzzy_matches}, sem match: {res.no_matches}")
        return 0
    except Exception as e:
        print(f"Erro durante mapeamento: {e}")
        return 1


def cmd_saudacao(args: argparse.Namespace) -> int:
    try:
        texto = saudacao(args.nome)
        print(texto)
        return 0
    except ValueError as e:
        print(f"Erro: {e}")
        return 1


def main(argv: Optional[list[str]] = None) -> int:
    parser = argparse.ArgumentParser(description="Ferramentas do projeto AZ-2007")
    sub = parser.add_subparsers(dest="cmd")

    p1 = sub.add_parser("saudacao", help="Imprime uma saudação")
    p1.add_argument("--nome", "-n", required=True, help="Nome para saudação")
    p1.set_defaults(func=cmd_saudacao)

    p2 = sub.add_parser("map", help="Mapeamento de Códigos a partir de planilha Excel")
    p2.add_argument("--input", "-i", required=True, help="Arquivo Excel de entrada (xlsx)")
    p2.add_argument("--reference", "-r", required=False, help="Base de referência (CSV ou Excel) com colunas codigo,nome")
    p2.add_argument("--nome-col", required=False, help="Nome da coluna com o nome da unidade (inferido se ausente)")
    p2.add_argument("--cnes-col", required=False, help="Nome da coluna com o CNES (inferido se ausente)")
    p2.add_argument("--output", required=False, help="Caminho para salvar planilha resultante")
    p2.add_argument("--threshold", required=False, default=80, help="Score mínimo para correspondência fuzzy (0-100)")
    p2.add_argument("--no-fill-cnes", action="store_true", help="Não preencher a coluna CNES original, sempre escrever em coluna nova")
    p2.set_defaults(func=cmd_map)

    args = parser.parse_args(argv)
    if not hasattr(args, "func"):
        parser.print_help()
        return 1
    return args.func(args)


if __name__ == "__main__":
    raise SystemExit(main())
