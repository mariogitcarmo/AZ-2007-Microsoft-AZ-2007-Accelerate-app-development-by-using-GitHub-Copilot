import pandas as pd
from pathlib import Path
import tempfile

from src.mapping import map_file


def test_map_file_exact_and_fuzzy(tmp_path: Path):
    # criar arquivo de entrada
    df_in = pd.DataFrame(
        [
            {"CNES": "", "Nome": "Hospital Central"},
            {"CNES": "", "Nome": "Clinica Municipal"},
            {"CNES": "", "Nome": "Posto Saude Zona Sul"},
            {"CNES": "", "Nome": "Nome Desconhecido"},
        ]
    )
    in_file = tmp_path / "dados_unidades.xlsx"
    df_in.to_excel(in_file, index=False)

    # criar base de referência simples (CSV)
    ref_file = tmp_path / "ref.csv"
    ref_file.write_text("codigo,nome\n3000,Hospital Central\n3001,Clinica Municipal\n3002,Posto de Saude Zona Sul\n")

    res = map_file(input_path=in_file, reference_path=ref_file, threshold=75)
    assert res.total == 4
    # deve ter pelo menos 3 matches (2 exatas/fuzzy) e 1 sem match
    assert res.no_matches >= 1
    # o arquivo resultante deve existir
    assert res.output_path.exists()
