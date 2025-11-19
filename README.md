# Curso Copilo_GitHub - Projeto Python (AZ-2007)

Este repositório contém um template mínimo para começar um curso/treinamento em Python.

Conteúdo criado:
- `src/` - código-fonte
- `tests/` - testes unitários (pytest)
- `requirements.txt` - dependências mínimas
- `.gitignore` - arquivos ignorados pelo Git

Como usar (PowerShell, Windows):

1. Verifique a versão do Python:

```powershell
python --version
```

2. Crie e ative um virtualenv:

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
```

Se receber erro sobre execução de script, abra o PowerShell como Administrador e execute:

```powershell
Set-ExecutionPolicy -ExecutionPolicy RemoteSigned -Scope CurrentUser
```

3. Instale dependências:

```powershell
pip install -U pip
pip install -r requirements.txt
```

4. Rode os testes:

```powershell
pytest -q
```

5. Executar script principal (exemplo):

```powershell
python -m src.main --nome "Seu Nome"
```

Mapeamento via CLI
------------------

Exemplo para mapear uma planilha Excel usando a base de referência de exemplo (`data/reference_db.csv`):

```powershell
python -m src.main map -i dados_unidades.xlsx -r data\reference_db.csv
```

Opções úteis:
- `--nome-col` : nome da coluna que contém o nome da unidade (se cabeçares variáveis)
- `--cnes-col` : nome da coluna do CNES
- `--threshold` : score mínimo (0-100) para aceitar correspondência fuzzy (padrão 80)
- `--no-fill-cnes` : não preencher a coluna CNES original; sempre escreve em `CNES_mapeado`

API Web (upload via HTTP)
-------------------------

Um servidor FastAPI foi adicionado. Para executá-lo localmente (a partir da raiz `AZ-2007`):

```powershell
# ative a venv primeiro (se ainda não ativa)
\.venv\Scripts\Activate.ps1
# executar o servidor (uvicorn)
python -m uvicorn src.api:app --reload --port 8000
```

Endpoint principal:
- POST /map: aceita campos multipart: `file` (arquivo Excel), `reference` (arquivo CSV/Excel opcional), `threshold`, `nome_col`, `cnes_col`. Retorna JSON com resumo e nome do arquivo gerado.

Exemplo (curl):

```powershell
curl -F "file=@dados_unidades.xlsx" -F "reference=@data\reference_db.csv" -F "threshold=75" http://127.0.0.1:8000/map
```

Descrição rápida da funcionalidade criada: uma função `saudacao(nome: str) -> str` que retorna uma saudação e um pequeno CLI que imprime a saudação.

Próximos passos sugeridos:
- Adicionar mais funções e exemplos.
- Incluir `black`/`flake8` se desejar linters/formatters.
- Adicionar CI (GitHub Actions) para rodar testes automaticamente.

---

Arquivo gerado automaticamente pelo assistente.
