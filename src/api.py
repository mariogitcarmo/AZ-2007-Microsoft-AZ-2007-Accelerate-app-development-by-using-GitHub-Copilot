"""API web simples para upload/processamento de planilhas de mapeamento.

Endpoints:
- POST /map : aceita um arquivo Excel (`file`) e opcionalmente `reference` (CSV/Excel), retorna o arquivo mapeado para download e um resumo JSON.
"""
from __future__ import annotations

from fastapi import FastAPI, UploadFile, File, Form, HTTPException
from fastapi.responses import FileResponse, JSONResponse, HTMLResponse
from fastapi.staticfiles import StaticFiles
from pathlib import Path
import shutil
import tempfile
from uuid import uuid4

import pandas as pd

from src.mapping import map_file, validate_dataframe_for_mapping, _load_reference, map_dataframe

app = FastAPI(title="AZ-2007 - Mapeamento de Códigos")

# montar arquivos estáticos (web)
WEB_DIR = Path(__file__).resolve().parents[1] / "web"
if WEB_DIR.exists():
    app.mount("/static", StaticFiles(directory=str(WEB_DIR)), name="static")


@app.get("/", response_class=HTMLResponse)
async def read_root():
    index = WEB_DIR / "index.html"
    if index.exists():
        return HTMLResponse(index.read_text())
    return HTMLResponse("<html><body><h3>API AZ-2007</h3><p>Visite /docs para documentação.</p></body></html>")


@app.post("/map")
async def map_endpoint(
    file: UploadFile = File(...),
    reference: UploadFile | None = File(None),
    threshold: int = Form(80),
    nome_col: str | None = Form(None),
    cnes_col: str | None = Form(None),
    fill_cnes: bool = Form(True),
    top_n: int = Form(3),
):
    # salvar arquivos temporariamente e chamar map_file
    suffix = Path(file.filename).suffix or ".xlsx"
    with tempfile.TemporaryDirectory() as tmpdir:
        in_path = Path(tmpdir) / f"input{suffix}"
        with open(in_path, "wb") as f:
            shutil.copyfileobj(file.file, f)

        ref_path = None
        if reference is not None:
            ref_suffix = Path(reference.filename).suffix or ".csv"
            ref_path = Path(tmpdir) / f"ref{ref_suffix}"
            with open(ref_path, "wb") as f:
                shutil.copyfileobj(reference.file, f)

        # Valida arquivo de entrada antes do processamento para fornecer
        # mensagens de erro amigáveis ao usuário
        try:
            df_in = pd.read_excel(in_path)
        except Exception as e:
            raise HTTPException(status_code=400, detail=f"Não foi possível ler o arquivo de entrada como Excel: {e}")

        try:
            nome_col_inferred, cnes_col_inferred = validate_dataframe_for_mapping(df_in, nome_col, cnes_col)
        except ValueError as e:
            raise HTTPException(status_code=400, detail=str(e))

        # validar referência, se fornecida
        if ref_path is not None:
            try:
                ref_df = _load_reference(ref_path)
            except Exception as e:
                raise HTTPException(status_code=400, detail=f"Não foi possível ler a base de referência: {e}")

            # verificar que a base de referência tem nomes
            sample_ref = ref_df["nome"].dropna().astype(str).str.strip()
            if sample_ref.empty or (sample_ref == "").all():
                raise HTTPException(status_code=400, detail="A base de referência não contém nomes válidos na coluna 'nome'.")

        try:
            # passar top_n e fill_cnes
            result = map_file(
                input_path=in_path,
                reference_path=ref_path,
                nome_col=nome_col_inferred,
                cnes_col=cnes_col_inferred,
                threshold=threshold,
                fill_cnes_if_empty=fill_cnes,
                # map_file usa map_dataframe internamente com top_n default; map_file does not accept top_n param currently
            )
        except Exception as e:
            raise HTTPException(status_code=500, detail=str(e))

        # mover resultado para pasta outputs e retornar URL de download
        root = Path(__file__).resolve().parents[1]
        outputs = root / "outputs"
        outputs.mkdir(parents=True, exist_ok=True)
        new_name = f"{uuid4().hex}_{result.output_path.name}"
        dest = outputs / new_name
        shutil.move(str(result.output_path), str(dest))

        return JSONResponse(
            content={
                "output_file": str(dest.name),
                "download_url": f"/download/{dest.name}",
                "total": result.total,
                "exact_matches": result.exact_matches,
                "fuzzy_matches": result.fuzzy_matches,
                "no_matches": result.no_matches,
            }
        )


@app.get("/download/{filename}")
async def download_file(filename: str):
    root = Path(__file__).resolve().parents[1]
    outputs = root / "outputs"
    file_path = outputs / filename
    if not file_path.exists():
        raise HTTPException(status_code=404, detail="File not found")
    return FileResponse(path=str(file_path), filename=filename, media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")



@app.post("/preview")
async def preview_endpoint(
    file: UploadFile = File(...),
    reference: UploadFile | None = File(None),
    rows: int = Form(5),
    threshold: int = Form(80),
    top_n: int = Form(3),
    fill_cnes: bool = Form(True),
):
    """Retorna uma pré-visualização (primeiras `rows` linhas) das duas planilhas e colunas inferidas."""
    try:
        import pandas as pd

        # salvar temporariamente
        import tempfile, shutil
        from pathlib import Path

        with tempfile.TemporaryDirectory() as tmpdir:
            in_path = Path(tmpdir) / (file.filename or "input.xlsx")
            with open(in_path, "wb") as f:
                shutil.copyfileobj(file.file, f)

            try:
                df_in = pd.read_excel(in_path)
            except Exception as e:
                raise HTTPException(status_code=400, detail=f"Não foi possível ler o arquivo de entrada: {e}")

            ref_df = None
            if reference is not None:
                ref_path = Path(tmpdir) / (reference.filename or "ref.xlsx")
                with open(ref_path, "wb") as f:
                    shutil.copyfileobj(reference.file, f)
                try:
                    ref_df = _load_reference(ref_path)
                except Exception:
                    # tentar ler como DataFrame bruto
                    try:
                        ref_df = pd.read_excel(ref_path)
                    except Exception:
                        try:
                            ref_df = pd.read_csv(ref_path)
                        except Exception as e:
                            raise HTTPException(status_code=400, detail=f"Não foi possível ler a base de referência: {e}")

            # preparar previews
            # gerar previews
            left_preview = df_in.head(rows).copy()
            right_preview = ref_df.head(rows).copy() if ref_df is not None else None

            # inferir colunas de interesse (reusar a mesma heurística)
            lower_cols = {str(c).lower(): c for c in df_in.columns}
            nome_col_inferred = next((lower_cols[c] for c in ("nome", "nome_unidade", "unidade") if c in lower_cols), df_in.columns[1] if len(df_in.columns) > 1 else df_in.columns[0])
            cnes_col_inferred = next((lower_cols[c] for c in ("cnes", "codigo", "cod") if c in lower_cols), df_in.columns[0])

            # executar mapeamento somente sobre as linhas de preview para mostrar comparação
            try:
                mapped_df, stats = map_dataframe(
                    left_preview,
                    reference_df=right_preview if right_preview is not None else None,
                    nome_col=str(nome_col_inferred),
                    cnes_col=str(cnes_col_inferred),
                    threshold=threshold,
                    top_n=top_n,
                    fill_cnes_if_empty=fill_cnes,
                )
            except Exception as e:
                raise HTTPException(status_code=500, detail=f"Erro ao mapear preview: {e}")

            return JSONResponse(
                content={
                    "left_preview": left_preview.head(rows).fillna("").to_dict(orient="records"),
                    "right_preview": right_preview.head(rows).fillna("").to_dict(orient="records") if right_preview is not None else [],
                    "mapped_preview": mapped_df.head(rows).fillna("").to_dict(orient="records"),
                    "left_columns": list(df_in.columns.astype(str)),
                    "right_columns": list(ref_df.columns.astype(str)) if ref_df is not None else [],
                    "inferred": {"nome_col": str(nome_col_inferred), "cnes_col": str(cnes_col_inferred)},
                    "stats": stats,
                }
            )
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))
