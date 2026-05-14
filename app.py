from fastapi import FastAPI, UploadFile, File, HTTPException
from fastapi.responses import FileResponse
from fastapi.middleware.cors import CORSMiddleware
from fastapi.staticfiles import StaticFiles
from pathlib import Path

from agrupador import processar_arquivo

app = FastAPI()

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_methods=["*"],
    allow_headers=["*"],
)

UPLOADS = Path("uploads")
RESULTADOS = Path("resultados")

UPLOADS.mkdir(exist_ok=True)
RESULTADOS.mkdir(exist_ok=True)


@app.post("/upload")
async def upload_planilha(file: UploadFile = File(...)):

    if not file.filename.lower().endswith(('.xlsx', '.xls')):
        raise HTTPException(status_code=400, detail="Envie um arquivo .xlsx ou .xls")

    caminho_entrada = UPLOADS / file.filename
    caminho_saida   = RESULTADOS / f"resultado_{file.filename}"

    try:
        with open(caminho_entrada, "wb") as buffer:
            buffer.write(await file.read())

        processar_arquivo(caminho_entrada, caminho_saida)

    except ValueError as e:
        raise HTTPException(status_code=422, detail=str(e))

    except Exception as e:
        import traceback
        print("ERRO AO PROCESSAR:", traceback.format_exc())
        raise HTTPException(status_code=500, detail=f"Erro interno ao processar planilha: {str(e)}")

    return FileResponse(
        path=caminho_saida,
        filename="resultado.xlsx",
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


# Serve o frontend — deve ficar SEMPRE por último
@app.get("/")
async def root():
    return FileResponse("front/index.html")

app.mount("/", StaticFiles(directory="front"), name="front")