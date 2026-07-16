# -*- coding: utf-8 -*-
"""
main.py — API FastAPI para preenchimento de campos {rótulo} em .docx
preservando a formatação original, baseada no notebook
preenchimento_docx.ipynb.
"""

import io
import json
import logging
import os
from typing import Optional

from fastapi import FastAPI, File, Form, HTTPException, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import StreamingResponse
from pydantic import ValidationError

from .docx_filler import DocumentProcessor, MissingAnswerError
from .models import ExtractFieldsResponse, FillFieldsRequest

logging.basicConfig(level=os.getenv("LOG_LEVEL", "INFO"))
logger = logging.getLogger("docx_filler_api")

MAX_FILE_SIZE_MB = int(os.getenv("MAX_FILE_SIZE_MB", "20"))
MAX_FILE_SIZE_BYTES = MAX_FILE_SIZE_MB * 1024 * 1024
ALLOWED_CONTENT_TYPES = {
    "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    "application/octet-stream",  # alguns clientes/browsers enviam isso para .docx
}

app = FastAPI(
    title="Preenchimento de DOCX API",
    description=(
        "API para identificar e preencher campos delimitados por chaves "
        "{rótulo} em documentos Word (.docx), preservando a formatação "
        "original de cada campo."
    ),
    version="1.0.0",
)

app.add_middleware(
    CORSMiddleware,
    allow_origins=os.getenv("CORS_ORIGINS", "*").split(","),
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)


async def _read_and_validate_docx(file: UploadFile) -> bytes:
    if not file.filename.lower().endswith(".docx"):
        raise HTTPException(status_code=400, detail="O arquivo enviado precisa ter extensão .docx")

    if file.content_type not in ALLOWED_CONTENT_TYPES:
        logger.warning("Content-Type inesperado: %s (prosseguindo mesmo assim)", file.content_type)

    content = await file.read()
    if len(content) == 0:
        raise HTTPException(status_code=400, detail="Arquivo vazio.")
    if len(content) > MAX_FILE_SIZE_BYTES:
        raise HTTPException(
            status_code=413,
            detail=f"Arquivo excede o limite de {MAX_FILE_SIZE_MB} MB.",
        )
    return content


@app.get("/health", tags=["infra"])
async def health() -> dict:
    return {"status": "ok"}


@app.post(
    "/extract-fields",
    response_model=ExtractFieldsResponse,
    tags=["docx"],
    summary="Extrai os rótulos {campo} presentes no documento",
)
async def extract_fields(file: UploadFile = File(..., description=".docx original")):
    content = await _read_and_validate_docx(file)
    try:
        processor = DocumentProcessor(io.BytesIO(content))
        fields = processor.extract_labels()
    except Exception as exc:  # noqa: BLE001
        logger.exception("Falha ao ler o .docx")
        raise HTTPException(status_code=422, detail=f"Não foi possível ler o documento: {exc}") from exc

    return ExtractFieldsResponse(fields=fields, count=len(fields))


@app.post(
    "/fill-fields",
    tags=["docx"],
    summary="Preenche os campos {campo} do documento e devolve o .docx resultante",
    responses={
        200: {
            "content": {
                "application/vnd.openxmlformats-officedocument.wordprocessingml.document": {}
            },
            "description": "Arquivo .docx preenchido",
        }
    },
)
async def fill_fields(
    file: UploadFile = File(..., description=".docx original"),
    answers: str = Form(
        ..., description='JSON com o mapa rótulo -> valor, ex.: {"Nome completo do cliente": "Maria Silva"}'
    ),
    strict: bool = Form(False, description="Erro 422 se faltar resposta para algum campo"),
    default: str = Form("", description="Valor padrão para campos sem resposta (quando strict=False)"),
    output_filename: Optional[str] = Form(None, description="Nome do arquivo de saída"),
):
    content = await _read_and_validate_docx(file)

    try:
        answers_dict = json.loads(answers)
        if not isinstance(answers_dict, dict):
            raise ValueError("O campo 'answers' precisa ser um objeto JSON {rótulo: valor}.")
        FillFieldsRequest(answers=answers_dict, strict=strict, default=default,
                           output_filename=output_filename)
    except (json.JSONDecodeError, ValueError, ValidationError) as exc:
        raise HTTPException(status_code=400, detail=f"'answers' inválido: {exc}") from exc

    try:
        processor = DocumentProcessor(io.BytesIO(content))
        processor.fill(answers_dict, strict=strict, default=default)
        result_bytes = processor.save_to_bytes()
    except MissingAnswerError as exc:
        raise HTTPException(
            status_code=422,
            detail=f"Falta resposta para o campo obrigatório: '{exc.args[0]}'",
        ) from exc
    except Exception as exc:  # noqa: BLE001
        logger.exception("Falha ao preencher o .docx")
        raise HTTPException(status_code=422, detail=f"Não foi possível processar o documento: {exc}") from exc

    filename = output_filename or f"preenchido_{file.filename}"
    if not filename.lower().endswith(".docx"):
        filename += ".docx"

    return StreamingResponse(
        io.BytesIO(result_bytes),
        media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )
