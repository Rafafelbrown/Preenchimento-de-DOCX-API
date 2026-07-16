# -*- coding: utf-8 -*-
from typing import Dict, List, Optional

from pydantic import BaseModel, Field


class ExtractFieldsResponse(BaseModel):
    fields: List[str] = Field(
        ..., description="Rótulos únicos encontrados no documento, na ordem de aparição."
    )
    count: int = Field(..., description="Quantidade de rótulos únicos encontrados.")


class FillFieldsRequest(BaseModel):
    answers: Dict[str, str] = Field(
        ..., description="Mapa rótulo -> valor de preenchimento. As chaves devem "
                          "corresponder exatamente ao texto dentro de {chaves} no documento."
    )
    strict: bool = Field(
        False, description="Se True, retorna erro 422 quando algum campo do "
                            "documento não tiver resposta correspondente em `answers`."
    )
    default: str = Field(
        "", description="Valor usado para campos sem resposta quando strict=False."
    )
    output_filename: Optional[str] = Field(
        None, description="Nome do arquivo de saída (opcional). Se omitido, usa "
                           "'preenchido_<nome original>.docx'."
    )


class ErrorResponse(BaseModel):
    detail: str
