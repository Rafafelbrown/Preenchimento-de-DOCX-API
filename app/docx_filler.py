# -*- coding: utf-8 -*-
"""
docx_filler.py
======================================================================
Preenchimento de campos delimitados por chaves { } em documentos Word
(.docx), preservando integralmente a formatação original de cada campo
(fonte, tamanho, cor, negrito, itálico, sublinhado etc.).

Esta é a versão "de biblioteca" (sem input() interativo) do notebook
original preenchimento_docx.ipynb, pensada para ser usada por trás de
uma API (FastAPI). A lógica de identificação/edição dos runs do
python-docx foi mantida como estava; o que mudou foi a forma de obter
as respostas: em vez de perguntar no console, elas chegam prontas em
um dicionário {rótulo: valor}.
======================================================================
"""

from __future__ import annotations

import io
import re
from dataclasses import dataclass
from typing import Dict, Iterable, List, Tuple

from docx import Document
from docx.text.paragraph import Paragraph
from docx.text.run import Run

# ----------------------------------------------------------------------
# Padrão que identifica campos no formato {texto da instrução}
# (não permite chaves aninhadas)
# ----------------------------------------------------------------------
PLACEHOLDER_PATTERN = re.compile(r"\{([^{}]+)\}")


@dataclass
class RunSpan:
    """Associa um intervalo [start, end) do texto consolidado do
    parágrafo ao 'run' (unidade mínima de formatação do python-docx)
    que efetivamente contém aquele trecho de texto."""
    start: int
    end: int
    run: Run


class RunSpanMapper:
    """Reconstrói o texto completo de um parágrafo concatenando os
    textos de todos os seus runs, e devolve o mapeamento de cada
    posição de caractere para o run correspondente.

    Isso é necessário porque o Word frequentemente quebra um mesmo
    trecho visual de texto em vários runs internos (por corretor
    ortográfico, edições incrementais, etc.), então não é seguro
    assumir que um placeholder {texto} está inteiramente contido em
    um único run.
    """

    @staticmethod
    def map_paragraph(paragraph: Paragraph) -> Tuple[str, List[RunSpan]]:
        full_text = ""
        spans: List[RunSpan] = []
        for run in paragraph.runs:
            start = len(full_text)
            full_text += run.text
            end = len(full_text)
            spans.append(RunSpan(start, end, run))
        return full_text, spans


class PlaceholderExtractor:
    """Localiza todas as ocorrências de {texto} dentro de uma string."""

    def __init__(self, pattern: re.Pattern = PLACEHOLDER_PATTERN):
        self.pattern = pattern

    def find(self, text: str) -> List[re.Match]:
        return list(self.pattern.finditer(text))


class AnswerProvider:
    """Fornece a resposta para cada rótulo (texto entre chaves).

    Substitui o antigo `InteractivePrompter` baseado em input(): aqui as
    respostas já chegam prontas (ex.: enviadas via requisição HTTP).
    Rótulos sem resposta correspondente permanecem em branco por padrão,
    a menos que `strict=True`, caso em que uma exceção é levantada.
    """

    def __init__(self, answers: Dict[str, str], strict: bool = False, default: str = ""):
        # normaliza as chaves (mesmo critério usado para descobrir os campos)
        self._answers = {k.strip(): v for k, v in answers.items()}
        self._used: Dict[str, str] = {}
        self.strict = strict
        self.default = default

    def get(self, label: str) -> str:
        key = label.strip()
        if key in self._answers:
            value = self._answers[key]
        elif self.strict:
            raise MissingAnswerError(key)
        else:
            value = self.default
        self._used[key] = value
        return value

    @property
    def used_labels(self) -> Dict[str, str]:
        return dict(self._used)


class MissingAnswerError(KeyError):
    """Levantada quando strict=True e falta a resposta de um rótulo."""


class FormattedReplacer:
    """Substitui o texto de cada placeholder pela resposta correspondente
    SEM criar nenhum run novo: apenas o conteúdo textual do(s) run(s)
    originais é alterado. Como toda propriedade de estilo (rPr: fonte,
    tamanho, cor, negrito, itálico, sublinhado...) vive no próprio run
    e não é tocada, a formatação original é preservada com exatidão.

    Quando um placeholder atravessa mais de um run, o run inicial
    recebe o prefixo + a resposta (com a formatação do início do
    campo), o run final recebe apenas o sufixo, e os runs
    intermediários são esvaziados.
    """

    def replace_in_paragraph(self, paragraph: Paragraph,
                              provider: AnswerProvider) -> int:
        full_text, spans = RunSpanMapper.map_paragraph(paragraph)
        matches = PlaceholderExtractor().find(full_text)
        if not matches:
            return 0

        count = 0
        # processa de trás para frente para não invalidar os offsets
        # dos matches ainda não tratados
        for match in reversed(matches):
            m_start, m_end = match.span()
            label = match.group(1)
            answer = provider.get(label)

            overlapping = [s for s in spans if s.end > m_start and s.start < m_end]
            if not overlapping:
                continue

            first, last = overlapping[0], overlapping[-1]
            prefix = first.run.text[: max(0, m_start - first.start)]
            suffix = last.run.text[max(0, m_end - last.start):]

            if first is last:
                first.run.text = prefix + answer + suffix
            else:
                first.run.text = prefix + answer
                last.run.text = suffix
                for mid in overlapping[1:-1]:
                    mid.run.text = ""
            count += 1
        return count


class DocumentProcessor:
    """Orquestra todo o fluxo: abre o .docx, varre parágrafos do corpo,
    de tabelas (inclusive aninhadas), cabeçalhos e rodapés, e aplica
    substituições ou apenas extrai os rótulos encontrados.
    """

    def __init__(self, source: "str | io.BytesIO"):
        self.document = Document(source)
        self.replacer = FormattedReplacer()
        self.total_replacements = 0

    # ---------------------------------------------------------- varredura
    def _iter_table_paragraphs(self, table) -> Iterable[Paragraph]:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    yield p
                for nested_table in cell.tables:
                    yield from self._iter_table_paragraphs(nested_table)

    def _iter_paragraphs(self) -> Iterable[Paragraph]:
        for p in self.document.paragraphs:
            yield p
        for table in self.document.tables:
            yield from self._iter_table_paragraphs(table)
        for section in self.document.sections:
            for p in section.header.paragraphs:
                yield p
            for p in section.footer.paragraphs:
                yield p

    # ------------------------------------------------------------ extract
    def extract_labels(self) -> List[str]:
        """Retorna os rótulos únicos encontrados no documento, na ordem
        da primeira ocorrência."""
        seen: Dict[str, None] = {}
        for paragraph in self._iter_paragraphs():
            full_text, _ = RunSpanMapper.map_paragraph(paragraph)
            for match in PlaceholderExtractor().find(full_text):
                label = match.group(1).strip()
                seen.setdefault(label, None)
        return list(seen.keys())

    # ------------------------------------------------------------- fill
    def fill(self, answers: Dict[str, str], strict: bool = False,
              default: str = "") -> AnswerProvider:
        provider = AnswerProvider(answers, strict=strict, default=default)
        for paragraph in self._iter_paragraphs():
            self.total_replacements += self.replacer.replace_in_paragraph(
                paragraph, provider
            )
        return provider

    def save_to_bytes(self) -> bytes:
        buffer = io.BytesIO()
        self.document.save(buffer)
        return buffer.getvalue()
