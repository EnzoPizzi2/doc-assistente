# -*- coding: utf-8 -*-
"""Certificate generation engine for the NR automation screen."""
from __future__ import annotations

import json
import re
import shutil
import unicodedata
import zipfile
from dataclasses import asdict, dataclass
from datetime import date, datetime
from pathlib import Path
from typing import Any, Callable, Iterable

import fitz  # PyMuPDF
from openpyxl import load_workbook


REQUIRED_COLUMNS = {"nome", "cpf", "curso", "inicio", "termino"}

COLUMN_ALIASES = {
    "nome": {
        "nome",
        "nome completo",
        "aluno",
        "participante",
        "colaborador",
        "funcionario",
        "empregado",
        "trabalhador",
    },
    "cpf": {
        "cpf",
        "documento",
        "cpf cnpj",
        "cpf ou cnpj",
        "cpf participante",
        "cpf aluno",
        "n cpf",
        "numero cpf",
        "doc",
        "rg cpf",
    },
    "curso": {
        "curso",
        "curso nr",
        "treinamento",
        "norma",
        "nr",
        "nome do curso",
        "tipo de curso",
        "capacitacao",
    },
    "inicio": {
        "inicio",
        "data inicio",
        "data de inicio",
        "data inicial",
        "inicio curso",
        "inicio do curso",
        "data matricula",
        "data de matricula",
        "matricula",
        "data realizacao",
        "data de realizacao",
    },
    "termino": {
        "termino",
        "término",
        "data termino",
        "data de termino",
        "data final",
        "fim",
        "data fim",
        "conclusao",
        "data conclusao",
        "data de conclusao",
        "data de conclusão",
        "termino curso",
        "termino do curso",
    },
}


@dataclass(frozen=True)
class NRCourse:
    code: str
    official_name: str
    folder_name: str


COURSES: dict[str, NRCourse] = {
    "6": NRCourse(
        code="6",
        official_name="NR 6 - Equipamento de Protecao Individual (EPI)",
        folder_name="NR 6 - Equipamento de Protecao Individual (EPI)",
    ),
    "10": NRCourse(
        code="10",
        official_name="NR 10 - Segurança em Instalações e Serviços com Eletricidade",
        folder_name="NR 10 - Seguranca em Instalacoes e Servicos com Eletricidade",
    ),
    "12": NRCourse(
        code="12",
        official_name="NR 12 - Segurança no Trabalho em Máquinas e Equipamentos",
        folder_name="NR 12 - Seguranca no Trabalho em Maquinas e Equipamentos",
    ),
    "18": NRCourse(
        code="18",
        official_name="NR 18 - Integração de Segurança na Construção Civil",
        folder_name="NR 18 - Integracao de Seguranca na Construcao Civil",
    ),
    "35": NRCourse(
        code="35",
        official_name="NR 35 - Trabalho em Altura",
        folder_name="NR 35 - Trabalho em Altura",
    ),
}


ANCHOR_ALTERNATIVES = {
    "confere": [
        "Confere o presente certificado à",
        "Confere o presente certificado a",
        "Confere o presente certificado",
    ],
    "cpf": ["CPF:"],
    "matricula": ["Data de Matrícula:", "Data de Matricula:"],
    "conclusao": ["Data de Conclusão:", "Data de Conclusao:"],
    "participante": ["Participante"],
}


@dataclass
class NRStudent:
    row_number: int
    nome: str
    cpf: str
    curso: str
    inicio: str
    termino: str

    @property
    def course_code(self) -> str:
        return course_code_from_text(self.curso)


@dataclass
class NRValidationResult:
    total_rows: int
    students: list[NRStudent]
    errors: list[str]
    warnings: list[str]
    missing_templates: list[str]

    @property
    def valid(self) -> bool:
        return not self.errors and not self.missing_templates and bool(self.students)


@dataclass
class NRCertificateResult:
    row_number: int
    nome: str
    cpf: str
    curso: str
    status: str
    pdf_path: str = ""
    pdf_copy_path: str = ""
    error: str = ""


@dataclass
class NRGenerationResult:
    started_at: str
    finished_at: str
    output_dir: str
    pdf_copy_dir: str
    zip_path: str
    summary_json: str
    generated_count: int
    copied_count: int
    error_count: int
    warnings: list[str]
    results: list[NRCertificateResult]


def normalizar_texto(value: Any) -> str:
    if value is None:
        return ""
    text = str(value)
    text = (
        text.replace("–", "-")
        .replace("—", "-")
        .replace("−", "-")
        .replace("\u00a0", " ")
    )
    text = unicodedata.normalize("NFKD", text).encode("ascii", "ignore").decode("ascii")
    text = text.lower()
    text = re.sub(r"[^a-z0-9]+", " ", text)
    return re.sub(r"\s+", " ", text).strip()


def nome_arquivo_seguro(text: str) -> str:
    text = str(text or "").strip()
    text = re.sub(r'[<>:"/\\|?*]', "", text)
    text = re.sub(r"\s+", " ", text)
    return text[:160] or "arquivo"


def _excel_date_from_serial(value: int | float) -> str:
    # openpyxl usually returns datetime/date for date-formatted cells. This fallback
    # keeps old numeric workbooks usable when the date style was lost.
    try:
        from openpyxl.utils.datetime import from_excel

        return from_excel(value).strftime("%d/%m/%Y")
    except Exception:
        return str(value)


def formatar_data(value: Any, number_format: str = "") -> str:
    if value is None:
        return ""
    if isinstance(value, datetime):
        return value.strftime("%d/%m/%Y")
    if isinstance(value, date):
        return value.strftime("%d/%m/%Y")
    if isinstance(value, (int, float)) and ("d" in number_format.lower() or "y" in number_format.lower()):
        return _excel_date_from_serial(value)
    text = str(value).strip()
    if not text:
        return ""
    for fmt in ("%d/%m/%Y", "%d/%m/%y", "%Y-%m-%d"):
        try:
            return datetime.strptime(text[:10], fmt).strftime("%d/%m/%Y")
        except ValueError:
            pass
    return text


def _cell_text(value: Any, *, number_format: str = "") -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        text = str(int(value))
    else:
        text = str(value).strip()
    fmt = number_format or ""
    zero_count = fmt.count("0")
    if zero_count > len(text) and text.isdigit():
        return text.zfill(zero_count)
    return text


def _canonical_header(value: Any) -> str:
    normalized = normalizar_texto(value)
    if not normalized:
        return ""
    for canonical, aliases in COLUMN_ALIASES.items():
        if normalized in {normalizar_texto(alias) for alias in aliases}:
            return canonical
    return ""


def _accepted_columns_text() -> str:
    groups = []
    for canonical in sorted(REQUIRED_COLUMNS):
        aliases = ", ".join(sorted(COLUMN_ALIASES[canonical]))
        groups.append(f"{canonical}: {aliases}")
    return " | ".join(groups)


def _find_header_row(sheet) -> tuple[int, dict[str, int]]:
    best_row_number = 1
    best_headers: dict[str, int] = {}
    max_scan = min(sheet.max_row or 1, 10)
    for row_number, row in enumerate(sheet.iter_rows(min_row=1, max_row=max_scan), start=1):
        headers: dict[str, int] = {}
        for col_index, cell in enumerate(row, start=1):
            canonical = _canonical_header(cell.value)
            if canonical and canonical not in headers:
                headers[canonical] = col_index
        if len(headers) > len(best_headers):
            best_row_number = row_number
            best_headers = headers
        if REQUIRED_COLUMNS <= set(headers):
            return row_number, headers
    return best_row_number, best_headers


def course_code_from_text(course: Any) -> str:
    normalized = normalizar_texto(course)
    match = re.search(r"\bnr\s*0?(\d{1,2})\b", normalized)
    if match:
        code = match.group(1)
        if code in COURSES:
            return code
    for code, definition in COURSES.items():
        if normalizar_texto(definition.official_name) in normalized:
            return code
    raise ValueError(f"Curso nao suportado: {course}")


def nome_oficial_nr(course: Any) -> str:
    return COURSES[course_code_from_text(course)].official_name


def _template_candidates(templates_dir: Path, course: NRCourse) -> Iterable[Path]:
    if not templates_dir.exists():
        return []
    normalized_code = f"nr {course.code}"
    files = sorted(templates_dir.glob("*.pdf"))
    exact = [
        path
        for path in files
        if normalizar_texto(path.stem) == normalizar_texto(course.official_name)
    ]
    partial = [
        path
        for path in files
        if normalized_code in normalizar_texto(path.stem)
    ]
    return exact + [path for path in partial if path not in exact]


def escolher_template(course: Any, templates_dir: Path) -> Path:
    definition = COURSES[course_code_from_text(course)]
    candidates = list(_template_candidates(templates_dir, definition))
    if candidates:
        return candidates[0]
    raise FileNotFoundError(
        f"Template do curso {definition.official_name} nao encontrado em {templates_dir}."
    )


def carregar_planilha(excel_path: Path) -> list[NRStudent]:
    if not excel_path.is_file():
        raise FileNotFoundError(f"Planilha nao encontrada: {excel_path}")

    workbook = load_workbook(excel_path, data_only=True, read_only=True)
    try:
        sheet = workbook.active
        header_row, headers = _find_header_row(sheet)

        missing = REQUIRED_COLUMNS - set(headers)
        if missing:
            raise ValueError(
                "A planilha nao possui estas colunas obrigatorias: "
                + ", ".join(sorted(missing))
                + ". Cabecalhos aceitos: "
                + _accepted_columns_text()
            )

        students: list[NRStudent] = []
        for row_number, row in enumerate(sheet.iter_rows(min_row=header_row + 1), start=header_row + 1):
            values = {}
            for key in REQUIRED_COLUMNS:
                cell = row[headers[key] - 1]
                if key in {"inicio", "termino"}:
                    values[key] = formatar_data(cell.value, cell.number_format)
                else:
                    values[key] = _cell_text(cell.value, number_format=cell.number_format).strip()

            if not any(values.values()):
                continue
            missing_values = [key for key, value in values.items() if not value]
            if missing_values:
                # Keep the row visible to the user through validation errors instead
                # of silently dropping a student.
                values["_missing_values"] = ", ".join(sorted(missing_values))

            students.append(
                NRStudent(
                    row_number=row_number,
                    nome=values.get("nome", ""),
                    cpf=values.get("cpf", ""),
                    curso=values.get("curso", ""),
                    inicio=values.get("inicio", ""),
                    termino=values.get("termino", ""),
                )
            )
    finally:
        workbook.close()

    return students


def validar_planilha(excel_path: Path, templates_dir: Path, assinatura_path: Path | None = None) -> NRValidationResult:
    errors: list[str] = []
    warnings: list[str] = []
    missing_templates: list[str] = []
    students: list[NRStudent] = []

    try:
        students = carregar_planilha(excel_path)
    except Exception as exc:
        return NRValidationResult(
            total_rows=0,
            students=[],
            errors=[str(exc)],
            warnings=[],
            missing_templates=[],
        )

    if not students:
        errors.append("Nenhuma linha preenchida encontrada na planilha.")

    for student in students:
        missing_values = [
            name
            for name, value in {
                "nome": student.nome,
                "cpf": student.cpf,
                "curso": student.curso,
                "inicio": student.inicio,
                "termino": student.termino,
            }.items()
            if not value
        ]
        if missing_values:
            errors.append(
                f"Linha {student.row_number}: campos vazios: {', '.join(missing_values)}."
            )
            continue
        try:
            escolher_template(student.curso, templates_dir)
        except FileNotFoundError as exc:
            text = str(exc)
            if text not in missing_templates:
                missing_templates.append(text)
        except ValueError as exc:
            errors.append(f"Linha {student.row_number}: {exc}")

    if assinatura_path and not assinatura_path.is_file():
        warnings.append(
            f"Assinatura nao encontrada em {assinatura_path}. Os certificados serao gerados sem assinatura."
        )

    return NRValidationResult(
        total_rows=len(students),
        students=students,
        errors=errors,
        warnings=warnings,
        missing_templates=missing_templates,
    )


def _search_anchor_by_line(page: fitz.Page, alternatives: list[str]) -> fitz.Rect | None:
    wanted = [normalizar_texto(item) for item in alternatives]
    data = page.get_text("dict")
    for block in data.get("blocks", []):
        for line in block.get("lines", []):
            line_text = "".join(span.get("text", "") for span in line.get("spans", []))
            normalized_line = normalizar_texto(line_text)
            if any(target and target in normalized_line for target in wanted):
                rect = None
                for span in line.get("spans", []):
                    bbox = fitz.Rect(span["bbox"])
                    rect = bbox if rect is None else rect | bbox
                if rect is not None:
                    return rect
    return None


def localizar_ancoras(page: fitz.Page) -> dict[str, fitz.Rect]:
    anchors: dict[str, fitz.Rect] = {}
    for key, alternatives in ANCHOR_ALTERNATIVES.items():
        rect = None
        for text in alternatives:
            matches = page.search_for(text)
            if matches:
                rect = matches[0]
                break
        if rect is None:
            rect = _search_anchor_by_line(page, alternatives)
        if rect is None:
            raise ValueError(f'Nao encontrei a ancora "{alternatives[0]}" na pagina 1 do PDF.')
        anchors[key] = rect
    return anchors


def inserir_texto_ajustado(
    page: fitz.Page,
    rect: fitz.Rect,
    text: str,
    max_size: int,
    min_size: int,
    align: int = 0,
) -> int:
    for size in range(max_size, min_size - 1, -1):
        result = page.insert_textbox(
            rect,
            str(text),
            fontsize=size,
            fontname="Helvetica-Bold",
            align=align,
            color=(0, 0, 0),
            overlay=True,
        )
        if result >= 0:
            return size
    page.insert_textbox(
        rect,
        str(text),
        fontsize=min_size,
        fontname="Helvetica-Bold",
        align=align,
        color=(0, 0, 0),
        overlay=True,
    )
    return min_size


def inserir_assinatura(page: fitz.Page, signature_path: Path | None) -> str:
    if not signature_path or not signature_path.is_file():
        return "Assinatura ausente; certificado gerado sem imagem de assinatura."

    # The responsible institution signature is part of every DOC template and
    # must remain untouched. The digital signature belongs on the blank
    # instructor line on the right.
    instructor_lines = []
    for drawing in page.get_drawings():
        line = drawing["rect"]
        is_horizontal_line = line.width > page.rect.width * 0.12 and line.height <= 4
        is_instructor_area = line.x0 > page.rect.width * 0.60 and line.y0 > page.rect.height * 0.65
        if is_horizontal_line and is_instructor_area:
            instructor_lines.append(line)

    if instructor_lines:
        line = max(instructor_lines, key=lambda item: item.x0)
        rect = fitz.Rect(line.x0, line.y0 - 150, line.x1, line.y0 - 8)
    else:
        # Fallback for a future template with vector lines encoded differently.
        rect = fitz.Rect(
            page.rect.width * 0.682,
            page.rect.height * 0.68,
            page.rect.width * 0.88,
            page.rect.height * 0.795,
        )
    try:
        page.insert_image(rect, filename=str(signature_path), keep_proportion=True, overlay=True)
    except Exception as exc:
        return f"Nao foi possivel inserir assinatura: {exc}"
    return ""


def _nr6_date_value_rect(page: fitz.Page, label: str) -> fitz.Rect:
    """Return the printed underscore area for one NR 6 date label."""
    wanted = normalizar_texto(label)
    for block in page.get_text("dict").get("blocks", []):
        for line in block.get("lines", []):
            line_text = "".join(span.get("text", "") for span in line.get("spans", []))
            if wanted not in normalizar_texto(line_text):
                continue
            for span in line.get("spans", []):
                if "_" in span.get("text", ""):
                    return fitz.Rect(span["bbox"])
    raise ValueError(f'Nao encontrei os sublinhados do campo "{label}" no modelo NR 6.')


def _preencher_nr6(page: fitz.Page, student: NRStudent, signature_path: Path | None) -> list[str]:
    """Fill the dedicated labels used by the NR 6 certificate model."""
    warnings: list[str] = []
    anchors = {
        "nome": _search_anchor_by_line(page, ["Nome do participante:"]),
        "cpf": _search_anchor_by_line(page, ["CPF:"]),
        "inicio": _search_anchor_by_line(page, ["Data de realizacao:"]),
        "termino": _search_anchor_by_line(page, ["Data de conclusao:"]),
    }
    missing = [key for key, rect in anchors.items() if rect is None]
    if missing:
        raise ValueError(
            "Nao encontrei os campos do modelo NR 6: " + ", ".join(missing) + "."
        )

    nome = anchors["nome"]
    cpf = anchors["cpf"]
    inicio = anchors["inicio"]
    termino = anchors["termino"]

    inserir_texto_ajustado(
        page,
        fitz.Rect(nome.x1 + 18, nome.y0 - 3, page.rect.width - 260, nome.y1 + 4),
        student.nome,
        max_size=23,
        min_size=14,
        align=0,
    )
    inserir_texto_ajustado(
        page,
        fitz.Rect(cpf.x1 + 14, cpf.y0 - 3, page.rect.width - 390, cpf.y1 + 4),
        student.cpf,
        max_size=22,
        min_size=15,
        align=0,
    )

    # Cover only the printed underscores, preserving the original date labels.
    for label, anchor, value in (
        ("Data de realizacao:", inicio, student.inicio),
        ("Data de conclusao:", termino, student.termino),
    ):
        underscore_rect = _nr6_date_value_rect(page, label)
        value_rect = fitz.Rect(
            underscore_rect.x0 - 2,
            anchor.y0 - 2,
            underscore_rect.x1 + 8,
            anchor.y1 + 3,
        )
        page.draw_rect(value_rect, color=None, fill=(1, 1, 1), overlay=True)
        inserir_texto_ajustado(
            page,
            value_rect,
            value,
            max_size=22,
            min_size=15,
            align=1,
        )

    warning = inserir_assinatura(page, signature_path)
    if warning:
        warnings.append(f"Linha {student.row_number}: {warning}")
    return warnings


def preencher_primeira_pagina(page: fitz.Page, student: NRStudent, signature_path: Path | None) -> list[str]:
    if student.course_code == "6":
        return _preencher_nr6(page, student, signature_path)

    warnings: list[str] = []
    anchors = localizar_ancoras(page)
    rect_nome = fitz.Rect(
        anchors["confere"].x0 - 120,
        anchors["confere"].y1 + 8,
        anchors["confere"].x1 + 120,
        anchors["cpf"].y0 - 8,
    )
    rect_cpf = fitz.Rect(
        anchors["cpf"].x1 + 15,
        anchors["cpf"].y0 - 4,
        anchors["cpf"].x1 + 360,
        anchors["cpf"].y1 + 6,
    )
    rect_matricula = fitz.Rect(
        anchors["matricula"].x1 + 20,
        anchors["matricula"].y0 - 4,
        anchors["matricula"].x1 + 320,
        anchors["matricula"].y1 + 6,
    )
    rect_conclusao = fitz.Rect(
        anchors["conclusao"].x1 + 20,
        anchors["conclusao"].y0 - 4,
        anchors["conclusao"].x1 + 320,
        anchors["conclusao"].y1 + 6,
    )

    inserir_texto_ajustado(page, rect_nome, student.nome, max_size=30, min_size=20, align=1)
    inserir_texto_ajustado(page, rect_cpf, student.cpf, max_size=24, min_size=18, align=0)
    inserir_texto_ajustado(page, rect_matricula, student.inicio, max_size=24, min_size=18, align=0)
    inserir_texto_ajustado(page, rect_conclusao, student.termino, max_size=24, min_size=18, align=0)
    warning = inserir_assinatura(page, signature_path)
    if warning:
        warnings.append(f"Linha {student.row_number}: {warning}")
    return warnings


def unique_path(path: Path) -> Path:
    if not path.exists():
        return path
    for index in range(2, 1000):
        candidate = path.with_name(f"{path.stem} ({index}){path.suffix}")
        if not candidate.exists():
            return candidate
    raise RuntimeError(f"Nao consegui criar nome unico para {path}")


def gerar_certificado(
    student: NRStudent,
    templates_dir: Path,
    signature_path: Path | None,
    output_dir: Path,
) -> tuple[Path, list[str]]:
    template_path = escolher_template(student.curso, templates_dir)
    course = COURSES[student.course_code]
    course_dir = output_dir / course.folder_name
    course_dir.mkdir(parents=True, exist_ok=True)
    filename = f"{nome_arquivo_seguro(student.nome)} - {course.folder_name}.pdf"
    destination = unique_path(course_dir / filename)

    doc = fitz.open(str(template_path))
    try:
        warnings = preencher_primeira_pagina(doc[0], student, signature_path)
        doc.save(str(destination), garbage=4, deflate=True)
    finally:
        doc.close()
    return destination, warnings


def _create_zip(zip_path: Path, generated_files: list[Path], base_dir: Path) -> Path:
    zip_path = unique_path(zip_path)
    with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_DEFLATED) as archive:
        for file_path in generated_files:
            archive.write(file_path, file_path.relative_to(base_dir))
    return zip_path


def _copy_pdf_to_batch_folder(pdf_path: Path, output_dir: Path, pdf_copy_dir: Path) -> Path:
    try:
        relative = pdf_path.relative_to(output_dir)
    except ValueError:
        relative = Path(pdf_path.name)
    destination = unique_path(pdf_copy_dir / relative)
    destination.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(pdf_path, destination)
    return destination


def gerar_certificados(
    excel_path: Path,
    templates_dir: Path,
    signature_path: Path | None,
    output_dir: Path,
    pdf_copy_dir: Path | None = None,
    progress_cb: Callable[[str], None] | None = None,
) -> NRGenerationResult:
    started = datetime.now()
    timestamp = started.strftime("%Y%m%d_%H%M%S")
    output_dir.mkdir(parents=True, exist_ok=True)
    if pdf_copy_dir:
        pdf_copy_dir.mkdir(parents=True, exist_ok=True)

    validation = validar_planilha(excel_path, templates_dir, signature_path)
    if validation.errors or validation.missing_templates:
        problems = validation.errors + validation.missing_templates
        raise ValueError("\n".join(problems))

    results: list[NRCertificateResult] = []
    warnings: list[str] = list(validation.warnings)
    generated_files: list[Path] = []
    students = validation.students

    for index, student in enumerate(students, start=1):
        if progress_cb:
            progress_cb(f"[{index}/{len(students)}] Gerando {student.nome} - {student.curso}")
        try:
            pdf_path, item_warnings = gerar_certificado(student, templates_dir, signature_path, output_dir)
            generated_files.append(pdf_path)
            warnings.extend(item_warnings)
            pdf_copy_path = ""
            if pdf_copy_dir:
                try:
                    copied = _copy_pdf_to_batch_folder(pdf_path, output_dir, pdf_copy_dir)
                    pdf_copy_path = str(copied)
                except Exception as exc:
                    warnings.append(
                        f"Linha {student.row_number}: certificado central gerado, mas a copia para a pasta do lote falhou: {exc}"
                    )
            results.append(
                NRCertificateResult(
                    row_number=student.row_number,
                    nome=student.nome,
                    cpf=student.cpf,
                    curso=nome_oficial_nr(student.curso),
                    status="gerado",
                    pdf_path=str(pdf_path),
                    pdf_copy_path=pdf_copy_path,
                )
            )
        except Exception as exc:
            results.append(
                NRCertificateResult(
                    row_number=student.row_number,
                    nome=student.nome,
                    cpf=student.cpf,
                    curso=student.curso,
                    status="erro",
                    error=str(exc),
                )
            )

    zip_path = ""
    if generated_files:
        zip_path = str(_create_zip(output_dir / f"certificados_nr_{timestamp}.zip", generated_files, output_dir))

    finished = datetime.now()
    summary_path = unique_path(output_dir / f"resumo_nr_{timestamp}.json")
    generated_count = sum(1 for result in results if result.status == "gerado")
    copied_count = sum(1 for result in results if result.pdf_copy_path)
    error_count = sum(1 for result in results if result.status == "erro")
    generation = NRGenerationResult(
        started_at=started.isoformat(timespec="seconds"),
        finished_at=finished.isoformat(timespec="seconds"),
        output_dir=str(output_dir),
        pdf_copy_dir=str(pdf_copy_dir) if pdf_copy_dir else "",
        zip_path=zip_path,
        summary_json=str(summary_path),
        generated_count=generated_count,
        copied_count=copied_count,
        error_count=error_count,
        warnings=warnings,
        results=results,
    )
    summary_path.write_text(
        json.dumps(asdict(generation), ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    return generation
