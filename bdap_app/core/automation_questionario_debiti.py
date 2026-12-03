#Helper per leggere il questionario Debiti Fuori Bilancio.

import re
from pathlib import Path
from typing import Optional

from openpyxl import load_workbook
from openpyxl.comments import Comment
from openpyxl.utils.cell import coordinate_to_tuple

from ..support.comment_builder import create_source_comment
from ..support.text_utils import _coerce_int_or_default, label_match_score, normalize_text, text_options
from ..support.value_resolver import format_source_location, is_empty_value


#Estrae tutti gli anni a quattro cifre presenti nel nome del file
def _extract_years(path: Path) -> set[int]:
    text = f"{path.name} {path.stem}"
    return {int(match) for match in re.findall(r"(19\d{2}|20\d{2})", text)}


_DBF_SHEET_STRUCTURE_CACHE: dict[str, bool] = {}


#Verifica tramite i nomi dei fogli se un file Excel è un Questionario Debiti Fuori Bilancio.
#I Questionari DBF ConTe contengono il foglio ``Sezione preliminare`` e non contengono
#i fogli tipici del Questionario Consuntivo (es. ``SEZ. II``, ``DOMANDE PRELIMINARI``).
#Il risultato è memorizzato in cache per percorso file.
def is_dbf_workbook_by_sheets(path: Path) -> bool:
    key = str(path)
    if key in _DBF_SHEET_STRUCTURE_CACHE:
        return _DBF_SHEET_STRUCTURE_CACHE[key]

    result = False
    try:
        wb = load_workbook(path, read_only=True, data_only=True)
        try:
            norm_sheets = {normalize_text(name) for name in wb.sheetnames}
            has_sezione_preliminare = "sezionepreliminare" in norm_sheets
            has_consuntivo_markers = any(
                "sezii" in s or "domandepreliminari" in s or "daticassa" in s
                for s in norm_sheets
            )
            result = has_sezione_preliminare and not has_consuntivo_markers
        finally:
            wb.close()
    except Exception:
        result = False

    _DBF_SHEET_STRUCTURE_CACHE[key] = result
    return result


#Verifica se un file Excel è un candidato valido come questionario Debiti Fuori Bilancio
def _is_questionario_debiti_candidate(path: Path) -> bool:
    if path.name.startswith("~$") or path.name.startswith("._") or "__MACOSX" in path.parts:
        return False
    text = normalize_text(str(path))
    name_norm = normalize_text(path.name)
    if "controllipost" in name_norm or "novit" in name_norm:
        return False
    if "consuntivo" in name_norm and "debiti" not in name_norm and "fuoribilancio" not in name_norm:
        return False
    if (
        "debitifuoribilancio" in text
        or "fuoribilancio" in text
        or ("debit" in text and "fuori" in text and "bilancio" in text)
    ):
        return True
    if re.search(r"\bdbf\b", path.stem, re.IGNORECASE):
        return True
    if "questionarioperiodico" in name_norm or (
        "periodico" in name_norm and "questionario" in name_norm and "bilancio" not in name_norm
    ):
        return True
    if "questionario" in name_norm and "bilancio" not in name_norm:
        return is_dbf_workbook_by_sheets(path)
    return False


#Controlla se l'anno richiesto compare nelle prime righe di uno dei fogli del workbook
def _workbook_mentions_year(path: Path, year: int) -> bool:
    year_text = str(year)
    try:
        wb = load_workbook(path, read_only=True, data_only=True)
    except Exception:
        return False

    try:
        for ws in wb.worksheets:
            max_row = min(ws.max_row or 0, 40)
            max_col = min(ws.max_column or 0, 20)
            for row in ws.iter_rows(min_row=1, max_row=max_row, max_col=max_col, values_only=True):
                for value in row:
                    if value is None:
                        continue
                    if re.search(rf"\b{year_text}\b", str(value)):
                        return True
    finally:
        wb.close()
    return False


_QUESTIONARIO_DEBITI_DISCOVERY_CACHE: dict[tuple[str, int], Optional[Path]] = {}


#Svuota la cache di scoperta dei questionari Debiti Fuori Bilancio.
def clear_questionario_debiti_discovery_cache() -> None:
    _QUESTIONARIO_DEBITI_DISCOVERY_CACHE.clear()
    _DBF_SHEET_STRUCTURE_CACHE.clear()


#Localizza il questionario Debiti Fuori Bilancio dell'anno richiesto.
def _discover_questionario_debiti_workbook(bdap_path: Optional[Path], year: int) -> Optional[Path]:
    if bdap_path is None:
        return None

    cache_key = (str(bdap_path.parent), int(year))
    if cache_key in _QUESTIONARIO_DEBITI_DISCOVERY_CACHE:
        return _QUESTIONARIO_DEBITI_DISCOVERY_CACHE[cache_key]

    result = _discover_questionario_debiti_workbook_uncached(bdap_path, year)
    _QUESTIONARIO_DEBITI_DISCOVERY_CACHE[cache_key] = result
    return result


#Implementazione non cachata di scoperta del questionario Debiti Fuori Bilancio.
def _discover_questionario_debiti_workbook_uncached(bdap_path: Optional[Path], year: int) -> Optional[Path]:
    if bdap_path is None:
        return None

    base_dir = bdap_path.parent
    if not base_dir.exists() or not base_dir.is_dir():
        return None

    search_roots = [base_dir]
    if normalize_text(base_dir.name) == "datibdap" and base_dir.parent.exists() and base_dir.parent.is_dir():
        search_roots.append(base_dir.parent)

    candidates = sorted(
        {
            candidate
            for root in search_roots
            for candidate in root.rglob("*.xlsx")
            if candidate != bdap_path
            and not candidate.name.startswith("~$")
            and _is_questionario_debiti_candidate(candidate)
        }
    )
    if not candidates:
        return None

    scored: list[tuple[int, str, Path]] = []
    for candidate in candidates:
        cand_years = _extract_years(candidate)
        if cand_years:
            if year in cand_years:
                scored.append((0, candidate.name.lower(), candidate))
        else:
            if _workbook_mentions_year(candidate, year):
                scored.append((1, candidate.name.lower(), candidate))

    if not scored:
        return None
    scored.sort()
    return scored[0][2]


#Individua il foglio target nel questionario Debiti Fuori Bilancio tramite nome o indice
def _resolve_questionario_debiti_sheet(source_wb, mapping: dict):
    for sheet_name in text_options(mapping.get("sheet_name")):
        sheet_norm = normalize_text(sheet_name)
        for name in source_wb.sheetnames:
            if normalize_text(name) == sheet_norm:
                return source_wb[name]

    for token in text_options(mapping.get("sheet_name_contains")):
        token_norm = normalize_text(token)
        for name in source_wb.sheetnames:
            if token_norm in normalize_text(name):
                return source_wb[name]

    sheet_idx = mapping.get("sheet_idx")
    if sheet_idx is not None:
        try:
            idx = int(float(str(sheet_idx).strip()))
        except Exception:
            idx = None
        if idx is not None and 1 <= idx <= len(source_wb.sheetnames):
            return source_wb[source_wb.sheetnames[idx - 1]]

    return None


#Confronta un'etichetta candidata con quella attesa in modalità esatta o fuzzy
def _matches_expected_label(expected_label: str, candidate: object, strict: bool) -> bool:
    if not isinstance(candidate, str) or not candidate.strip():
        return False
    if strict:
        return normalize_text(expected_label) == normalize_text(candidate)
    return label_match_score(expected_label, candidate) >= 0.84


#Individua la riga corretta nel questionario Debiti Fuori Bilancio usando la mappatura
def _find_questionario_debiti_row(ws_source, mapping: dict) -> Optional[int]:
    cell_ref = mapping.get("cell_ref")
    expected_label = mapping.get("expected_label")
    if not isinstance(cell_ref, str) or not cell_ref.strip():
        return None

    try:
        base_row, _ = coordinate_to_tuple(cell_ref)
    except Exception:
        return None

    if not expected_label:
        return base_row

    row_tolerance = max(0, _coerce_int_or_default(mapping.get("row_tolerance", 2), 2))
    strict = bool(mapping.get("strict_expected_label", False))
    offsets = [0]
    for offset in range(1, row_tolerance + 1):
        offsets.extend([-offset, offset])

    label_cells = mapping.get("label_check_cells") or []
    if isinstance(label_cells, str):
        label_cells = [label_cells]

    for label_cell_ref in label_cells:
        try:
            if ":" in str(label_cell_ref):
                label_cell_ref = str(label_cell_ref).split(":", 1)[0]
            anchor_row, anchor_col = coordinate_to_tuple(str(label_cell_ref))
        except Exception:
            continue
        for offset in offsets:
            row_idx = anchor_row + offset
            if row_idx < 1 or row_idx > ws_source.max_row:
                continue
            if _matches_expected_label(expected_label, ws_source.cell(row=row_idx, column=anchor_col).value, strict):
                return row_idx

    row_start = max(1, base_row - row_tolerance)
    row_end = min(ws_source.max_row, base_row + row_tolerance)
    for row_idx in range(row_start, row_end + 1):
        for col_idx in range(1, min(ws_source.max_column, 8) + 1):
            if _matches_expected_label(expected_label, ws_source.cell(row=row_idx, column=col_idx).value, strict):
                return row_idx

    return None


#Normalizza valori booleani, numerici o testuali in Sì/No
def _normalize_yes_no(value: object):
    if isinstance(value, bool):
        return "Sì" if value else "No"
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        if value == 1:
            return "Sì"
        if value == 0:
            return "No"
    text = str(value).strip()
    normalized = normalize_text(text)
    if normalized in {"si", "s", "yes", "true", "vero", "1"}:
        return "Sì"
    if normalized in {"no", "n", "false", "falso", "0"}:
        return "No"
    return text


#Risolve una riga con `source_workbook=questionario_debiti`.
def process_questionario_debiti_row(
    target_cell,
    bdap_path: Optional[Path],
    year: int,
    special_key: Optional[str],
    data_source_mapping: dict,
    keep_source_reference: bool = True,
):
    path = _discover_questionario_debiti_workbook(bdap_path, int(year))
    if path is None:
        try:
            from .automation_questionario import _discover_questionario_workbook
            q_path = _discover_questionario_workbook(bdap_path, int(year))
            if q_path is not None:
                q_wb = load_workbook(q_path, data_only=True)
                for sname in q_wb.sheetnames:
                    if "domandepreliminari" in normalize_text(sname):
                        ws_prelim = q_wb[sname]
                        found_answer = None
                        coord = "J19"
                        for r_i in range(1, min(ws_prelim.max_row + 1, 100)):
                            for c_i in range(1, 4):
                                c_v = ws_prelim.cell(r_i, c_i).value
                                if c_v and "debitifuoribilancio" in normalize_text(str(c_v)):
                                    for c_j in range(4, min(ws_prelim.max_column + 1, 15)):
                                        cell_val = ws_prelim.cell(r_i, c_j).value
                                        if not is_empty_value(cell_val):
                                            normalized_ans = _normalize_yes_no(cell_val)
                                            if normalized_ans in ("Sì", "No"):
                                                found_answer = normalized_ans
                                                coord = ws_prelim.cell(r_i, c_j).coordinate
                                                break
                                    break
                            if found_answer is not None:
                                break
                        q_wb.close()
                        if found_answer is not None:
                            target_cell.value = found_answer
                            if keep_source_reference:
                                detail_msg = (
                                    "debiti fuori bilancio non rilevati"
                                    if found_answer == "No"
                                    else "debiti fuori bilancio rilevati (da questionario consuntivo)"
                                )
                                target_cell.comment = create_source_comment(
                                    source_file_name=q_path.name,
                                    sheet_name=ws_prelim.title,
                                    cell_ref=coord,
                                    header="QUESTIONARIO BILANCIO",
                                    detail=detail_msg,
                                )
                            return True, 1, None, None, q_path, found_answer
                q_wb.close()
        except Exception:
            pass

        if data_source_mapping.get("optional", False):
            target_cell.value = None
            target_cell.comment = None
            return True, 0, None, None, None, None
        raise KeyError("Missing questionario_debiti workbook")

    wb_source = load_workbook(path, data_only=True)
    try:
        ws_source = _resolve_questionario_debiti_sheet(wb_source, data_source_mapping)
        if ws_source is None:
            if data_source_mapping.get("optional", False):
                target_cell.value = None
                target_cell.comment = None
                return True, 0, None, None, path, None
            raise KeyError("Questionario debiti sheet not found")

        try:
            _, value_col = coordinate_to_tuple(data_source_mapping["cell_ref"])
        except Exception as exc:
            raise KeyError("Invalid questionario_debiti cell_ref") from exc

        row_idx = _find_questionario_debiti_row(ws_source, data_source_mapping)
        if row_idx is None:
            if data_source_mapping.get("optional", False):
                target_cell.value = None
                target_cell.comment = None
                return True, 0, None, None, path, None
            raise KeyError("Questionario debiti label not found")

        value_cell = ws_source.cell(row=row_idx, column=value_col)
        if is_empty_value(value_cell.value):
            if data_source_mapping.get("optional", False):
                target_cell.value = None
                target_cell.comment = None
                return True, 0, None, None, path, None
            raise KeyError("Questionario debiti value not found")

        target_cell.value = _normalize_yes_no(value_cell.value)
        if keep_source_reference:
            target_cell.comment = create_source_comment(
                source_file_name=path.name,
                sheet_name=ws_source.title,
                cell_ref=value_cell.coordinate,
                header="QUESTIONARIO DEBITI",
            )
        return True, 1, None, None, path, value_cell.value
    finally:
        wb_source.close()
