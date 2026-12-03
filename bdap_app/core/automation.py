#Orchestrazione dell'automazione a livello di fogli Excel.

import logging
import re
from pathlib import Path
from typing import Callable, Optional, Union
from decimal import Decimal
from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.comments import Comment
from openpyxl.styles import Alignment
from openpyxl.utils import get_column_letter
from openpyxl.utils.cell import coordinate_to_tuple, column_index_from_string
from ..support.text_utils import (
    _coerce_int_or_default,
    _coerce_year_value,
    first_text_option,
    label_match_score,
    normalize_text,
    parse_bool_flag,
    text_options,
    tokenize_text,
)
from ..support.value_formatter import format_value_italian, coerce_numeric
from ..support.value_resolver import (
    find_bdap_value_by_label,
    find_bdap_value_by_expected_label_near_cell,
    find_bdap_value_with_fallback,
    format_source_location,
)
from ..support.comment_builder import (
    create_parte_accantonata_comment,
    create_source_comment,
    fix_all_comments_in_workbook,
)

from .automation_fcde import (
    populate_fcde_sheet_in_workbook,
    read_fcde_percentage_from_workbook,
    read_fcde_percentage_plus_disponibile_from_workbook,
    read_fcde_totale_from_workbook,
    _resolve_fcde_ratio_from_source,
)
from .automation_questionario import (
    process_questionario_row,
)
from .automation_questionario_debiti import process_questionario_debiti_row
from .automation_indicatori import process_indicatori_row
from .automation_relazione import process_relazione_row
from .automation_search import (
    find_reference_column,
    find_nearby_title_row,
    find_row_by_expected_label,
    find_sheet,
    find_year_column,
    find_year_column_near_row,
    parse_reference,
)

logger = logging.getLogger(__name__)

MANUAL_REVIEW_ONLY_LABELS = {
    "riscossioniproventidapermessoacostruire",
}

DELEGATED_SOURCE_HANDLERS = {
    "questionario": process_questionario_row,
    "questionariodebiti": process_questionario_debiti_row,
    "indicatori": process_indicatori_row,
}


IGNORE_ROW_LABEL_TOKENS = {"fonte?", "fonte", "note", "note:"}


#Estrae l'etichetta testuale descrittiva di una riga contabile.
#Esamina prioritariamente la colonna 3 (C), dove nei template risiede generalmente
#la descrizione della voce contabile; se vuota o contenente diciture generiche (come 'note' o 'fonte'),
#scansiona da sinistra a destra le prime ``max_columns`` colonne.
#Args:
#ws: Foglio di lavoro OpenPyXL.
#row_idx: Indice 1-based della riga da ispezionare.
#max_columns: Numero massimo di colonne iniziali da scansionare (default: 4).
#ws_max_col: Numero massimo di colonne pre-calcolato (opzionale, evita ricalcoli costosi di ``ws.max_column``).
#Returns:
#L'etichetta testuale individuata, ripulita da spazi bianchi, o una stringa vuota.
def extract_row_label(ws, row_idx: int, max_columns: int = 4, ws_max_col: Optional[int] = None) -> str:
    cells_dict = getattr(ws, "_cells", None)
    if cells_dict is not None:
        cell_c = cells_dict.get((row_idx, 3))
        val_c = cell_c.value if cell_c is not None else None
        if isinstance(val_c, str) and val_c.strip():
            cleaned_c = val_c.strip()
            if cleaned_c.lower() not in IGNORE_ROW_LABEL_TOKENS:
                return cleaned_c

        for col_idx in range(1, max_columns + 1):
            cell = cells_dict.get((row_idx, col_idx))
            value = cell.value if cell is not None else None
            if isinstance(value, str) and value.strip():
                cleaned = value.strip()
                if cleaned.lower() in IGNORE_ROW_LABEL_TOKENS:
                    continue
                return cleaned
        return ""

    effective_max_col = ws_max_col if ws_max_col is not None else (ws.max_column or 0)
    if effective_max_col >= 3:
        val_c = ws.cell(row=row_idx, column=3).value
        if isinstance(val_c, str) and val_c.strip():
            cleaned_c = val_c.strip()
            if cleaned_c.lower() not in IGNORE_ROW_LABEL_TOKENS:
                return cleaned_c

    for col_idx in range(1, min(max_columns, effective_max_col) + 1):
        value = ws.cell(row=row_idx, column=col_idx).value
        if isinstance(value, str) and value.strip():
            cleaned = value.strip()
            if cleaned.lower() in IGNORE_ROW_LABEL_TOKENS:
                continue
            return cleaned
    return ""


#Risolve un foglio del rendiconto BDAP a partire dal suo indice 1-based.
#Converte l'indice (stringa o intero) e restituisce il relativo oggetto Worksheet OpenPyXL.
#Args:
#wb_bdap: Oggetto Workbook OpenPyXL del rendiconto BDAP.
#sheet_idx: Indice del foglio (1-based, es. ``'10'`` per il decimo foglio).
#Returns:
#L'oggetto Worksheet OpenPyXL corrispondente.
#Raises:
#ValueError: Se l'indice non è numerico intero, oppure è minore di 1 o maggiore del
#numero totale di fogli presenti nel file.
def resolve_bdap_sheet(wb_bdap, sheet_idx: str):
    try:
        idx = int(sheet_idx)
    except (ValueError, TypeError):
        try:
            idx_float = float(str(sheet_idx).strip())
        except (ValueError, TypeError):
            raise ValueError(f"Non-numeric sheet index: {sheet_idx}")
        if not idx_float.is_integer():
            raise ValueError(f"Non-integer sheet index: {sheet_idx}")
        idx = int(idx_float)
    if idx < 1 or idx > len(wb_bdap.sheetnames):
        raise ValueError(f"Invalid BDAP sheet index: {idx}. Workbook has {len(wb_bdap.sheetnames)} sheets")
    prefix = f"{idx} "
    for name in wb_bdap.sheetnames:
        if name.strip().startswith(prefix):
            return wb_bdap[name]
    return wb_bdap[wb_bdap.sheetnames[idx - 1]]


#Trova dinamicamente la colonna dell'anno e gestisce il fallback residui.
def _resolve_dynamic_column(ws_bdap, target_year: int, base_row: int, special_key: Optional[str], start_col: int = 1) -> Optional[int]:
    y_col = find_year_column_near_row(ws_bdap, target_year, base_row, start_col=start_col)
    if y_col is not None:
        return y_col

    if special_key and "residui" in special_key.lower():
        first_available_year = None
        start_row = max(1, base_row - 6)

        for r in range(start_row, base_row):
            for c in range(start_col, ws_bdap.max_column + 1):
                y = _coerce_year_value(ws_bdap.cell(row=r, column=c).value)
                if y and (first_available_year is None or y < first_available_year):
                    first_available_year = y

        if first_available_year and target_year == first_available_year - 1:
            for r in range(start_row, base_row):
                for c in range(start_col, ws_bdap.max_column + 1):
                    val = ws_bdap.cell(row=r, column=c).value
                    if isinstance(val, str) and "esercizi precedenti" in normalize_text(val):
                        return c
    return None


#Controlla se ci sono colonne con intestazioni di anni valide vicino alla riga base.
def _table_has_year_headers(ws_bdap, base_row: int, max_search_rows: int = 6) -> bool:
    start_row = max(1, base_row - max_search_rows)
    for row_idx in range(start_row, base_row):
        for col_idx in range(1, ws_bdap.max_column + 1):
            if _coerce_year_value(ws_bdap.cell(row=row_idx, column=col_idx).value) is not None:
                return True
    return False


#Verifica se l'etichetta richiede solo revisione manuale.
def _is_manual_review_only_label(normalized_row_label: str) -> bool:
    for token in MANUAL_REVIEW_ONLY_LABELS:
        if token in normalized_row_label:
            return True
    return False


#Risolve la regola di sorgente speciale e restituisce la chiave e la mappatura della sorgente.
def _resolve_special_source_entry(
    normalized_row_label: str,
    sources: Optional[dict[str, dict]] = None,
    source_hint: Optional[str] = None,
    row_idx: Optional[int] = None,
) -> tuple[Optional[str], Optional[dict]]:
    if not normalized_row_label:
        return None, None
    mapping_sources = sources or {}

    #Disambiguazione righe omonime (ANTICIPAZIONE TESORERIA e FAL)
    hint_norm = normalize_text(source_hint or "")
    if "anticipazionetesoreria" in normalized_row_label:
        if "questionario" in hint_norm or (row_idx is not None and row_idx == 33):
            if "anticipazionetesoreriaquestionario" in mapping_sources:
                return "anticipazionetesoreriaquestionario", mapping_sources["anticipazionetesoreriaquestionario"]
        elif "rend" in hint_norm or "bdap" in hint_norm or (row_idx is not None and row_idx == 32):
            if "anticipazionetesoreria" in mapping_sources:
                return "anticipazionetesoreria", mapping_sources["anticipazionetesoreria"]

    if normalized_row_label == "fal":
        if "questionario" in hint_norm or (row_idx is not None and row_idx == 37):
            if "falquestionario" in mapping_sources:
                return "falquestionario", mapping_sources["falquestionario"]
        elif "rend" in hint_norm or "bdap" in hint_norm or (row_idx is not None and row_idx == 36):
            if "fal" in mapping_sources:
                return "fal", mapping_sources["fal"]

    if "importononrestituito" in normalized_row_label:
        if "importononrestituitoanticipazione" in mapping_sources:
            return "importononrestituitoanticipazione", mapping_sources["importononrestituitoanticipazione"]

    if "incidenza" in normalized_row_label and any(k in normalized_row_label for k in ("primi3", "primitre", "primi3titoli", "primitretitoli")):
        if "incidenzaprime3titoli" in mapping_sources:
            return "incidenzaprime3titoli", mapping_sources["incidenzaprime3titoli"]

    if "fcde" in normalized_row_label and "partedisponibile" in normalized_row_label:
        if "fcdepluspartedisponibile" in mapping_sources:
            return "fcdepluspartedisponibile", mapping_sources["fcdepluspartedisponibile"]

    if normalized_row_label in mapping_sources:
        return normalized_row_label, mapping_sources[normalized_row_label]

    #Verifica che la chiave di mappatura sia compatibile con il contesto FCDE della riga
    def _source_matches_row_context(key: str) -> bool:
        key_norm = normalize_text(key)
        return "fcde" not in key_norm or "fcde" in normalized_row_label

    #Controllo rapido: se l'etichetta normalizzata contiene 'titolo' seguito da un numero
    #romano (es. 'titoloiii'), tenta la mappatura diretta a una chiave che codifica il
    #numero per esteso (es. 'tre') per evitare collisioni con la ricerca fuzzy.
    roman_to_it_quick = {'i': 'uno', 'ii': 'due', 'iii': 'tre', 'iv': 'quattro', 'v': 'cinque'}
    for r in sorted(roman_to_it_quick.keys(), key=len, reverse=True):
        if f"titolo{r}" in normalized_row_label:
            word = roman_to_it_quick[r]
            for key, source in mapping_sources.items():
                if not _source_matches_row_context(key):
                    continue
                if word in normalize_text(key) and 'titolo' in normalize_text(key):
                    return key, source

    #1. Prova a trovare una chiave che sia contenuta nell'etichetta o che contenga l'etichetta (match parziale),
    #privilegiando le chiavi più lunghe e specifiche per evitare che chiavi corte (es. 'riscossioni')
    #intercettino etichette più dettagliate (es. '%riscossionisanzionidelcodicedellastrada').
    sorted_items = sorted(mapping_sources.items(), key=lambda item: len(normalize_text(item[0])), reverse=True)
    for key, source in sorted_items:
        if not _source_matches_row_context(key):
            continue
        key_norm = normalize_text(key)
        if key_norm in normalized_row_label:
            return key, source
        if normalized_row_label in key_norm and len(normalized_row_label) >= 0.65 * len(key_norm):
            return key, source

    #2. Fallback fuzzy matching con punteggio di similarità e sovrapposizione token, per gestire etichette simili.
    scores = []
    for key, source in mapping_sources.items():
        if not _source_matches_row_context(key):
            continue
        score = label_match_score(key, normalized_row_label)
        key_tokens = set(tokenize_text(key))
        label_tokens = set(tokenize_text(normalized_row_label))
        token_overlap = len(key_tokens & label_tokens)
        scores.append((score, token_overlap, key, source))

    if not scores:
        return None, None

    #Ordina prima per punteggio di similarità, poi per sovrapposizione token, entrambi in ordine decrescente
    scores.sort(key=lambda t: (t[0], t[1]), reverse=True)

    #Se ci sono più candidati con lo stesso punteggio e overlap, proviamo a risolvere il pareggio dando priorità a chi ha un numero
    #romano che corrisponde a un token nell'etichetta. Questo aiuta a distinguere ad esempio "residui attivi titolo III" da "residui attivi titolo I" quando entrambi hanno una buona similarità.
    top_score = scores[0][0]
    top_overlap = scores[0][1]
    tied = [s for s in scores if s[0] == top_score and s[1] == top_overlap]
    chosen_from_tied = None
    if len(tied) > 1:
        #Rileva i numeri romani per sottostringa nell'etichetta normalizzata (copre casi
        #come 'titoloiii' dove la tokenizzazione produce un singolo token lungo).
        roman_to_it = {'i': 'uno', 'ii': 'due', 'iii': 'tre', 'iv': 'quattro', 'v': 'cinque'}
        #Privilegia le corrispondenze più lunghe prima (es. 'iii' prima di 'i')
        roman_in_label = sorted([r for r in roman_to_it.keys() if r in normalized_row_label], key=len, reverse=True)
        if roman_in_label:
            preferred = None
            for r in roman_in_label:
                word = roman_to_it[r]
                for score, overlap, key, source in tied:
                    key_tokens = set(tokenize_text(key))
                    if word in key_tokens:
                        preferred = (score, overlap, key, source)
                        break
                if preferred:
                    break
            if preferred:
                best_score, best_overlap, best_key, best_source = preferred
                if best_score >= 0.84:
                    chosen_from_tied = (best_key, best_source)

    #Se non abbiamo trovato un vincitore chiaro tra i candidati in parità, ma un numero romano
    #appare nell'etichetta, permette la selezione di un candidato il cui token numerico scritto
    #corrisponde al numero romano.
    #Controlla inoltre i numeri romani come sottostringhe nell'etichetta normalizzata
    roman_to_it = {'i': 'uno', 'ii': 'due', 'iii': 'tre', 'iv': 'quattro', 'v': 'cinque'}
    #Privilegia le corrispondenze più lunghe prima (es. 'iii' prima di 'i')
    roman_in_label = sorted([r for r in roman_to_it.keys() if r in normalized_row_label], key=len, reverse=True)
    if roman_in_label:
        best_score_overall = scores[0][0]
        for r in roman_in_label:
            word = roman_to_it[r]
            for score, overlap, key, source in scores:
                key_tokens = set(tokenize_text(key))
                if word in key_tokens and score >= (best_score_overall - 0.06):
                    if score >= 0.84:
                        return key, source
    #Se il fallback dei numeri romani non ha prodotto corrispondenze ma in precedenza
    #era stato identificato un candidato preferito tra quelli in parità, restituiscilo ora.
    if chosen_from_tied is not None:
        return chosen_from_tied

    best_score, best_overlap, best_key, best_source = scores[0]
    if best_key is not None and best_score >= 0.84:
        return best_key, best_source
    return None, None


#Trova un worksheet il cui nome contiene uno dei token forniti (stringa o lista).
def _find_sheet_by_name_contains(wb_bdap, token):
    tokens = text_options(token)
    for item in tokens:
        token_norm = normalize_text(item)
        if not token_norm:
            continue
        for name in wb_bdap.sheetnames:
            if token_norm in normalize_text(name):
                return wb_bdap[name]
    return None


#Costruisce le sorgenti utilizzando solo le mappature definite lato Python.
def _build_special_sources(ws_analysis) -> dict[str, dict]:
    try:
        from bdap_app.support.default_mappings import TEMPLATE_SOURCES
    except Exception:
        TEMPLATE_SOURCES = {}

    if not isinstance(TEMPLATE_SOURCES, dict):
        return {}

    return {key: dict(value) for key, value in TEMPLATE_SOURCES.items()}


#Indica se la sorgente ha un fallback di calcolo da tentare prima di dichiararla irrisolta.
def _has_calculation_fallback(source_mapping: dict) -> bool:
    return any(key in source_mapping for key in ("compute_if_missing", "fallback_ratio_cells"))


#Adjust cell reference to use a different row number.
def _adjust_cell_ref_to_row(cell_ref: str, target_row: int) -> str:
    if not cell_ref:
        return cell_ref
    match = re.match(r"([A-Z]+)(\d+)", cell_ref.upper())
    if match:
        col = match.group(1)
        return f"{col}{target_row}"
    return cell_ref


#Estrae foglio, offset di riga e offset di colonna dal pattern di formula SCARTO/OFFSET.
def _resolve_scarto_formula_reference(formula: str) -> Optional[tuple[str, int, int]]:
    if not isinstance(formula, str):
        return None

    formula_up = formula.upper()
    if "SCARTO(" not in formula_up and "OFFSET(" not in formula_up:
        return None

    matches = re.findall(
        r"(?:_XLFN\.)?(?:SCARTO|OFFSET)\(\s*([^!]+)!\$?([A-Z]+)\$?(\d+)\s*[;,]\s*(-?\d+)\s*[;,]\s*(-?\d+)\s*\)",
        formula,
        flags=re.IGNORECASE,
    )
    if not matches:
        return None

    sheet_token, base_col, base_row, row_off, col_off = matches[-1]
    sheet_name = str(sheet_token).strip().strip("'").strip('"')
    try:
        base_col_idx = column_index_from_string(base_col.upper())
        target_row = int(base_row) + int(row_off)
        target_col = base_col_idx + int(col_off)
    except Exception:
        return None

    if target_row < 1 or target_col < 1:
        return None
    return sheet_name, target_row, target_col


#Compila la colonna dell'anno specificato nel foglio di analisi contabile.
#Scansiona tutte le righe del foglio ``analysis_sheet``:
#* Estrae l'etichetta contabile tramite :func:`extract_row_label`;
#* Consulta :data:`bdap_app.support.default_mappings.TEMPLATE_SOURCES`;
#* Se la riga appartiene a un gestore delegato (questionario, debiti, indicatori), richiama la relativa routine;
#* Altrimenti risolve deterministica o euristicamente il valore dal rendiconto BDAP;
#* Formatta il valore numerico secondo lo standard italiano (:func:`format_value_italian`);
#* Applica il commento di tracciabilità con i dettagli della cella BDAP sorgente.
#Args:
#analysis_path: Percorso del file Excel di analisi (o template) da compilare.
#bdap_path: Percorso del file Excel BDAP per l'anno specificato (può essere ``None`` se ``clear_when_missing=True``).
#output_path: Percorso in cui salvare il file compilato.
#year: Anno contabile da popolare.
#analysis_sheet: Nome del foglio da compilare (predefinito: ``"analisi contabile"``).
#reference_year: Anno opzionale da cui dedurre la struttura delle colonne.
#clear_when_missing: Se ``True``, cancella i valori delle celle target se il file BDAP manca.
#keep_source_reference: Se ``True``, inserisce i commenti di tracciabilità sulle celle.
#progress: Callback opzionale ``(current_row, total_rows)`` per notificare l'avanzamento.
#Returns:
#Tupla ``(updated_rows, unresolved_references)`` con il numero di celle scritte
#e il numero di riferimenti non risolti.
#Raises:
#ValueError: Se ``bdap_path`` è ``None`` e ``clear_when_missing`` è ``False``,
#oppure se la colonna dell'anno non viene individuata nel foglio.
def fill_accounting_analysis(
    analysis_path: Path,
    bdap_path: Optional[Path],
    output_path: Path,
    year: int,
    analysis_sheet: str = "analisi contabile",
    reference_year: Optional[int] = None,
    clear_when_missing: bool = False,
    keep_source_reference: bool = True,
    progress: Optional[Callable[[int, int], None]] = None,
    wb_analysis=None,
    wb_bdap=None,
    questionario_workbook_cache: Optional[dict[str, tuple[object, object]]] = None,
) -> tuple[int, int]:
    owns_analysis_wb = wb_analysis is None
    if owns_analysis_wb:
        wb_analysis = load_workbook(analysis_path) #Template di analisi contabile
    owns_bdap_wb = False
    if not clear_when_missing:
        if bdap_path is None:
            raise ValueError("bdap_path is required unless clear_when_missing=True")
        if wb_bdap is None:
            wb_bdap = load_workbook(bdap_path, data_only=True)
            owns_bdap_wb = True
    else:
        wb_bdap = None

    ws_analysis = find_sheet(wb_analysis, analysis_sheet) #Foglio di analisi contabile
    year_col = find_year_column(ws_analysis, year) #Colonna dell'anno da popolare nel foglio di analisi contabile
    if year_col is None:
        raise ValueError(f"Year column {year} not found in sheet '{analysis_sheet}'")

    reference_col = year_col
    if reference_year is not None:
        ref_year_col = find_year_column(ws_analysis, reference_year)
        if ref_year_col is not None:
            reference_col = ref_year_col
    if reference_col == year_col:
        fallback_reference_col = find_reference_column(ws_analysis)
        if fallback_reference_col is not None:
            reference_col = fallback_reference_col

    updated_rows = 0
    unresolved_references = 0
    unresolved_by_reason = {}
    resolved_special_numeric_values = {}
    special_sources = _build_special_sources(ws_analysis)
    wb_questionario = None
    wb_questionario_formula = None
    wb_indicatori = None
    owns_questionario_cache = questionario_workbook_cache is None
    if owns_questionario_cache:
        questionario_workbook_cache = {}

    #Pulisce la cella e registra il riferimento come non risolto con la relativa motivazione
    def mark_unresolved(target_cell, reason: str) -> None:
        nonlocal unresolved_references
        target_cell.value = None
        target_cell.comment = None
        unresolved_references += 1
        unresolved_by_reason[reason] = unresolved_by_reason.get(reason, 0) + 1

    cells_dict = getattr(ws_analysis, "_cells", None)
    if cells_dict:
        nonempty_rows = [r for (r, _c), cell in cells_dict.items() if cell.value is not None]
        max_row = max(nonempty_rows) if nonempty_rows else 0
    else:
        max_row = ws_analysis.max_row or 0
    ws_analysis_max_col = ws_analysis.max_column or 0
    progress_interval = max(1, max_row // 20) if max_row else 1
    if progress is not None:
        progress(0, max_row)

    for row_idx in range(1, max_row + 1):
        if progress is not None and (
            row_idx == 1 or row_idx == max_row or row_idx % progress_interval == 0
        ):
            progress(row_idx, max_row)

        row_label = extract_row_label(ws_analysis, row_idx, ws_max_col=ws_analysis_max_col)
        normalized_row_label = normalize_text(row_label)

        if cells_dict is not None:
            ref_cell = cells_dict.get((row_idx, reference_col))
            reference_text = ref_cell.value if ref_cell is not None else None
            tgt_existing = cells_dict.get((row_idx, year_col))
            tgt_val = tgt_existing.value if tgt_existing is not None else None
        else:
            reference_text = ws_analysis.cell(row=row_idx, column=reference_col).value
            tgt_val = ws_analysis.cell(row=row_idx, column=year_col).value

        parsed = parse_reference(reference_text)
        if not parsed:
            parsed = parse_reference(tgt_val)

        if not normalized_row_label and not parsed:
            continue
        if row_idx == 1 and normalized_row_label in {"voce", "anno", "descrizione", "riferimento", "label"}:
            continue

        target_cell = ws_analysis.cell(row=row_idx, column=year_col)
        if isinstance(target_cell, MergedCell):
            continue

        if cells_dict is not None:
            fonte_cell = cells_dict.get((row_idx, 11))
            fonte_dati_val = fonte_cell.value if fonte_cell is not None else None
        else:
            fonte_dati_val = ws_analysis.cell(row=row_idx, column=11).value if ws_analysis_max_col >= 11 else None

        special_key, special_source = _resolve_special_source_entry(
            normalized_row_label,
            special_sources,
            source_hint=str(fonte_dati_val or ""),
            row_idx=row_idx,
        )
        use_special_source = special_source is not None
        source_workbook = normalize_text(special_source.get("source_workbook", "rendiconto")) if use_special_source else "rendiconto"

        #Flusso da diagramma: senza mapping deterministico e senza riferimento BDAP esplicito
        #la riga non viene compilata automaticamente.
        if not use_special_source and parsed is None:
            continue

        #Flusso da diagramma: le righe da relazione non vengono risolte automaticamente.
        #La cella resta vuota e il caso viene contato tra gli unresolved.
        if use_special_source and source_workbook == "relazione":
            handled, delta_rows, _, _, _, _ = process_relazione_row(
                target_cell,
                bdap_path,
                year,
                special_key,
                special_source,
                keep_source_reference=keep_source_reference,
            )
            if handled:
                updated_rows += delta_rows
                continue
            mark_unresolved(target_cell, f"source_workbook relazione: {special_key or row_label}")
            continue

        if _is_manual_review_only_label(normalized_row_label):
            continue

        sheet_token = parsed[0] if parsed else None

        try:
            #Se siamo in modalità clear_when_missing, non tentiamo di risolvere nulla e cancelliamo direttamente il valore
            if clear_when_missing: 
                target_cell.value = None
                updated_rows += 1
                continue

            assert wb_bdap is not None 

            if use_special_source:
                actual_cell_ref = None
                ws_bdap_src = None
                source_descr_override = None
                source_file_name = bdap_path.name if bdap_path is not None else "n/d"

                source_wb = wb_bdap

                if source_workbook in DELEGATED_SOURCE_HANDLERS:
                    handler = DELEGATED_SOURCE_HANDLERS[source_workbook]
                    handler_kwargs = {}
                    if source_workbook == "questionario":
                        handler_kwargs["workbook_cache"] = questionario_workbook_cache
                    handled, delta_rows, wb_x, wb_x_formula, _path_cache, _ = handler(
                        target_cell,
                        bdap_path,
                        year,
                        special_key,
                        special_source,
                        keep_source_reference=keep_source_reference,
                        **handler_kwargs,
                    )

                    #Memorizza le cartelle di lavoro individuate per la chiusura finale
                    if source_workbook == "questionario" and wb_x is not None:
                        wb_questionario = wb_x
                        wb_questionario_formula = wb_x_formula
                    if source_workbook == "indicatori" and wb_x is not None:
                        wb_indicatori = wb_x

                    if handled:
                        updated_rows += delta_rows
                        continue
                    raise KeyError(f"Missing {source_workbook} workbook")

                if special_key in ("residuiattivititietiiiep", "dicuiresiduiattivititieiiiepeserciziprecedenti"):
                    fcde_tot, fcde_cell_ref = read_fcde_totale_from_workbook(wb_analysis, year)
                    if fcde_tot is None and bdap_path is not None:
                        populate_fcde_sheet_in_workbook(
                            wb_analysis,
                            bdap_path,
                            year,
                            keep_source_reference=keep_source_reference,
                        )
                        fcde_tot, fcde_cell_ref = read_fcde_totale_from_workbook(wb_analysis, year)
                    if fcde_tot is not None:
                        target_cell.value = format_value_italian(fcde_tot)
                        if keep_source_reference:
                            target_cell.comment = create_source_comment(
                                source_file_name=analysis_path.name,
                                sheet_name="FCDE",
                                cell_ref=fcde_cell_ref or f"{get_column_letter(year_col)}5",
                            )
                        updated_rows += 1
                        continue
                    if special_source.get("optional", False):
                        mark_unresolved(target_cell, f"No value found for {special_key or row_label}")
                        continue

                if special_key == "fcdeinrapportoaresiduiattivi":
                    fcde_value, fcde_cell_ref = read_fcde_percentage_from_workbook(wb_analysis, year)
                    if fcde_value is None and bdap_path is not None:
                        fcde_value, fcde_cell_ref = populate_fcde_sheet_in_workbook(
                            wb_analysis,
                            bdap_path,
                            year,
                            keep_source_reference=keep_source_reference,
                        )
                    if fcde_value is None and wb_bdap is not None:
                        fcde_value, fcde_cell_ref, _ = _resolve_fcde_ratio_from_source(wb_bdap)
                    if fcde_value is not None:
                        formatted_value = format_value_italian(
                            fcde_value,
                            percent=bool(special_source.get("is_percentage", False)),
                        )
                        target_cell.value = formatted_value
                        if keep_source_reference:
                            target_cell.comment = create_source_comment(
                                source_file_name=analysis_path.name,
                                sheet_name="FCDE",
                                cell_ref=fcde_cell_ref or f"{get_column_letter(year_col)}7",
                            )
                        updated_rows += 1
                        continue
                    if special_source.get("optional", False):
                        mark_unresolved(target_cell, f"No value found for {special_key or row_label}")
                        continue

                if special_key == "fcdepluspartedisponibile":
                    fcde_value, fcde_cell_ref = read_fcde_percentage_plus_disponibile_from_workbook(wb_analysis, year)
                    if fcde_value is not None:
                        formatted_value = format_value_italian(
                            fcde_value,
                            percent=bool(special_source.get("is_percentage", False)),
                        )
                        target_cell.value = formatted_value
                        if keep_source_reference:
                            target_cell.comment = create_source_comment(
                                source_file_name=analysis_path.name,
                                sheet_name="FCDE",
                                cell_ref=fcde_cell_ref or f"{get_column_letter(year_col)}8",
                                detail="calcolata come (Importo FCDE + Parte disponibile AC riga 19) / Totale residui EP * 100",
                            )
                        updated_rows += 1
                        continue
                    if special_source.get("optional", False):
                        mark_unresolved(target_cell, f"No value found for {special_key or row_label}")
                        continue

                assert source_wb is not None

                if "sheet_name_contains" in special_source:
                    ws_bdap_src = _find_sheet_by_name_contains(source_wb, special_source["sheet_name_contains"])
                    if ws_bdap_src is None and "sheet_idx" in special_source:
                        ws_bdap_src = resolve_bdap_sheet(source_wb, special_source["sheet_idx"])
                    if ws_bdap_src is None and not special_source.get("optional", False):
                        raise KeyError(f"Missing sheet matching '{special_source['sheet_name_contains']}'")
                elif "sheet_idx" in special_source:
                    ws_bdap_src = resolve_bdap_sheet(source_wb, special_source["sheet_idx"])

                if ws_bdap_src is None:
                    if "default_if_missing" in special_source:
                        value = special_source["default_if_missing"]
                        actual_cell_ref = "DEFAULT_IF_MISSING"
                        percent_flag = bool(special_source.get("is_percentage", False))
                        yes_no_flag = bool(special_source.get("is_boolean_yes_no", False))
                        formatted_value = format_value_italian(value, percent=percent_flag, boolean_yes_no=yes_no_flag)
                        target_cell.value = formatted_value
                        if keep_source_reference and bdap_path is not None:
                            target_cell.comment = create_source_comment(
                                source_file_name=source_file_name,
                                detail=f"voce non presente | valore predefinito {formatted_value}",
                            )
                        updated_rows += 1
                        continue
                    elif special_source.get("optional", False):
                        mark_unresolved(target_cell, f"Missing sheet for {special_key or row_label}")
                        continue
                    continue

                value = None
                display_refs_handled = False

                if "first_non_zero" in special_source:
                    row_tol = max(0, _coerce_int_or_default(special_source.get("row_tolerance", 2), 2))

                    for option in special_source["first_non_zero"]:
                        ws_opt = resolve_bdap_sheet(source_wb, option["sheet_idx"])
                        candidate, candidate_ref = find_bdap_value_with_fallback(ws_opt, option["cell_ref"], max_offset=row_tol)

                        if coerce_numeric(candidate) not in (None, 0):
                            value = candidate
                            ws_bdap_src = ws_opt
                            actual_cell_ref = candidate_ref
                            break
                            
                    if value is None:
                        option = special_source["first_non_zero"][0]
                        ws_bdap_src = resolve_bdap_sheet(source_wb, option["sheet_idx"])
                        value, actual_cell_ref = find_bdap_value_with_fallback(ws_bdap_src, option["cell_ref"], max_offset=row_tol)
                
                elif "sum_cells" in special_source:
                    total = Decimal("0")
                    found_any = False
                    last_ref = None

                    row_tol = max(0, _coerce_int_or_default(special_source.get("row_tolerance", 1), 1))
                    search_prefix = special_source.get("search_key_prefix", None)
                    label_check_cells = special_source.get("label_check_cells", None)

                    expected_label_cfg = special_source.get("expected_label")

                    #Se sum_cells contiene solo la colonna:
                    sum_cells_cfg = list(special_source.get("sum_cells", []))
                    last_matched_text = ""
                    col_only = [c for c in sum_cells_cfg if isinstance(c, str) and re.match(r'^[A-Za-z]+$', c.strip())]
                    if col_only:
                        for col_letter in col_only:
                            col_idx = column_index_from_string(col_letter.upper())
                            #Scansiona le righe alla ricerca dell'etichetta
                            for r in range(1, ws_bdap_src.max_row + 1):
                                row_text = ""
                                max_check_cols = min(6, ws_bdap_src.max_column)
                                for c_idx in range(1, max_check_cols + 1):
                                    val = ws_bdap_src.cell(row=r, column=c_idx).value
                                    if isinstance(val, str):
                                        row_text += val + " "

                                match_found = False
                                if isinstance(expected_label_cfg, (list, tuple)):
                                    for lbl in expected_label_cfg:
                                        if lbl and normalize_text(str(lbl)) in normalize_text(row_text):
                                            match_found = True
                                            break
                                elif expected_label_cfg:
                                    if normalize_text(str(expected_label_cfg)) in normalize_text(row_text):
                                        match_found = True

                                if not match_found:
                                    continue

                                candidate = ws_bdap_src.cell(row=r, column=col_idx).value
                                if (num_candidate := coerce_numeric(candidate)) is not None:
                                    total += num_candidate
                                    found_any = True
                                    last_ref = f"{col_letter.upper()}{r}"
                                    last_matched_text = row_text

                        value = total if found_any else None
                        actual_cell_ref = last_ref
                    else:
                        #Lista o tupla
                        if isinstance(expected_label_cfg, (list, tuple)):
                            labels = list(expected_label_cfg)
                            sum_cells = sum_cells_cfg
                            for idx, lbl in enumerate(labels):
                                lbl_str = str(lbl).strip()
                                target_row_for_label = find_row_by_expected_label(
                                    ws_bdap_src, lbl_str, row_tolerance=row_tol, search_key_prefix=search_prefix, label_check_cells=label_check_cells
                                )
                                if target_row_for_label is None or idx >= len(sum_cells):
                                    continue

                                cell_ref = sum_cells[idx]

                                actual_cell_ref = _adjust_cell_ref_to_row(cell_ref, target_row_for_label) if target_row_for_label else cell_ref
                                candidate, candidate_ref = find_bdap_value_with_fallback(ws_bdap_src, actual_cell_ref, max_offset=2)
                                if (num_candidate := coerce_numeric(candidate)) is not None:
                                    total += num_candidate
                                    found_any = True
                                    last_ref = candidate_ref or actual_cell_ref

                        else:
                            target_row = None
                            if expected_label_cfg:
                                expected_label = str(expected_label_cfg).strip()
                                target_row = find_row_by_expected_label(
                                    ws_bdap_src, expected_label, row_tolerance=row_tol, search_key_prefix=search_prefix, label_check_cells=label_check_cells
                                )

                            for cell_ref in sum_cells_cfg:
                                actual_cell_ref = _adjust_cell_ref_to_row(cell_ref, target_row) if target_row else cell_ref
                                candidate, candidate_ref = find_bdap_value_with_fallback(ws_bdap_src, actual_cell_ref, max_offset=2)
                                if (num_candidate := coerce_numeric(candidate)) is not None:
                                    total += num_candidate
                                    found_any = True
                                    last_ref = candidate_ref or actual_cell_ref

                        value = total if found_any else None
                        actual_cell_ref = last_ref

                elif special_key == "fcdeinrapportoaresiduiattivi":
                    #Il valore viene già risolto dal foglio FCDE compilato prima dell'analisi.
                    pass
                
                elif "display_refs" in special_source:
                    display_refs = special_source["display_refs"]
                    use_static_refs = parse_bool_flag(special_source.get("static_column"), default=False)
                    row_tol = max(0, _coerce_int_or_default(special_source.get("row_tolerance", 2), 2))
                    lines = []
                    last_refs = []
                    logger.debug(
                        f"Processing display_refs for special_key={special_key} display_refs={display_refs} on sheet {ws_bdap_src.title if ws_bdap_src is not None else 'n/d'}"
                    )
                    for title, cell_ref in display_refs:
                        try:
                            base_row, base_col = coordinate_to_tuple(cell_ref)
                        except Exception:
                            base_row, base_col = None, None

                        candidate = None
                        candidate_ref = None
                        year_aborted = False

                        if base_row is not None:
                            target_row = base_row
                            found_title_row = find_nearby_title_row(
                                ws_bdap_src,
                                str(title),
                                base_row,
                                base_col,
                                row_tolerance=row_tol,
                            )
                            if found_title_row is not None:
                                target_row = found_title_row

                            #Se la mappatura fornisce un year_cell_ref esplicito (anche come lista),
                            #usalo prioritariamente per risolvere la colonna dell'anno.
                            y_col = None
                            if not use_static_refs and "year_cell_ref" in special_source:
                                refs = special_source["year_cell_ref"]
                                if isinstance(refs, (list, tuple)):
                                    for yref in refs:
                                        try:
                                            y_row, y_col_idx = coordinate_to_tuple(yref)
                                            val = ws_bdap_src.cell(row=y_row, column=y_col_idx).value
                                            if _coerce_year_value(val) == year:
                                                y_col = y_col_idx
                                                break
                                        except Exception:
                                            continue
                                else:
                                    try:
                                        y_row, y_col_idx = coordinate_to_tuple(refs)
                                        val = ws_bdap_src.cell(row=y_row, column=y_col_idx).value
                                        if _coerce_year_value(val) == year:
                                            y_col = y_col_idx
                                    except Exception:
                                        y_col = None
                            if not use_static_refs and y_col is None:
                                y_col = _resolve_dynamic_column(ws_bdap_src, year, target_row, special_key)
                            if y_col is not None:
                                year_cell = ws_bdap_src.cell(row=target_row, column=y_col)
                                candidate = year_cell.value
                                candidate_ref = year_cell.coordinate
                            else:
                                #Se non è stato possibile risolvere una colonna anno esplicita, tenta un
                                #fallback conservativo: leggi il `cell_ref` statico di base
                                #(senza offset). Questo aiuta quando file del questionario meno recenti
                                #memorizzano i valori in colonne fisse senza una chiara intestazione anno
                                #ed evita di lasciare il target vuoto per anni come il 2021.
                                try:
                                    actual_ref = f"{get_column_letter(base_col)}{target_row}" if base_col else cell_ref
                                    candidate, candidate_ref = find_bdap_value_with_fallback(ws_bdap_src, actual_ref, max_offset=0)
                                except Exception:
                                    #Se anche il fallback fallisce, contrassegna come interrotto solo quando
                                    #la tabella contiene effettivamente intestazioni di anno (per evitare
                                    #di mascherare situazioni reali di anni mancanti).
                                    if "year_cell_ref" in special_source or _table_has_year_headers(ws_bdap_src, base_row):
                                        year_aborted = True
                                    else:
                                        candidate = None
                                        candidate_ref = None

                        logger.debug(
                            f"display_refs: title={title}, cell_ref={cell_ref}, candidate={candidate}, candidate_ref={candidate_ref}, year_aborted={year_aborted}"
                        )
                        #Includi sempre la riga del titolo; mancante o interrotto -> mostra 0
                        if year_aborted:
                            num_val = Decimal('0')
                            last_refs.append(cell_ref)
                        else:
                            coerced = coerce_numeric(candidate)
                            if coerced is None:
                                num_val = Decimal('0')
                                last_refs.append(cell_ref)
                            else:
                                num_val = coerced
                                last_refs.append(candidate_ref or cell_ref)

                        formatted = format_value_italian(num_val)
                        lines.append(f"{title}: {formatted}")

                    value = "\n".join(lines)
                    actual_cell_ref = ";".join(str(r) for r in last_refs) if last_refs else "DISPLAY_REFS"
                    source_descr_override = f"foglio {ws_bdap_src.title} | " + " | ".join(f"{title}: cella {cell_ref}" for title, cell_ref in display_refs)
                    display_refs_handled = True
                
                elif "ratio_cells" in special_source:
                    num_ref, den_ref = special_source["ratio_cells"]
                    numerator, num_actual = find_bdap_value_with_fallback(ws_bdap_src, num_ref, max_offset=0)
                    denominator, den_actual = find_bdap_value_with_fallback(ws_bdap_src, den_ref, max_offset=0)
                    if (num_coerce := coerce_numeric(numerator)) and (den_coerce := coerce_numeric(denominator)) and den_coerce != 0:
                        value = num_coerce / den_coerce
                        if parse_bool_flag(special_source.get("ratio_percent", True)):
                            value *= Decimal("100")
                        actual_cell_ref = "CALCULATED_RATIO"
                        source_descr_override = f"foglio {ws_bdap_src.title}, formula {num_actual or num_ref}/{den_actual or den_ref}"
                        if parse_bool_flag(special_source.get("ratio_percent", True)):
                            source_descr_override += " * 100"
                
                elif "cell_refs" in special_source and "cell_ref" not in special_source:
                    #Caso: solo cell_refs (senza cell_ref), come anticipazionetesoreria
                    row_tol = max(0, _coerce_int_or_default(special_source.get("row_tolerance", 1), 1))
                    expected_label = str(special_source.get("expected_label", "")).strip()
                    label_check_cells = special_source.get("label_check_cells")
                    cell_refs = special_source.get("cell_refs", [])
                    
                    if expected_label and label_check_cells:
                        label_check_cells_list = label_check_cells if isinstance(label_check_cells, list) else [label_check_cells]
                        label_found_idx = None
                        target_norm = normalize_text(expected_label)
                        
                        #Cerca quale label_check_cell contiene l'etichetta
                        for idx, check_cell_ref in enumerate(label_check_cells_list):
                            try:
                                #Gestisce la notazione di intervallo come 'A25:C25'
                                if ':' in str(check_cell_ref):
                                    parts = str(check_cell_ref).split(':')
                                    check_cell_ref = parts[0]
                                
                                check_row, check_col = coordinate_to_tuple(check_cell_ref)
                                
                                for r_offset in range(-row_tol, row_tol + 1):
                                    curr_row = check_row + r_offset
                                    if curr_row < 1:
                                        continue
                                    
                                    cell_val = ws_bdap_src.cell(row=curr_row, column=check_col).value
                                    if isinstance(cell_val, str) and target_norm in normalize_text(cell_val):
                                        label_found_idx = idx
                                        break
                                
                                if label_found_idx is not None:
                                    break
                            except Exception:
                                continue
                        
                        #Se trovato, leggi da cell_refs[indice]
                        if label_found_idx is not None and label_found_idx < len(cell_refs):
                            value_cell_ref = cell_refs[label_found_idx]
                            value, actual_cell_ref = find_bdap_value_with_fallback(
                                ws_bdap_src,
                                value_cell_ref,
                                max_offset=row_tol
                            )
                        else:
                            #Se non trovato, fallback: prova prima cella in cell_refs
                            if cell_refs:
                                value, actual_cell_ref = find_bdap_value_with_fallback(
                                    ws_bdap_src,
                                    cell_refs[0],
                                    max_offset=row_tol
                                )
                            else:
                                value = None
                    else:
                        value = None
                
                elif "cell_ref" in special_source:
                    row_tol = max(0, _coerce_int_or_default(special_source.get("row_tolerance", 1), 1))
                    expected_labels = text_options(special_source.get("expected_label"))
                    label_check_cells = special_source.get("label_check_cells")
                    strict_expected_label = bool(special_source.get("strict_expected_label", False))
                    search_key_prefix = special_source.get("search_key_prefix", None)
                    
                    actual_base_ref = special_source["cell_ref"]
                    fallback_refs = special_source.get("fallback_cell_refs", [])
                    if isinstance(fallback_refs, str):
                        fallback_refs = [fallback_refs]
                    candidate_base_refs = [actual_base_ref] + [ref for ref in fallback_refs if ref]
                    is_static = special_source.get("static_column", False)
                    check_year_in_label = special_source.get("check_year_in_label", False)
                    
                    if (not is_static) or "year_cell_ref" in special_source:
                        try:
                            b_row, _ = coordinate_to_tuple(actual_base_ref)
                            y_col = _resolve_dynamic_column(ws_bdap_src, year, b_row, special_key)
                            
                            if y_col is not None:
                                actual_base_ref = f"{get_column_letter(y_col)}{b_row}"
                            else:
                                if "year_cell_ref" in special_source or _table_has_year_headers(ws_bdap_src, b_row):
                                    if not _has_calculation_fallback(special_source):
                                        mark_unresolved(target_cell, f"Year column {year} not found for {special_key or row_label}")
                                        continue
                        except Exception:
                            pass

                    if expected_labels:
                        if check_year_in_label:
                            #Logica esatta richiesta dall'utente: cerca l'etichetta E controlla che contenga l'anno
                            found_match = False
                            for base_ref in candidate_base_refs:
                                match = re.match(r"([A-Z]+)(\d+)", str(base_ref).upper())
                                if not match:
                                    continue
                                b_col_letter = match.group(1)
                                b_row = int(match.group(2))
                                b_col_idx = column_index_from_string(b_col_letter)

                                for r_offset in range(-row_tol, row_tol + 1):
                                    curr_row = b_row + r_offset
                                    if curr_row < 1:
                                        continue

                                    row_text = ""
                                    #Leggiamo il testo presente nelle celle delle etichette (es. A, B, C)
                                    for c_idx in range(1, 6):
                                        val = ws_bdap_src.cell(row=curr_row, column=c_idx).value
                                        if isinstance(val, str):
                                            row_text += val.lower() + " "

                                    #Controlla se la frase base esiste e se l'anno (es. "2024") è nella stessa frase
                                    if any(normalize_text(label) in normalize_text(row_text) for label in expected_labels) and str(year) in row_text:
                                        val_cell = ws_bdap_src.cell(row=curr_row, column=b_col_idx)
                                        value = val_cell.value
                                        actual_cell_ref = val_cell.coordinate
                                        actual_base_ref = base_ref
                                        found_match = True
                                        break
                                if found_match:
                                    break

                            if not found_match:
                                value = None
                        else:
                            for base_ref in candidate_base_refs:
                                for expected_label in expected_labels:
                                    value, actual_cell_ref = find_bdap_value_by_expected_label_near_cell(
                                        ws_bdap_src,
                                        base_ref,
                                        expected_label=expected_label,
                                        max_row_offset=row_tol,
                                        label_check_cells=label_check_cells,
                                        strict_expected_label=strict_expected_label,
                                        search_key_prefix=search_key_prefix,
                                    )
                                    if value is not None:
                                        actual_base_ref = base_ref
                                        break
                                if value is not None:
                                    break
                    
                    if expected_labels and value is None:
                        #La label attesa valida la riga quando possibile, ma non deve
                        #impedire l'uso della cella deterministica del mapping.
                        pass

                    if value is None and not special_source.get("only_fill_if_found", False):
                        for base_ref in candidate_base_refs:
                            value, actual_cell_ref = find_bdap_value_with_fallback(ws_bdap_src, base_ref, max_offset=row_tol)
                            if value is not None:
                                actual_base_ref = base_ref
                                break
                
                else:
                    value, actual_cell_ref = find_bdap_value_by_label(ws_bdap_src, special_source["label"])

                if value is None and "fallback_ratio_cells" in special_source:
                    ratio_ws = ws_bdap_src
                    if "fallback_ratio_sheet_name_contains" in special_source:
                        ratio_ws = _find_sheet_by_name_contains(source_wb, special_source["fallback_ratio_sheet_name_contains"])
                    elif "fallback_ratio_sheet_idx" in special_source:
                        ratio_ws = resolve_bdap_sheet(source_wb, special_source["fallback_ratio_sheet_idx"])
                    if ratio_ws is not None:
                        num_ref, den_ref = special_source["fallback_ratio_cells"]
                        numerator, num_actual = find_bdap_value_with_fallback(ratio_ws, num_ref, max_offset=0)
                        denominator, den_actual = find_bdap_value_with_fallback(ratio_ws, den_ref, max_offset=0)
                        if (num := coerce_numeric(numerator)) and (den := coerce_numeric(denominator)) and den != 0:
                            value = num / den
                            if parse_bool_flag(special_source.get("fallback_ratio_percent", True)):
                                value *= Decimal("100")
                            actual_cell_ref = "CALCULATED_FALLBACK_RATIO"
                            source_descr_override = f"foglio {ratio_ws.title}, fallback formula {num_actual or num_ref}/{den_actual or den_ref}"
                            if parse_bool_flag(special_source.get("fallback_ratio_percent", True)):
                                source_descr_override += " * 100"

                if value is None and "compute_if_missing" in special_source:
                    compute_rule = special_source["compute_if_missing"]
                    base_key = compute_rule.get("base")
                    subtract_keys = list(compute_rule.get("subtract", []))
                    if base_key in resolved_special_numeric_values and all(key in resolved_special_numeric_values for key in subtract_keys):
                        computed = resolved_special_numeric_values[base_key]
                        for key in subtract_keys:
                            computed -= resolved_special_numeric_values[key]
                        value = computed
                        actual_cell_ref = "CALCULATED"

                if value is None and "default_if_missing" in special_source:
                    value = special_source["default_if_missing"]
                    actual_cell_ref = "DEFAULT_IF_MISSING"

                if value is None:
                    fallback_label = first_text_option(special_source.get("label")) or first_text_option(special_source.get("expected_label"))
                    if fallback_label and not special_source.get("only_fill_if_found", False):
                        value, actual_cell_ref = find_bdap_value_by_label(ws_bdap_src, fallback_label)

                if value is None:
                    if "cell_ref" in special_source:
                        mark_unresolved(target_cell, f"No value found in cell {special_source['cell_ref']}")
                    else:
                        mark_unresolved(target_cell, f"No value found for {special_key or row_label}")
                    continue

                #Rispetta il flag percentuale e il flag booleano sì/no nella mappatura sorgente
                percent_flag = bool(special_source.get("is_percentage", False))
                yes_no_flag = bool(special_source.get("is_boolean_yes_no", False))
                formatted_value = format_value_italian(value, percent=percent_flag, boolean_yes_no=yes_no_flag)
                target_cell.value = formatted_value
                #Se è stato scritto un valore multiriga da display_refs, abilita wrapText per visualizzarlo
                try:
                    if display_refs_handled:
                        target_cell.alignment = Alignment(wrapText=True)
                    elif isinstance(formatted_value, str) and "\n" in formatted_value:
                        target_cell.alignment = Alignment(wrapText=True)
                except Exception:
                    pass
                if (numeric_value := coerce_numeric(value)) is not None and special_key is not None:
                    resolved_special_numeric_values[special_key] = numeric_value
                    if special_key == "prospettoevoluzionerisultatoammne":
                        resolved_special_numeric_values["risultatoamministrazionea"] = numeric_value
                    if special_key == "risultatoamministrazionea":
                        resolved_special_numeric_values["prospettoevoluzionerisultatoammne"] = numeric_value

                if keep_source_reference and bdap_path is not None:
                    lbl = special_source.get("label") if isinstance(special_source, dict) else None
                    if special_key == "parteaccantonatab" and actual_cell_ref not in ("CALCULATED", "DEFAULT_IF_MISSING"):
                        target_cell.comment = create_parte_accantonata_comment(
                            source_file_name=source_file_name,
                            sheet_name=ws_bdap_src.title if ws_bdap_src else None,
                            cell_ref=actual_cell_ref,
                            total_formatted_val=formatted_value,
                            wb_bdap=source_wb,
                        )
                    elif source_descr_override is not None:
                        target_cell.comment = create_source_comment(
                            source_file_name=source_file_name,
                            source_descr=source_descr_override,
                            label=lbl,
                        )
                    elif actual_cell_ref == "CALCULATED":
                        missing_ref = str(special_source.get("cell_ref", "sorgente prevista"))
                        target_cell.comment = create_source_comment(
                            source_file_name=source_file_name,
                            sheet_name=ws_bdap_src.title if ws_bdap_src else None,
                            label=lbl,
                            detail=f"valore non trovato in {missing_ref} | calcolata come A-B-C-D",
                        )
                    elif actual_cell_ref == "DEFAULT_IF_MISSING":
                        target_cell.comment = create_source_comment(
                            source_file_name=source_file_name,
                            sheet_name=ws_bdap_src.title if ws_bdap_src else None,
                            label=lbl,
                            detail=f"voce non trovata nella sorgente | valore predefinito {formatted_value}",
                        )
                    elif special_key == "fondivincolaticovid" and ws_bdap_src is not None and "a2" in ws_bdap_src.title.lower() and "solidarieta" in normalize_text(last_matched_text):
                        target_cell.comment = create_source_comment(
                            source_file_name=source_file_name,
                            sheet_name=ws_bdap_src.title,
                            cell_ref=actual_cell_ref,
                            label=lbl,
                            detail="importo lordo da All. a2 col. O (Fondo solidarietà alimentare)",
                        )
                    else:
                        target_cell.comment = create_source_comment(
                            source_file_name=source_file_name,
                            sheet_name=ws_bdap_src.title if ws_bdap_src else None,
                            cell_ref=actual_cell_ref,
                            label=lbl,
                        )

                updated_rows += 1
                continue

            value = None
            actual_source = None

            if parsed is not None:
                ws_bdap_ref = resolve_bdap_sheet(wb_bdap, sheet_token)
                bdap_cell = parsed[1]
                value, actual_cell_ref = find_bdap_value_with_fallback(ws_bdap_ref, bdap_cell, max_offset=2)
                if value is not None:
                    actual_source = format_source_location(ws_bdap_ref.title, actual_cell_ref)

            if value is None:
                raise KeyError(f"No value found for BDAP reference {reference_text or target_cell.coordinate}")

            formatted_value = format_value_italian(value)
            target_cell.value = formatted_value
            
            if keep_source_reference and bdap_path is not None:
                target_cell.comment = create_source_comment(
                    source_file_name=bdap_path.name,
                    sheet_name=ws_bdap_ref.title if ws_bdap_ref else sheet_token,
                    cell_ref=actual_cell_ref if parsed is not None else None,
                )
            
            updated_rows += 1

        except (ValueError, TypeError, KeyError, IndexError, AttributeError) as exc:
            reason = f"{type(exc).__name__}: {exc}"
            mark_unresolved(target_cell, reason)
            logger.warning("Unresolved BDAP reference at row %s (cell=%s, reference=%r): %s", row_idx, target_cell.coordinate, target_cell.value, reason)

    if unresolved_by_reason:
        logger.info("Unresolved BDAP reference summary:")
        for reason, count in sorted(unresolved_by_reason.items(), key=lambda item: item[1], reverse=True):
            logger.info("- %s -> %s", reason, count)

    if owns_analysis_wb:
        fix_all_comments_in_workbook(wb_analysis)
        wb_analysis.save(output_path)
    if owns_questionario_cache:
        closed_workbook_ids = set()
        for wb_data, wb_formula in questionario_workbook_cache.values():
            for workbook in (wb_data, wb_formula):
                if workbook is not None and id(workbook) not in closed_workbook_ids:
                    workbook.close()
                    closed_workbook_ids.add(id(workbook))
        if wb_questionario is not None and id(wb_questionario) not in closed_workbook_ids:
            wb_questionario.close()
            closed_workbook_ids.add(id(wb_questionario))
        if wb_questionario_formula is not None and id(wb_questionario_formula) not in closed_workbook_ids:
            wb_questionario_formula.close()
            closed_workbook_ids.add(id(wb_questionario_formula))
    if wb_indicatori is not None:
        wb_indicatori.close()
    if owns_bdap_wb and wb_bdap is not None:
        wb_bdap.close()
    if owns_analysis_wb:
        wb_analysis.close()
    return updated_rows, unresolved_references


#Formatta tutte le celle dei dati compilati con allineamento centrato sia orizzontale che verticale.
#Individua le colonne degli anni nelle intestazioni (es. 2020..2026) e applica
#l'allineamento centrato mantenendo inalterata l'eventuale proprietà di a capo automatico
#(wrap_text). Esclude fogli di solo testo come ``MAPPATURE BDAP`` o ``CONTROLLI-POST``.
#Args:
#workbook_or_path: Percorso del file Excel :class:`pathlib.Path` o stringa, oppure istanza :class:`openpyxl.Workbook`.
#log: Funzione facoltativa per registrare messaggi informativi sul numero di celle formattate.
def format_inserted_data_cells_center(
    workbook_or_path: Union[str, Path, object],
    log: Optional[Callable[[str], None]] = None,
) -> None:
    should_save = False
    if isinstance(workbook_or_path, (str, Path)):
        wb = load_workbook(workbook_or_path)
        should_save = True
        save_path = Path(workbook_or_path)
    else:
        wb = workbook_or_path
        save_path = None

    try:
        #Applica l'allineamento centrato verticale e orizzontale alla cella preservando wrap_text
        def _format_cell_center(cell) -> None:
            if isinstance(cell, MergedCell):
                return
            wt = bool(cell.alignment.wrap_text) if cell.alignment else False
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=wt)

        total_formatted = 0
        for sname in wb.sheetnames:
            ws = wb[sname]
            norm_name = normalize_text(sname)
            if norm_name in ("mappaturebdap", "controllipost"):
                continue

            ws_cells = getattr(ws, "_cells", None)
            if ws_cells:
                populated_rows = sorted({r for (r, c), cell in ws_cells.items() if c <= 25 and cell.value is not None})
                ws_max_row = populated_rows[-1] if populated_rows else 1
                ws_max_col = max((c for (_r, c), cell in ws_cells.items() if cell.value is not None), default=1)
            else:
                populated_rows = None
                ws_max_row = ws.max_row or 1
                ws_max_col = ws.max_column or 1

            #1. Rileva colonne per anno (ANALISI CONTABILE, FCDE, Piano Indicatori, ecc.)
            r_hdr = None
            year_cols: list[int] = []
            for r in range(1, min(ws_max_row, 6) + 1):
                cols: list[int] = []
                for c in range(1, ws_max_col + 1):
                    val = ws_cells[(r, c)].value if (ws_cells is not None and (r, c) in ws_cells) else (None if ws_cells is not None else ws.cell(row=r, column=c).value)
                    y = _coerce_year_value(val)
                    if y is not None and 2000 <= y <= 2099:
                        cols.append(c)
                if len(cols) >= 2:
                    r_hdr = r
                    year_cols = cols
                    break

            if r_hdr is not None and year_cols:
                sheet_formatted = 0
                rows_to_format = (
                    [r for r in populated_rows if r > r_hdr]
                    if populated_rows is not None
                    else range(r_hdr + 1, ws_max_row + 1)
                )
                for r in rows_to_format:
                    if populated_rows is None:
                        row_has_content = any(
                            ws.cell(row=r, column=c).value is not None
                            for c in range(1, min(ws_max_col, 25) + 1)
                        )
                        if not row_has_content:
                            continue
                    for c in year_cols:
                        cell = ws.cell(row=r, column=c)
                        _format_cell_center(cell)
                        sheet_formatted += 1
                total_formatted += sheet_formatted
                if log and sheet_formatted > 0:
                    log(f"Foglio '{sname}': formattate {sheet_formatted} celle dati al centro.")

            #2. Gestione specifica foglio ANAGRAFICA
            elif "anagrafica" in norm_name:
                sheet_formatted = 0
                #Sezione 1: Dati generali dell'ente (colonna C, valori)
                for r in range(5, min(ws_max_row, 11) + 1):
                    cell = ws.cell(row=r, column=3)
                    if cell.value is not None:
                        _format_cell_center(cell)
                        sheet_formatted += 1
                #Sezioni 2 e 3: Tabelle per esercizio
                for r in range(12, ws_max_row + 1):
                    val_b = ws.cell(row=r, column=2).value
                    y = _coerce_year_value(val_b)
                    if y is not None and 2000 <= y <= 2099:
                        for c in range(2, min(ws_max_col, 9) + 1):
                            cell = ws.cell(row=r, column=c)
                            if cell.value is not None:
                                _format_cell_center(cell)
                                sheet_formatted += 1
                total_formatted += sheet_formatted
                if log and sheet_formatted > 0:
                    log(f"Foglio '{sname}': formattate {sheet_formatted} celle dati al centro.")

        if should_save and save_path is not None:
            fix_all_comments_in_workbook(wb)
            wb.save(save_path)
            if log:
                log(f"Formattazione centrata completata: {total_formatted} celle aggiornate in {save_path.name}")
    finally:
        if should_save:
            wb.close()

