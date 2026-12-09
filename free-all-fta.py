#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Markov-only allocative FTA updater with top-down safety-target propagation.
Usage: python3 free-all-fta.py workbook.xlsx [--diag]
Output: workbook_alloc.xlsx unless a custom output path is selected.
"""
from __future__ import annotations
import argparse, re, math
from dataclasses import dataclass
from enum import Enum
from pathlib import Path
from collections import defaultdict
from typing import Any, Dict, List, Optional, Set, Tuple
import openpyxl
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter, range_boundaries
from openpyxl.worksheet.table import Table, TableColumn, TableStyleInfo
from openpyxl.worksheet.filters import AutoFilter

ID_SPLIT = " - "
TREE_COL_RE = re.compile(r"^L(\d{1,2})_(ID|TYPE)$", re.I)
GREEN_FILL = PatternFill(fill_type="solid", start_color="C6EFCE", end_color="C6EFCE")
RED_FILL = PatternFill(fill_type="solid", start_color="FFC7CE", end_color="FFC7CE")
YELLOW_FILL = PatternFill(fill_type="solid", start_color="FFF2CC", end_color="FFF2CC")


def clean_id(v: Any) -> str:
    if v is None:
        return ""
    s = str(v).replace("\r", " ").replace("\n", " ").replace("\t", " ").strip()
    return s.split(ID_SPLIT, 1)[0].strip() if ID_SPLIT in s else s


def hkey(v: Any) -> str:
    return str(v).strip().lower() if v is not None else ""


def headers(ws) -> Dict[str, int]:
    return {hkey(ws.cell(1, c).value): c for c in range(1, ws.max_column + 1) if ws.cell(1, c).value is not None}


def ensure_col(ws, name: str, after: Optional[str] = None) -> int:
    hs = headers(ws)
    k = name.lower()
    if k in hs:
        return hs[k]
    if after and after.lower() in hs:
        c = hs[after.lower()] + 1
        ws.insert_cols(c)
        ws.cell(1, c).value = name
        return c
    c = ws.max_column + 1
    ws.cell(1, c).value = name
    return c


def rows_by_id(ws) -> Tuple[Dict[str, int], Dict[str, int]]:
    hs = headers(ws)
    idc = hs.get("id")
    out: Dict[str, int] = {}
    if idc:
        for r in range(2, ws.max_row + 1):
            rid = clean_id(ws.cell(r, idc).value)
            if rid:
                ws.cell(r, idc).value = rid
                out[rid] = r
    return hs, out


def ref(sheet: str, row: int, col: int, absref: bool = True) -> str:
    addr = f"${get_column_letter(col)}${row}" if absref else f"{get_column_letter(col)}{row}"
    return f"'{sheet.replace(chr(39), chr(39) * 2)}'!{addr}"


def plus(parts: List[str]) -> str:
    ps = [p for p in parts if p and p != "0"]
    return "(" + "+".join(ps) + ")" if ps else "0"


def prod(parts: List[str]) -> str:
    ps: List[str] = []
    for p in parts:
        if not p or p == "1":
            continue
        if p == "0":
            return "0"
        ps.append(p)
    return "(" + "*".join(ps) + ")" if ps else "1"


def model(v: Any) -> str:
    m = str(v).strip().lower().replace(" ", "") if v is not None else ""
    if m in ("constantrate", "constant_rate"):
        return "ConstantRate"
    if m == "fixed":
        return "Fixed"
    if m in ("probability", "fixed(probability)"):
        return "Probability"
    if m in ("multiplicity", "multiplicity(alloc)"):
        return "Multiplicity"
    if m == "true":
        return "True"
    if m == "false":
        return "False"
    return str(v).strip() if v is not None else "Unknown"


def tree_cols(ws) -> List[Tuple[int, int, Optional[int]]]:
    d: Dict[int, Dict[str, int]] = defaultdict(dict)
    for c in range(1, ws.max_column + 1):
        m = TREE_COL_RE.match(str(ws.cell(1, c).value or "").strip())
        if m:
            d[int(m.group(1))][m.group(2).upper()] = c
    return [(lvl, d[lvl]["ID"], d[lvl].get("TYPE")) for lvl in sorted(d) if "ID" in d[lvl]]


def tree_sheet(wb, tree_name: str = "tree"):
    if not tree_name:
        raise ValueError("--tree-name requires a worksheet name")
    if tree_name not in wb.sheetnames:
        raise ValueError(f"Tree worksheet '{tree_name}' was not found")
    ws = wb[tree_name]
    if not tree_cols(ws):
        raise ValueError(f"Worksheet '{tree_name}' does not contain a tree")
    return ws


def parse_tree(ws, event_ids: Set[str], gate_ids: Set[str]):
    """Parse a vertically indented tree: one node per row, level given by Lxx_ID."""
    gtype: Dict[str, str] = {}
    nodes: List[Tuple[str, Optional[str], List[str]]] = []  # (id, type, children) per tree row
    last_at_level: Dict[int, int] = {}  # level -> index into nodes
    cols = tree_cols(ws)
    for r in range(2, ws.max_row + 1):
        current = None
        for lvl, idc, typec in cols:
            rid = clean_id(ws.cell(r, idc).value)
            if not rid:
                continue
            ws.cell(r, idc).value = rid
            raw = str(ws.cell(r, typec).value).strip() if typec and ws.cell(r, typec).value is not None else ""
            typ = raw.upper() if raw else None
            current = (lvl, rid, typ)
            break
        if current is None:
            continue
        lvl, rid, typ = current
        if rid in gate_ids and typ and typ != "NULL":
            if typ not in ("AND", "OR"):
                raise ValueError(f"Unsupported gate type '{typ}' for gate '{rid}'. Only AND/OR are accepted.")
            gtype[rid] = typ
        parent_index = None
        for plvl in sorted([x for x in last_at_level if x < lvl], reverse=True):
            parent_index = last_at_level[plvl]
            break
        if parent_index is not None and nodes[parent_index][0] in gate_ids:
            nodes[parent_index][2].append(rid)
        nodes.append((rid, typ, []))
        last_at_level[lvl] = len(nodes) - 1
        for dlvl in [x for x in list(last_at_level) if x > lvl]:
            del last_at_level[dlvl]

    occurrences: Dict[str, Set[Tuple[Optional[str], Tuple[str, ...]]]] = defaultdict(set)
    children: Dict[str, List[str]] = {rid: [] for rid, _typ, _chs in nodes if rid in gate_ids}
    for rid, typ, chs in nodes:
        if rid in gate_ids and chs:
            unique_children = tuple(dict.fromkeys(chs))
            occurrences[rid].add((typ, unique_children))
            children[rid] = list(unique_children)
    for gid, variants in occurrences.items():
        if len(variants) > 1:
            details = "; ".join(f"type {typ or 'missing'}, children {', '.join(chs)}" for typ, chs in sorted(variants, key=str))
            raise ValueError(
                f"ERROR: Gate '{gid}' is defined with different children or AND/OR types in tree '{ws.title}' ({details}). "
                "Each gate ID must have a single definition; use a distinct ID for each gate."
            )
    return children, gtype


def _duplicate_ids(ws) -> List[str]:
    """Return IDs that appear on more than one row of an events or gates worksheet."""
    idc = headers(ws).get("id")
    if not idc:
        return []
    counts: Dict[str, int] = defaultdict(int)
    for r in range(2, ws.max_row + 1):
        rid = clean_id(ws.cell(r, idc).value)
        if rid:
            counts[rid] += 1
    return sorted(rid for rid, n in counts.items() if n > 1)


def _resolve_shadowed_ids(children, erows, grows):
    """Resolve IDs defined in both events and gates: a node with children in the selected tree is a gate, otherwise an event."""
    gate_nodes = {k for k in grows if children.get(k)}
    event_rows = {k: v for k, v in erows.items() if k not in gate_nodes}
    gate_rows = {k: v for k, v in grows.items() if k in gate_nodes or k not in erows}
    return event_rows, gate_rows


class Classification(str, Enum):
    FREQUENCY = "FREQUENCY"
    DIMENSIONLESS = "DIMENSIONLESS"
    BOOLEAN_TRUE = "BOOLEAN_TRUE"
    BOOLEAN_FALSE = "BOOLEAN_FALSE"
    INVALID = "INVALID"


@dataclass(frozen=True)
class ClassificationResult:
    node_id: str
    classification: Classification
    model: str
    has_frequency: bool = False
    has_valid_state_duration: bool = False
    equivalent_restoration_time_available: bool = False
    source_event_ids: Tuple[str, ...] = ()
    source_event_details: Tuple[str, ...] = ()
    source_gate_ids: Tuple[str, ...] = ()
    reason_if_invalid: str = ""
    multiplicity: bool = False
    frequency_value: Optional[float] = None
    mttr_value: Optional[float] = None
    factor_value: Optional[float] = None

    @property
    def dimension(self) -> str:
        if self.has_frequency or self.classification in (
            Classification.FREQUENCY,
        ):
            return "FREQUENCY"
        if self.classification == Classification.INVALID:
            return "INVALID"
        return "DIMENSIONLESS"

    @property
    def has_restoration_time(self) -> bool:
        return self.equivalent_restoration_time_available

    @property
    def origin(self) -> str:
        return self.classification.value

    def describe(self) -> str:
        labels = {
            Classification.FREQUENCY: "FREQUENCY [1/h], MTTR [h] available",
            Classification.DIMENSIONLESS: "DIMENSIONLESS [-]",
            Classification.BOOLEAN_TRUE: "BOOLEAN_TRUE [-]",
            Classification.BOOLEAN_FALSE: "BOOLEAN_FALSE [-]",
            Classification.INVALID: f"INVALID / unknown model '{self.model}'",
        }
        return labels[self.classification]


def _is_dimensionless_result(result: ClassificationResult) -> bool:
    return result.dimension == "DIMENSIONLESS" or result.classification in (
        Classification.BOOLEAN_TRUE,
        Classification.BOOLEAN_FALSE,
    )


def _numeric_value(value):
    if isinstance(value, bool):
        return float(value)
    if isinstance(value, (int, float)):
        return float(value)
    if isinstance(value, str) and not value.strip().startswith("="):
        try:
            return float(value.strip().replace(",", "."))
        except ValueError:
            return None
    return None


def _event_value_errors(eid: str, event_model: str, allocated, duration, raw_allocated=None, raw_duration=None) -> List[str]:
    errors = []
    value = _numeric_value(allocated)
    if event_model in ("ConstantRate", "Fixed", "Probability", "Multiplicity") and allocated is None:
        message = "allocated value formula could not be evaluated" if isinstance(raw_allocated, str) and raw_allocated.strip().startswith("=") else "allocated value is missing"
        errors.append(f"ERROR: Invalid Markov event '{eid}' ({event_model}): {message}.")
    elif value is None:
        errors.append(f"ERROR: Invalid Markov event '{eid}' ({event_model}): allocated value must be numeric when evaluable.")
    if value is not None and not math.isfinite(value):
        errors.append(f"ERROR: Event '{eid}' ({event_model}) has a non-finite allocated value.")
    elif value is not None:
        if event_model in ("ConstantRate", "Fixed") and value < 0:
            errors.append(f"ERROR: Event '{eid}' ({event_model}) frequency/rate must be non-negative [1/h].")
        elif event_model == "Probability" and not 0 <= value <= 1:
            errors.append(f"ERROR: Event '{eid}' Probability must be between 0 and 1 inclusive [-].")
        elif event_model == "Multiplicity" and value < 0:
            errors.append(f"ERROR: Event '{eid}' Multiplicity must be non-negative [-].")
    if event_model in ("ConstantRate", "Fixed"):
        if duration is None:
            mttr_message = "formula could not be evaluated" if isinstance(raw_duration, str) and raw_duration.strip().startswith("=") else "missing"
            errors.append(
                f"ERROR: Invalid Markov event '{eid}'.\n\nModel: {event_model}\nFrequency: {allocated!r} [1/h]\nMTTR: {mttr_message}\n\n"
                "The Markov model requires every ConstantRate and Fixed event to have a strictly positive MTTR [h]. "
                "For a human or operational Fixed event, MTTR is the mean duration of the resulting erroneous or unsafe state; it is not repair of the person."
            )
        else:
            t = _numeric_value(duration)
            if t is None:
                errors.append(f"ERROR: Event '{eid}' ({event_model}) MTTR formula/value could not be validated as numeric [h].")
            elif t is not None and (not math.isfinite(t) or t <= 0):
                errors.append(f"ERROR: Event '{eid}' ({event_model}) MTTR must be strictly positive [h].")
    return errors


def _invalid_gate_message(gid: str, typ: str, operands: List[ClassificationResult], reason: str) -> str:
    child_lines = []
    for operand in operands:
        child_lines.append(f"  - {operand.node_id}: {operand.model} / {operand.describe()}")
        if operand.model == "Gate" and operand.source_event_details:
            child_lines.extend(f"      source: {detail}" for detail in operand.source_event_details)
    children_text = "\n".join(child_lines)
    return (
        f"ERROR: Invalid Markov {typ} gate '{gid}'.\n\nIncompatible children:\n{children_text}\n\n"
        f"{reason}\nAll combinations not explicitly supported by the Markov compatibility matrix are rejected."
    )


def _merge_sources(operands: List[ClassificationResult], gate_id: Optional[str] = None):
    events = tuple(dict.fromkeys(event for item in operands for event in item.source_event_ids))
    details = tuple(dict.fromkeys(detail for item in operands for detail in item.source_event_details))
    gates = tuple(dict.fromkeys(gate for item in operands for gate in item.source_gate_ids))
    if gate_id:
        gates = tuple(dict.fromkeys((*gates, gate_id)))
    return events, details, gates


def _gate_classification(gid: str, classification: Classification, operands: List[ClassificationResult],
                         has_state: bool = False, reason: str = "", frequency_value=None,
                         mttr_value=None, factor_value=None) -> ClassificationResult:
    events, details, gates = _merge_sources(operands, gid)
    return ClassificationResult(
        node_id=gid,
        classification=classification,
        model="Gate",
        has_frequency=classification == Classification.FREQUENCY,
        has_valid_state_duration=has_state,
        equivalent_restoration_time_available=has_state,
        source_event_ids=events,
        source_event_details=details,
        source_gate_ids=gates,
        reason_if_invalid=reason,
        multiplicity=any(o.multiplicity for o in operands),
        frequency_value=frequency_value,
        mttr_value=mttr_value,
        factor_value=factor_value,
    )


def _validate_and(gid: str, operands: List[ClassificationResult]) -> ClassificationResult:
    frequency = [o for o in operands if o.dimension == "FREQUENCY"]
    invalid = [o for o in operands if o.dimension == "INVALID"]
    if invalid:
        raise ValueError(_invalid_gate_message(gid, "AND", invalid, "Unknown or unclassifiable operands are rejected by default."))
    if not frequency:
        if any(o.classification == Classification.BOOLEAN_FALSE for o in operands):
            result_type = Classification.BOOLEAN_FALSE
            factor_value = 0.0
        elif operands and all(o.classification == Classification.BOOLEAN_TRUE for o in operands):
            result_type = Classification.BOOLEAN_TRUE
            factor_value = 1.0
        else:
            result_type = Classification.DIMENSIONLESS
            values = [o.factor_value for o in operands]
            factor_value = math.prod(values) if all(v is not None for v in values) else None
        return _gate_classification(gid, result_type, operands, frequency_value=None, mttr_value=None,
                                    reason="", has_state=False, factor_value=factor_value)
    invalid_frequency = [o for o in frequency if not o.equivalent_restoration_time_available]
    if invalid_frequency:
        raise ValueError(_invalid_gate_message(
            gid, "AND", invalid_frequency,
            "Every ConstantRate and Fixed frequency operand must have a valid positive MTTR [h] before Markov calculation."
        ))
    t_values = [o.mttr_value for o in frequency]
    w_values = [o.frequency_value for o in frequency]
    mttr = (1.0 / sum(1.0 / t for t in t_values)) if len(frequency) > 1 and all(t and t > 0 for t in t_values) else (t_values[0] if len(frequency) == 1 else None)
    if len(frequency) == 1:
        frequency_value = w_values[0]
    elif all(w is not None for w in w_values) and all(t is not None and t > 0 for t in t_values):
        frequency_value = math.prod(w * t for w, t in zip(w_values, t_values)) * sum(1 / t for t in t_values)
    else:
        frequency_value = None
    factors = [o.factor_value for o in operands if o.dimension == "DIMENSIONLESS"]
    if any(o.classification == Classification.BOOLEAN_FALSE for o in operands):
        frequency_value = 0.0
    elif frequency_value is not None and factors and all(f is not None for f in factors):
        frequency_value *= math.prod(factors)
    return _gate_classification(gid, Classification.FREQUENCY, operands, has_state=True,
                                frequency_value=frequency_value, mttr_value=mttr)


def _validate_or(gid: str, operands: List[ClassificationResult]) -> ClassificationResult:
    invalid = [o for o in operands if o.dimension == "INVALID" or (o.dimension == "DIMENSIONLESS" and o.multiplicity)]
    if invalid:
        raise ValueError(_invalid_gate_message(
            gid, "OR", invalid,
                "OR accepts only frequency operands or Probability/Boolean operands. Multiplicity allocation factors are AND-only and cannot be OR-combined, directly or through a factor-only gate."
        ))
    dims = {o.dimension for o in operands}
    if len(dims) != 1:
        raise ValueError(_invalid_gate_message(
            gid, "OR", operands,
            "Frequency [1/h] and dimensionless operands cannot be combined by OR. Use a consistent dimensional model for all OR branches."
        ))
    if dims == {"FREQUENCY"}:
        if any(not o.equivalent_restoration_time_available for o in operands):
            raise ValueError(_invalid_gate_message(gid, "OR", operands, "Every frequency operand must carry a valid positive MTTR [h]."))
        w_values = [o.frequency_value for o in operands]
        t_values = [o.mttr_value for o in operands]
        total_w = sum(w_values) if all(w is not None for w in w_values) else None
        mttr = (sum(w * t for w, t in zip(w_values, t_values)) / total_w) if total_w and total_w > 0 and all(t is not None for t in t_values) else None
        return _gate_classification(gid, Classification.FREQUENCY, operands, has_state=mttr is not None,
                                    frequency_value=total_w, mttr_value=mttr)
    if dims == {"DIMENSIONLESS"}:
        if any(o.classification == Classification.BOOLEAN_TRUE for o in operands):
            classification = Classification.BOOLEAN_TRUE
            factor_value = 1.0
        elif all(o.classification == Classification.BOOLEAN_FALSE for o in operands):
            classification = Classification.BOOLEAN_FALSE
            factor_value = 0.0
        else:
            classification = Classification.DIMENSIONLESS
            values = [o.factor_value for o in operands]
            factor_value = min(1.0, sum(values)) if all(v is not None for v in values) else None
        return _gate_classification(gid, classification, operands, factor_value=factor_value)
    raise ValueError(_invalid_gate_message(gid, "OR", operands, "The gate output dimension cannot be determined."))


def validate_cut_sets(cut_sets, classify_event, children, gate_types) -> List[str]:
    """Apply the same AND compatibility rules to every Boolean-expanded cut set."""
    errors = []
    descendant_events = {}

    def events_below(node):
        if node in descendant_events:
            return descendant_events[node]
        if node not in children:
            result = {node}
        else:
            result = set().union(*(events_below(child) for child in children[node])) if children[node] else set()
        descendant_events[node] = result
        return result

    for index, ids in enumerate(cut_sets, start=1):
        operands = [classify_event(eid) for eid in ids]
        try:
            _validate_and(f"CS-{index}", operands)
        except ValueError:
            missing_mttr = [o for o in operands if o.dimension == "FREQUENCY" and not o.equivalent_restoration_time_available]
            if missing_mttr:
                for operand in missing_mttr:
                    errors.append(
                        f"ERROR: Minimal cut set CS-{index} cannot be quantified.\n\n"
                        f"Frequency-producing event '{operand.node_id}' uses model {operand.model} but has no valid MTTR.\n\n"
                        "In the Markov model, every ConstantRate and Fixed event must have a frequency [1/h] and a strictly positive MTTR [h]. "
                        "For a human or operational Fixed event, MTTR is the mean duration of the resulting erroneous or unsafe state."
                    )
                continue
            invalid_gate_reports = []
            cut_set_ids = set(ids)
            for gid, typ in gate_types.items():
                if typ != "AND":
                    continue
                contributing = []
                contributing_events = []
                for child in children.get(gid, []):
                    event_ids = events_below(child) & cut_set_ids
                    if event_ids:
                        contributing.append(child)
                        contributing_events.extend(sorted(event_ids))
                child_operands = [classify_event(eid) for eid in dict.fromkeys(contributing_events)]
                if len(contributing) > 1:
                    try:
                        _validate_and(gid, child_operands)
                    except ValueError as exc:
                        invalid_gate_reports.append(str(exc))
            if invalid_gate_reports:
                errors.extend(invalid_gate_reports)
            else:
                lines = "\n".join(f"  - {o.node_id}: {o.model} / {o.describe()}" for o in operands)
                source_gates = tuple(dict.fromkeys(gate for operand in operands for gate in operand.source_gate_ids))
                if not source_gates:
                    source_gates = tuple(
                        gid for gid in gate_types
                        if events_below(gid) & cut_set_ids
                    )
                source_text = f"\nSource gates: {', '.join(source_gates)}" if source_gates else ""
                errors.append(
                    f"ERROR: Minimal cut set CS-{index} cannot be quantified by the supported Markov model.\n\nEvents:\n{lines}{source_text}\n\n"
                    "A minimal cut set is quantified as an AND combination. One or more operands are unclassifiable or violate the supported Markov input requirements. "
                    "Confirm each event model and ensure every ConstantRate and Fixed event has a valid frequency [1/h] and positive MTTR [h]."
                )
    return errors


def validate_model(workbook, tree_name: str = "tree", value_workbook=None):
    """Validate every selected-tree gate and every minimal cut set before outputs are touched."""
    if "events" not in workbook.sheetnames or "gates" not in workbook.sheetnames:
        raise ValueError("Workbook must contain 'events' and 'gates' worksheets.")
    we, wg, wt = workbook["events"], workbook["gates"], tree_sheet(workbook, tree_name)
    eh, erows = rows_by_id(we)
    gh, grows = rows_by_id(wg)
    eh, gh = headers(we), headers(wg)
    for col in ("model_type", "allocated value", "mean_repair_time"):
        if col not in eh:
            raise ValueError(f"Missing events column: {col}")
    for col in ("formula", "safety target"):
        if col not in gh:
            raise ValueError(f"Missing gates column: {col}")
    errors: List[str] = []
    for sheet_name, ws in (("events", we), ("gates", wg)):
        duplicates = _duplicate_ids(ws)
        if duplicates:
            errors.append(f"ERROR: Duplicate ID(s) in the '{sheet_name}' worksheet: {', '.join(duplicates)}. Each ID must be unique within a worksheet.")
    shared_ids = sorted(set(erows) & set(grows))
    if shared_ids:
        errors.append(
            f"ERROR: ID(s) defined in both the 'events' and 'gates' worksheets: {', '.join(shared_ids)}. "
            "Event and gate IDs share one namespace; rename one of each duplicate so every ID refers to a single node."
        )
    children, gtypes = parse_tree(wt, set(erows), set(grows))
    erows, grows = _resolve_shadowed_ids(children, erows, grows)
    em = eh["model_type"]
    memo: Dict[str, ClassificationResult] = {}
    visiting: Set[str] = set()

    def event_class(eid: str) -> ClassificationResult:
        if eid in memo:
            return memo[eid]
        row = erows[eid]
        m = model(we.cell(row, em).value)
        raw_allocated = we.cell(row, eh["allocated value"]).value
        raw_duration = we.cell(row, eh["mean_repair_time"]).value
        allocated = _eval_cell(workbook, value_workbook, "events", row, eh["allocated value"], {}) if value_workbook is not None else raw_allocated
        duration = _eval_cell(workbook, value_workbook, "events", row, eh["mean_repair_time"], {}) if value_workbook is not None else raw_duration
        if m in ("ConstantRate", "Fixed", "Probability", "Multiplicity"):
            errors.extend(_event_value_errors(eid, m, allocated, duration, raw_allocated, raw_duration))
        if m in ("ConstantRate", "Fixed"):
            rate = _numeric_value(allocated)
            mttr = _numeric_value(duration)
            has_t = mttr is not None and math.isfinite(mttr) and mttr > 0
            result = ClassificationResult(
                eid, Classification.FREQUENCY, m, has_frequency=True,
                has_valid_state_duration=has_t,
                equivalent_restoration_time_available=has_t,
                source_event_ids=(eid,), source_event_details=(f"{eid}: {m} / FREQUENCY",),
                frequency_value=rate, mttr_value=mttr,
            )
        elif m == "Probability":
            result = ClassificationResult(eid, Classification.DIMENSIONLESS, m, source_event_ids=(eid,), factor_value=_numeric_value(allocated))
        elif m == "Multiplicity":
            result = ClassificationResult(eid, Classification.DIMENSIONLESS, m, multiplicity=True, source_event_ids=(eid,), factor_value=_numeric_value(allocated))
        elif m == "True":
            result = ClassificationResult(eid, Classification.BOOLEAN_TRUE, m, source_event_ids=(eid,), factor_value=1.0)
        elif m == "False":
            result = ClassificationResult(eid, Classification.BOOLEAN_FALSE, m, source_event_ids=(eid,), factor_value=0.0)
        else:
            result = ClassificationResult(eid, Classification.INVALID, m, reason_if_invalid=f"Unsupported event model '{m}'.", source_event_ids=(eid,))
            errors.append(f"ERROR: Event '{eid}' has unsupported model '{m}' (unknown model). Supported models are ConstantRate, Fixed, Probability, Multiplicity, True, and False.")
        memo[eid] = result
        return result

    def classify_gate(gid: str) -> ClassificationResult:
        if gid in memo:
            return memo[gid]
        if gid in visiting:
            raise ValueError(f"Cycle detected involving gate '{gid}'.")
        visiting.add(gid)
        chs = children.get(gid, [])
        typ = gtypes.get(gid)
        if not chs:
            result = ClassificationResult(gid, Classification.INVALID, "Gate", reason_if_invalid="Gate has no children.", source_gate_ids=(gid,))
            errors.append(f"ERROR: Gate '{gid}' has no children; its output dimension cannot be determined.")
        elif typ not in ("AND", "OR"):
            result = ClassificationResult(gid, Classification.INVALID, "Gate", reason_if_invalid="Missing gate type.", source_gate_ids=(gid,))
            errors.append(f"ERROR: Gate '{gid}' has children but no recognized AND/OR type.")
        else:
            operands = []
            for child in chs:
                if child in erows:
                    operands.append(event_class(child))
                elif child in grows:
                    operands.append(classify_gate(child))
                else:
                    operands.append(ClassificationResult(child, Classification.INVALID, "Unknown child", reason_if_invalid="Child ID is absent from events and gates."))
            try:
                result = _validate_and(gid, operands) if typ == "AND" else _validate_or(gid, operands)
            except ValueError as exc:
                errors.append(str(exc))
                result = _gate_classification(gid, Classification.INVALID, operands, reason=str(exc))
        visiting.remove(gid)
        memo[gid] = result
        return result

    tree_node_ids = []
    for row in range(2, wt.max_row + 1):
        node_id = ""
        for _level, id_col, _type_col in tree_cols(wt):
            node_id = clean_id(wt.cell(row, id_col).value)
            if node_id:
                break
        if node_id:
            tree_node_ids.append(node_id)
    for node_id in dict.fromkeys(tree_node_ids):
        if node_id in erows:
            event_class(node_id)
        elif node_id in grows:
            classify_gate(node_id)
        else:
            errors.append(f"ERROR: Tree node '{node_id}' is not defined in the events or gates worksheet.")
    mcs = minimal_cut_sets(children, gtypes, we, erows, em)
    errors.extend(validate_cut_sets(
        mcs,
        lambda eid: event_class(eid) if eid in erows else ClassificationResult(eid, Classification.INVALID, "Unknown"),
        children,
        gtypes,
    ))
    if errors:
        raise ValueError("\n\n".join(errors) + "\n\nNo output files were generated.")
    return {"events": we, "gates": wg, "tree": wt, "event_headers": eh, "event_rows": erows,
            "gate_headers": gh, "gate_rows": grows, "children": children, "gate_types": gtypes,
            "classifications": memo, "cut_sets": mcs}


def update_table(ws, tname: str):
    """Safely resize an Excel structured table after inserted columns/rows.

    Excel is stricter than openpyxl: table ref, autoFilter ref, and the
    tableColumns collection must all describe exactly the same range.
    If the table ref is expanded to A:O while tableColumns still contains
    only 14 columns, Excel reports the workbook as needing repair and may
    fail to repair it.
    """
    if tname not in ws.tables:
        return

    tab = ws.tables[tname]
    minc, minr, _maxc, _maxr = range_boundaries(tab.ref)

    # Last data row: use the first column of the table, not ws.max_row,
    # because formulas/styles below the table may inflate ws.max_row.
    last = minr
    for r in range(ws.max_row, minr, -1):
        if ws.cell(r, minc).value not in (None, ""):
            last = r
            break

    # Last header column: extend to the last non-empty header in the table
    # header row. This covers columns inserted in the middle of a table.
    lastc = minc
    for c in range(ws.max_column, minc - 1, -1):
        if ws.cell(minr, c).value not in (None, ""):
            lastc = c
            break

    new_ref = f"{get_column_letter(minc)}{minr}:{get_column_letter(lastc)}{last}"
    tab.ref = new_ref

    # Keep autoFilter aligned with the table ref. A stale autoFilter ref is
    # another common cause of Excel repair messages.
    if getattr(tab, "autoFilter", None) is None:
        tab.autoFilter = AutoFilter(ref=new_ref)
    else:
        tab.autoFilter.ref = new_ref

    # Rebuild tableColumns to match the header row and new_ref exactly.
    # This is the critical fix for files that openpyxl can save but Excel
    # flags as corrupt/unrepairable.
    cols = []
    seen = set()
    for idx, c in enumerate(range(minc, lastc + 1), start=1):
        name = ws.cell(minr, c).value
        name = str(name).strip() if name not in (None, "") else f"Column{idx}"
        # Excel table column names must be unique.
        base = name
        n = 2
        while name in seen:
            name = f"{base}_{n}"
            n += 1
        seen.add(name)
        cols.append(TableColumn(id=idx, name=name))
    tab.tableColumns = cols


def minimal_cut_sets(children, gtypes, we, erows, em) -> List[Tuple[str, ...]]:
    """Minimal cut sets (MOCUS-style) of the tree root(s); True events are neutral, False events kill a set."""
    below = {c for chs in children.values() for c in chs}
    roots = [g for g in children if g not in below]
    memo: Dict[str, Optional[List[frozenset]]] = {}

    def cs(node: str):
        if node in memo:
            return memo[node]
        if node in erows:
            m = model(we.cell(erows[node], em).value)
            res = [frozenset()] if m == "True" else [] if m == "False" else [frozenset([node])]
        elif node not in children:
            res = [frozenset([node])]
        else:
            subs = [cs(c) for c in children[node]]
            if gtypes.get(node) == "AND":
                res = [frozenset()]
                for s in subs:
                    res = [a | b for a in res for b in s]
            else:
                res = [x for s in subs for x in s]
            res = list(dict.fromkeys(res))
        memo[node] = res
        return res

    allsets = list(dict.fromkeys(x for r in roots for x in cs(r)))
    allsets.sort(key=len)
    minimal: List[frozenset] = []
    for s in allsets:
        if not any(m <= s for m in minimal):
            minimal.append(s)
    order = {}
    for lst in children.values():
        for c in lst:
            order.setdefault(c, len(order))
    out = [tuple(sorted(s, key=lambda x: order.get(x, 10**9))) for s in minimal]
    out.sort(key=lambda t: (len(t), [order.get(x, 10**9) for x in t]))
    return out


def po_formula_text(typ: str, ops, prefix: str = "") -> str:
    ids = ", ".join(o["id"] for o in ops)
    if typ == "AND":
        if any(o["m"] == "Multiplicity" for o in ops):
            core = "qEQ = ∏qi × ∏mi, qi = probability events/gates, mi = Multiplicity events"
        else:
            core = "qEQ = ∏qi"
    else:
        core = "qEQ = MIN(1, Σqi)"
    return f"{prefix}{typ} dimensionless Markov result: {core}; no frequency; children: {ids}"


def id_labels(*sheets) -> Dict[str, str]:
    out: Dict[str, str] = {}
    for ws in sheets:
        hs = headers(ws)
        if "id" in hs and "label" in hs:
            for r in range(2, ws.max_row + 1):
                i, lab = clean_id(ws.cell(r, hs["id"]).value), ws.cell(r, hs["label"]).value
                if i and lab:
                    out[i] = str(lab).replace("\n", " ").strip()
    return out


def write_cut_sets_sheet(
    wb,
    mcs,
    formulas,
    labels: Optional[Dict[str, str]] = None,
    src=None,
    total_w_formula: str = "",
):
    """Write minimal cut sets sorted by frequency, with live Excel percentage formulas."""
    labels = labels or {}
    if "cut-sets" in wb.sheetnames:
        del wb["cut-sets"]
    ws = wb.create_sheet("cut-sets")
    ws.append(["order", "MCS", "w (frequency /h)", "w (%)"])

    # Only the events sheet keeps its cached values; other sheets were modified in memory.
    real = openpyxl.load_workbook(src, data_only=True) if src else None

    class _Empty:
        def cell(self, r, c):
            return type("C", (), {"value": None})()

    class _Cache:
        def __getitem__(self, name):
            return real[name] if real is not None and name == "events" else _Empty()

    memo: dict = {}

    def w_value(f):
        if not f:
            return math.inf
        def sub(m):
            r2, c2 = _coord_to_tuple((m.group(2) + m.group(3)).replace("$", ""))
            return str(_num(_eval_cell(wb, _Cache(), m.group(1), r2, c2, memo)) or 0)
        try:
            return _safe_eval(re.sub(r"'([^']+)'!\$?([A-Z]+)\$?(\d+)", sub, f[1:]))
        except Exception:
            return math.inf

    rows = []
    for ids in mcs:
        w = formulas(ids)
        rows.append((w_value(w), ids, w))
    rows.sort(key=lambda x: (x[0] == math.inf, -x[0] if x[0] != math.inf else 0))

    w_col = 3
    w_pct_col = 4
    for _v, ids, w in rows:
        text = "\n".join(f"{i} - {labels[i]}" if labels.get(i) else i for i in ids)
        ws.append([len(ids), text, w or None, None])
        r = ws.max_row
        if total_w_formula:
            ws.cell(r, w_pct_col).value = (
                f'=IFERROR(IF({total_w_formula}=0,"",{get_column_letter(w_col)}{r}/{total_w_formula}),"")'
            )
        for c in range(1, ws.max_column + 1):
            ws.cell(r, c).alignment = Alignment(wrap_text=(c == 2), vertical="top")
        for c in range(3, ws.max_column + 1):
            ws.cell(r, c).number_format = "0.000E+00"
        ws.cell(r, w_pct_col).number_format = "0.00%"
    ws.column_dimensions["A"].width = 8
    ws.column_dimensions["B"].width = 70
    ws.column_dimensions["C"].width = 20
    ws.column_dimensions["D"].width = 20
    ws.column_dimensions["D"].width = 14
    ws.freeze_panes = "A2"
    if ws.max_row >= 2:
        tab = Table(displayName="mcs_table", ref=f"A1:{get_column_letter(ws.max_column)}{ws.max_row}")
        tab.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
        ws.add_table(tab)


def build_markov_workbook(xlsx: str, out_xlsx: Optional[str] = None, tree_name: str = "tree") -> str:
    src = Path(xlsx).expanduser().resolve()
    dst = Path(out_xlsx).expanduser().resolve() if out_xlsx else src.with_name(src.stem + "_alloc" + src.suffix)

    wb = openpyxl.load_workbook(src, data_only=False)
    wb_values = openpyxl.load_workbook(src, data_only=True)
    validated = validate_model(wb, tree_name, wb_values)
    we, wg, wt = validated["events"], validated["gates"], validated["tree"]

    ensure_col(wg, "calculated frequency", after="safety target")
    ensure_col(wg, "calculated mean repair time", after="calculated frequency")
    ensure_col(wg, "differences", after="calculated mean repair time")
    ensure_col(wg, "Formula")
    ensure_col(wg, "calculated probability")

    eh, erows = rows_by_id(we)
    gh, grows = rows_by_id(wg)
    eh, gh = headers(we), headers(wg)

    for c in ("model_type", "allocated value", "mean_repair_time"):
        if c not in eh:
            raise ValueError(f"Missing events column: {c}")
    for c in ("formula", "safety target", "calculated frequency", "calculated mean repair time", "differences"):
        if c not in gh:
            raise ValueError(f"Missing gates column: {c}")

    children, gtypes = validated["children"], validated["gate_types"]
    erows, grows = _resolve_shadowed_ids(children, erows, grows)
    em, ea, et = eh["model_type"], eh["allocated value"], eh["mean_repair_time"]
    gf, gt, gc, gm, gd = gh["formula"], gh["safety target"], gh["calculated frequency"], gh["calculated mean repair time"], gh["differences"]
    gp = gh["calculated probability"]
    po = {
        gid for gid, result in validated["classifications"].items()
        if gid in grows and _is_dimensionless_result(result)
    }

    def propagate_safety_targets_top_down():
        """Top-down allocation through AND-only chains.

        If a parent AND gate has exactly one child gate, allocate the child gate
        safety target by DIVIDING the parent safety target by the product of ALL
        event child allocated values:

            child target = parent safety target / product(event allocated values)

        This fixes the previous incorrect behaviour where some event values were
        multiplied with the parent target.

        Example:
            =(gates!$F$2*(events!$M$2*events!$M$5*events!$M$6*events!$M$7))
        becomes:
            =(gates!$F$2/(events!$M$2*events!$M$5*events!$M$6*events!$M$7))

        Propagation stops at OR gates, unknown children, or more/less than one
        child gate.
        """
        visited: Set[str] = set()

        def walk(parent_gid: str):
            if parent_gid in visited:
                return
            visited.add(parent_gid)
            if gtypes.get(parent_gid) != "AND":
                return
            chs = children.get(parent_gid, [])
            gate_chs = [ch for ch in chs if ch in grows]
            event_chs = [ch for ch in chs if ch in erows]
            unknown_chs = [ch for ch in chs if ch not in grows and ch not in erows]
            if unknown_chs or len(gate_chs) != 1:
                return

            child_gid = gate_chs[0]
            parent_row = grows[parent_gid]
            child_row = grows[child_gid]

            # Correct rule: all event child values are denominator factors.
            # No event value is multiplied with the parent safety target.
            denominator: List[str] = []
            for eid in event_chs:
                er = erows[eid]
                denominator.append(ref("events", er, ea))

            parent_target_ref = ref("gates", parent_row, gt)
            den_expr = prod(denominator)
            target_expr = parent_target_ref if den_expr == "1" else f"({parent_target_ref}/{den_expr})"
            wg.cell(child_row, gt).value = "=" + target_expr
            wg.cell(child_row, gt).fill = YELLOW_FILL
            walk(child_gid)

        # Start from every gate that already has a target. This supports AND sub-branches
        # even when the top of the tree is OR or has multiple child gates.
        for gid in grows:
            if gid in children and wg.cell(grows[gid], gt).value not in (None, ""):
                walk(gid)

    propagate_safety_targets_top_down()

    visiting: Set[str] = set()
    done: Set[str] = set()
    gate_has_t: Set[str] = set()

    def evop(eid: str):
        r = erows[eid]
        m = model(we.cell(r, em).value)
        val = ref("events", r, ea)
        T = ref("events", r, et)
        if m == "ConstantRate":
            return {"id": eid, "kind": "rate", "l": val, "T": T, "m": m}
        if m == "Fixed":
            return {"id": eid, "kind": "rate", "l": val, "T": T, "m": m}
        if m == "Probability":
            return {"id": eid, "kind": "factor", "f": val, "m": m}
        if m == "Multiplicity":
            return {"id": eid, "kind": "factor", "f": val, "m": m}
        if m == "True":
            return {"id": eid, "kind": "factor", "f": "1", "m": m}
        if m == "False":
            return {"id": eid, "kind": "factor", "f": "0", "m": m}
        raise ValueError(f"Unsupported event model '{m}' for event '{eid}'.")

    def gop(gid: str):
        compute(gid)
        r = grows[gid]
        if gid in po:
            semantic = validated["classifications"][gid]
            constant = "0" if semantic.classification == Classification.BOOLEAN_FALSE else "1" if semantic.classification == Classification.BOOLEAN_TRUE else ref("gates", r, gp)
            return {"id": gid, "kind": "factor", "f": constant, "m": "Gate"}
        semantic = validated["classifications"][gid]
        has_t = (
            semantic.classification == Classification.FREQUENCY
            and semantic.equivalent_restoration_time_available
            and gid in gate_has_t
        )
        return {"id": gid, "kind": "rate", "l": ref("gates", r, gc), "T": ref("gates", r, gm) if has_t else "", "m": "Gate"}

    def and_formula(ops):
        rates = [o for o in ops if o["kind"] == "rate"]
        factors = [o for o in ops if o["kind"] == "factor"]
        if any(not o["T"] for o in rates):
            raise ValueError("Markov AND calculation received a frequency operand without validated MTTR.")
        fexpr = prod([o["f"] for o in factors])
        texpr = ""
        if not rates:
            tpart = "1"
        elif len(rates) == 1:
            tpart = rates[0]["l"]
            texpr = rates[0]["T"]
        else:
            inv = [f"(1/{o['T']})" for o in rates]
            tpart = prod([prod([f"({o['l']}*{o['T']})" for o in rates]), plus(inv)])
            texpr = f"(1/{plus(inv)})"
        lexpr = prod([fexpr, tpart])
        if not rates:
            text = "AND Markov: λEQ = factor-only product"
        elif len(rates) == 1:
            text = "AND Markov: λEQ = " + " × ".join([o["id"] for o in factors] + [rates[0]["id"]])
        else:
            text = "AND Markov: λEQ = " + "".join(o["id"] + " × " for o in factors)
            text += "∏(wi×Ti) × Σ(1/Ti), frequency children: " + ", ".join(o["id"] for o in rates)
            text += "; TEQ = 1 / Σ(1/Ti)"
        return "=" + lexpr, (texpr if texpr.startswith("=") else "=" + texpr if texpr else ""), text

    def or_formula(ops):
        rates = [o for o in ops if o["kind"] == "rate"]
        factors = [o for o in ops if o["kind"] == "factor"]
        trates = [o for o in rates if o["T"]]
        lexpr = plus([o["l"] for o in rates] + [o["f"] for o in factors])
        texpr = ""
        if trates:
            numerator = plus([f"({o['l']}*{o['T']})" for o in trates])
            denominator = plus([o["l"] for o in trates])
            texpr = f'=IFERROR(IF({denominator}=0,"",{numerator}/{denominator}),"")'
        text = "OR: λEQ = Σλi over children: " + ", ".join(o["id"] for o in ops)
        if trates:
            text += "; TEQ = Σ(λi×Ti) / Σλi (children with sdt only)"
        return "=" + lexpr, (texpr if texpr.startswith("=") else "=" + texpr if texpr else ""), text

    def compute(gid: str):
        if gid in done:
            return
        if gid in visiting:
            raise ValueError(f"Cycle detected involving gate {gid}")
        visiting.add(gid)
        chs = children.get(gid, [])
        r = grows[gid]
        if chs:
            typ = gtypes.get(gid)
            if typ not in ("AND", "OR"):
                raise ValueError(f"Gate {gid} has children but no AND/OR type")
            ops = []
            for ch in chs:
                if ch in erows:
                    ops.append(evop(ch))
                elif ch in grows:
                    ops.append(gop(ch))
                else:
                    raise ValueError(f"Child {ch} under {gid} not found in events/gates")
            if gid in po:
                semantic = validated["classifications"][gid]
                if semantic.classification == Classification.BOOLEAN_FALSE:
                    qe = "0"
                elif semantic.classification == Classification.BOOLEAN_TRUE:
                    qe = "1"
                else:
                    fs = [o["f"] for o in ops]
                    qe = prod(fs) if typ == "AND" else plus(fs)
                wg.cell(r, gf).value = po_formula_text(typ, ops)
                wg.cell(r, gp).value = f"=MIN(1,{qe})" if typ == "OR" else f"={qe}"
                wg.cell(r, gc).value = None
                wg.cell(r, gm).value = None
                res = gp
            else:
                lf, tf, txt = and_formula(ops) if typ == "AND" else or_formula(ops)
                wg.cell(r, gf).value = txt
                wg.cell(r, gc).value = lf
                wg.cell(r, gm).value = tf or None
                if tf:
                    gate_has_t.add(gid)
                res = gc
            wg.cell(r, gd).value = f'=IF({ref("gates", r, gt, False)}="","",{ref("gates", r, gt, False)}-{ref("gates", r, res, False)})'
        visiting.remove(gid)
        done.add(gid)

    for gid in list(grows):
        if gid in children:
            compute(gid)

    dr = f"{get_column_letter(gd)}2:{get_column_letter(gd)}{wg.max_row}"
    wg.conditional_formatting.add(dr, CellIsRule(operator="greaterThanOrEqual", formula=["0"], fill=GREEN_FILL))
    wg.conditional_formatting.add(dr, CellIsRule(operator="lessThan", formula=["0"], fill=RED_FILL))
    for gid in children:
        if gid in grows:
            r = grows[gid]
            for c in ((gf, gp) if gid in po else (gf, gc, gm)):
                wg.cell(r, c).fill = YELLOW_FILL

    def markov_cut_w(ops):
        # No frequency for a cut set without any rate event.
        if all(o["kind"] == "factor" for o in ops):
            return ""
        return and_formula(ops)[0]

    def markov_cut_formulas(ids):
        ops = [evop(i) if i in erows else gop(i) for i in ids]
        w_formula = markov_cut_w(ops)
        return w_formula

    roots = [gid for gid in children if gid not in {ch for chs in children.values() for ch in chs}]
    total_w_formula = ""
    if roots and all(gid not in po for gid in roots):
        total_w_formula = "SUM(" + ",".join(ref("gates", grows[gid], gc) for gid in roots) + ")"

    write_cut_sets_sheet(
        wb,
        validated["cut_sets"],
        markov_cut_formulas,
        labels=id_labels(we, wg),
        src=src,
        total_w_formula=total_w_formula,
    )

    update_table(we, "tbl_events")
    update_table(wg, "tbl_gates")
    try:
        wb.calculation.fullCalcOnLoad = True
        wb.calculation.forceFullCalc = True
    except Exception:
        pass
    wb.save(dst)
    openpyxl.load_workbook(dst, data_only=False).close()
    wb_values.close()
    wb.close()
    return str(dst)

# --- Native SVG FTA renderer v7 (no Graphviz) -------------------------------
# Fixes: display evaluated values only (never formulas), same width for gates and
# AND/OR operators, same height for AND/OR operators, larger fonts.
import os, html as _html, shutil as _shutil, ast as _ast, operator as _operator
from urllib.parse import quote as _url_quote
from openpyxl.utils.cell import coordinate_to_tuple as _coord_to_tuple

_FILL = '#ffffdd'
_STROKE = '#000000'
_FONT = 'Courier New, Courier, monospace'
_GATE_W = 245
_TITLE_H = 76
_ID_H = 26
# Compact gate symbol and value box, not a stretched gate-wide arc.
_OP_W = _GATE_W
_OP_H = 185
_EVENT_VALUE_H = 84
_LEVEL_GAP = 128
_NODE_GAP = 46

_BIN = {
    _ast.Add: _operator.add,
    _ast.Sub: _operator.sub,
    _ast.Mult: _operator.mul,
    _ast.Div: _operator.truediv,
    _ast.Pow: _operator.pow,
    _ast.BitXor: _operator.pow,
}
_UN = {_ast.UAdd:lambda x:x, _ast.USub:lambda x:-x}

def _num(v):
    if v is None or v == '': return None
    if isinstance(v, bool): return float(v)
    if isinstance(v, (int, float)): return float(v)
    s = str(v).strip()
    if not s or s.startswith('='): return None
    try: return float(s.replace(',', '.'))
    except Exception: return None

def _fmt(v, unit=''):
    n = _num(v)
    if n is None:
        return ''   # IMPORTANT: never display formulas or non-evaluated strings as values
    txt = f'{n:.3E}' if abs(n) != 0 and (abs(n) < 1e-3 or abs(n) >= 1e4) else f'{n:.3g}'
    return txt + unit

def _wrap(txt, width=30, max_lines=4):
    txt = '' if txt is None else str(txt).replace('\n',' ').replace('\r',' ').strip()
    if not txt: return []
    words, lines, cur = txt.split(), [], ''
    for w in words:
        if len(cur) + len(w) + (1 if cur else 0) <= width:
            cur = (cur + ' ' + w).strip()
        else:
            if cur: lines.append(cur)
            cur = w
        if len(lines) >= max_lines: break
    if cur and len(lines) < max_lines: lines.append(cur)
    return lines[:max_lines]

def _safe_eval(expr):
    def ev(n):
        if isinstance(n, _ast.Expression): return ev(n.body)
        if isinstance(n, _ast.Constant) and isinstance(n.value, (int, float)): return float(n.value)
        if hasattr(_ast, 'Num') and isinstance(n, _ast.Num): return float(n.n)
        if isinstance(n, _ast.BinOp) and type(n.op) in _BIN: return _BIN[type(n.op)](ev(n.left), ev(n.right))
        if isinstance(n, _ast.UnaryOp) and type(n.op) in _UN: return _UN[type(n.op)](ev(n.operand))
        if isinstance(n, _ast.Call) and isinstance(n.func, _ast.Name):
            name = n.func.id.upper()
            args = [ev(a) for a in n.args]
            if name == 'MIN': return min(args)
            if name == 'MAX': return max(args)
            if name == 'SUM': return sum(args)
            if name == 'PRODUCT':
                out = 1.0
                for a in args: out *= a
                return out
            if name == 'EXP' and len(args) == 1: return math.exp(args[0])
            if name == 'ABS' and len(args) == 1: return abs(args[0])
            if name == 'POWER' and len(args) == 2: return args[0] ** args[1]
            if name == 'SQRT' and len(args) == 1: return math.sqrt(args[0])
            if name == 'ROUND' and len(args) == 2: return round(args[0], int(args[1]))
        raise ValueError(type(n).__name__)
    # Excel '^' binds tighter than '*' (Python's '^' is XOR), so map it to '**'.
    return ev(_ast.parse(expr.replace('^', '**'), mode='eval'))

def _defined_name_value(wbf, wbv, name, memo=None):
    """Return the scalar value of an Excel defined name, if it resolves to a cell/range.

    Supports workbook-level and sheet-scoped names where openpyxl exposes the
    destination as (sheet_name, cell_or_range). If the name points to a range,
    the top-left cell is used, which is the expected behaviour for scalar
    named ranges such as sdt -> specificData!$C$7.
    """
    if not name:
        return None
    candidates = {name, name.strip(), name.strip().lower(), name.strip().upper()}
    for cand in candidates:
        try:
            dn = wbf.defined_names.get(cand)
        except Exception:
            dn = None
        if dn is None:
            continue
        try:
            destinations = list(dn.destinations)
        except Exception:
            destinations = []
        for sh, ref_text in destinations:
            sh = str(sh).strip("'")
            if sh not in wbf.sheetnames:
                continue
            # If the defined name is a range, take the first/top-left cell.
            first_ref = str(ref_text).split(':', 1)[0].replace('$', '')
            try:
                r2, c2 = _coord_to_tuple(first_ref)
            except Exception:
                continue
            return _eval_cell(wbf, wbv, sh, r2, c2, memo)
    return None


def _replace_defined_names_in_expr(wbf, wbv, expr, memo=None):
    """Replace scalar Excel defined names by their numeric values in an expression.

    This is intentionally called after worksheet/cell references and structured
    references have already been expanded, so it does not interfere with sheet
    names before '!'. It also avoids replacing known function names.
    """
    if not isinstance(expr, str) or not expr:
        return expr
    function_names = {
        'IF', 'IFERROR', 'VALUE', 'SUBSTITUTE', 'SUM', 'PRODUCT', 'MIN', 'MAX',
        'AND', 'OR', 'NOT', 'TRUE', 'FALSE', 'ABS', 'ROUND', 'POWER', 'SQRT', 'EXP'
    }

    def repl(m):
        token = m.group(0)
        if token.upper() in function_names:
            return token
        # Do not replace tokens that are part of sheet references like Sheet1!A1.
        end = m.end()
        if end < len(expr) and expr[end:end+1] == '!':
            return token
        val = _defined_name_value(wbf, wbv, token, memo)
        n = _num(val)
        if n is None:
            return token
        return str(n)

    return re.sub(r"\b[A-Za-z_][A-Za-z0-9_.]*\b", repl, expr)


def _eval_cell(wbf, wbv, sheet, row, col, memo=None):
    if col is None: return None
    if memo is None: memo = {}
    key = (sheet, row, col)
    if key in memo: return memo[key]
    cached = wbv[sheet].cell(row, col).value
    if hasattr(cached, 'text'):
        cached = None
    if cached not in (None, ''):
        memo[key] = cached; return cached
    ws = wbf[sheet]
    raw = ws.cell(row, col).value
    if hasattr(raw, 'text'):
        raw = raw.text
    if raw is None or raw == '' or not (isinstance(raw, str) and raw.startswith('=')):
        memo[key] = raw; return raw
    expr = raw[1:]

    # Handle the template MTTR formula before replacing structured references.
    # Otherwise VALUE/SUBSTITUTE(...) would remain in the expression and fail.
    if expr.upper().startswith('IFERROR(') and 'detection_time' in expr.lower() and 'negation_time' in expr.lower():
        hs = headers(ws)
        det = _eval_cell(wbf, wbv, sheet, row, hs.get('detection_time', col), memo)
        neg = _eval_cell(wbf, wbv, sheet, row, hs.get('negation_time', col), memo)
        memo[key] = (_num(det) or 0.0) + (_num(neg) or 0.0)
        return memo[key]

    def repl_struct(m):
        c = headers(ws).get(m.group(1).strip().lower())
        val = _eval_cell(wbf, wbv, sheet, row, c, memo) if c else 0
        return str(_num(val) or 0)
    expr = re.sub(r"tbl_events\[\[#This Row\],\[([^\]]+)\]\]", repl_struct, expr, flags=re.I)

    def repl_quoted(m):
        sh = m.group(1); coord = (m.group(2)+m.group(3)).replace('$','')
        if sh not in wbf.sheetnames: return '0'
        r2, c2 = _coord_to_tuple(coord)
        return str(_num(_eval_cell(wbf, wbv, sh, r2, c2, memo)) or 0)
    expr = re.sub(r"'([^']+)'!\$?([A-Z]+)\$?(\d+)", repl_quoted, expr)

    def repl_unquoted(m):
        sh = m.group(1); coord = (m.group(2)+m.group(3)).replace('$','')
        if sh not in wbf.sheetnames: return m.group(0)
        r2, c2 = _coord_to_tuple(coord)
        return str(_num(_eval_cell(wbf, wbv, sh, r2, c2, memo)) or 0)
    expr = re.sub(r"([A-Za-z_][A-Za-z0-9_]*)!\$?([A-Z]+)\$?(\d+)", repl_unquoted, expr)

    def repl_local(m):
        r2, c2 = _coord_to_tuple(m.group(1).replace('$',''))
        return str(_num(_eval_cell(wbf, wbv, sheet, r2, c2, memo)) or 0)
    expr = re.sub(r"(?<![A-Za-z0-9_!])\$?([A-Z]+\$?\d+)", repl_local, expr)

    # Resolve scalar workbook/sheet named ranges wherever they appear, e.g.
    # =sdt or formulas depending on a cell containing =sdt.
    expr = _replace_defined_names_in_expr(wbf, wbv, expr, memo)

    try: val = _safe_eval(expr)
    except Exception: val = None  # critical: do not display raw formula
    memo[key] = val
    return val

def _truthy(v):
    if isinstance(v, bool): return v
    return False if v is None else str(v).strip().lower() in ('true','yes','y','1','x')

def _diagram_data(xlsx, tree_name="tree"):
    wbf = openpyxl.load_workbook(xlsx, data_only=False)
    wbv = openpyxl.load_workbook(xlsx, data_only=True)
    validated = validate_model(wbf, tree_name, wbv)
    we, wg, wt = wbf['events'], wbf['gates'], tree_sheet(wbf, tree_name)
    eh, erows = rows_by_id(we); gh, grows = rows_by_id(wg)
    eh, gh = headers(we), headers(wg)
    children, gtypes = parse_tree(wt, set(erows), set(grows))
    erows, grows = _resolve_shadowed_ids(children, erows, grows)
    memo, events, gates = {}, {}, {}
    for eid, r in erows.items():
        mt = model(we.cell(r, eh.get('model_type')).value) if eh.get('model_type') else 'Unknown'
        events[eid] = {
            'label': we.cell(r, eh.get('label')).value if eh.get('label') else eid,
            'model': mt,
            'alloc': _eval_cell(wbf, wbv, 'events', r, eh.get('allocated value'), memo),
            'mrt': _eval_cell(wbf, wbv, 'events', r, eh.get('mean_repair_time'), memo),
        }
    page_col = gh.get('is_paged') or gh.get('is_page')
    for gid, r in grows.items():
        gates[gid] = {
            'label': wg.cell(r, gh.get('label')).value if gh.get('label') else gid,
            'w': _eval_cell(wbf, wbv, 'gates', r, gh.get('calculated frequency'), memo),
            'sdt': _eval_cell(wbf, wbv, 'gates', r, gh.get('calculated mean repair time'), memo),
            'q': _eval_cell(wbf, wbv, 'gates', r, gh.get('calculated probability'), memo) if gh.get('calculated probability') else None,
            'is_page': _truthy(wg.cell(r, page_col).value) if page_col else False,
        }
    # Fallback/recalculation for diagram values.
    # The SVG shall show values, never Excel formulas. If Excel has no cached
    # result, compute display values bottom-up from child events/gates.
    # This specifically covers AND gates whose children are events: w is taken
    # from events[Allocated value] and sdt from events[mean_repair_time].
    computed = {}

    po = {
        gid for gid, result in validated["classifications"].items()
        if gid in grows and _is_dimensionless_result(result)
    }

    def as_num(v):
        return _num(v)

    def event_operand(eid):
        e = events[eid]
        mt = e.get('model')
        if mt == 'ConstantRate':
            return {'kind': 'rate', 'w': as_num(e.get('alloc')), 'sdt': as_num(e.get('mrt'))}
        if mt == 'Fixed':
            return {'kind': 'rate', 'w': as_num(e.get('alloc')), 'sdt': as_num(e.get('mrt'))}
        if mt == 'Probability':
            return {'kind': 'factor', 'factor': as_num(e.get('alloc'))}
        if mt == 'Multiplicity':
            return {'kind': 'factor', 'factor': as_num(e.get('alloc'))}
        if mt == 'True':
            return {'kind': 'factor', 'factor': 1.0}
        if mt == 'False':
            return {'kind': 'factor', 'factor': 0.0}
        raise ValueError(f"Unsupported event model '{mt}' for event '{eid}'.")

    def gate_operand(gid):
        if gid in po:
            return {'kind': 'factor', 'factor': as_num(gates[gid].get('q'))}
        w, sdt = compute_gate_value(gid)
        return {'kind': 'rate', 'w': w, 'sdt': sdt}

    def compute_gate_value(gid):
        if gid in computed:
            return computed[gid]
        semantic = validated["classifications"].get(gid)
        if semantic is None or semantic.dimension != "FREQUENCY":
            computed[gid] = (None, None)
            return computed[gid]

        # Use the same recursive classification/calculation result as workbook
        # validation. Re-evaluating nested formulas here can lose a valid MTTR
        # when Excel has not populated cached formula values.
        w_val = semantic.frequency_value
        sdt_val = semantic.mttr_value if semantic.equivalent_restoration_time_available else None

        # Formula caches may be stale because openpyxl writes formulas without
        # recalculating their cached results. Use the same validated semantic
        # calculation used to authorize workbook generation, not cached gate
        # numbers that may describe an older formula/input state.
        if semantic.dimension == "DIMENSIONLESS":
            gates[gid]['q'] = semantic.factor_value
        else:
            gates[gid]['w'] = w_val
            gates[gid]['sdt'] = sdt_val
        computed[gid] = (w_val, sdt_val)
        return computed[gid]

    for gid in grows:
        if gid in children:
            w_val, sdt_val = compute_gate_value(gid)
            gates[gid]['w'] = w_val
            gates[gid]['sdt'] = sdt_val

    all_gate_children = {ch for chs in children.values() for ch in chs if ch in grows}
    roots = [gid for gid in grows if gid in children and gid not in all_gate_children] or ([next(iter(grows))] if grows else [])
    wbf.close(); wbv.close()
    return children, gtypes, erows, grows, events, gates, roots


class FtaSvg:
    def __init__(self, data, page_files, page_hrefs=None):
        self.children, self.gtypes, self.erows, self.grows, self.events, self.gates, self.roots = data
        self.page_files = page_files
        self.page_hrefs = page_hrefs or page_files
        self.pos = {}
        self.svg = []

    def width_of(self, node, root):
        if node in self.grows:
            if self.gates.get(node,{}).get('is_page') and node != root: return _GATE_W + 30
            kids = self.children.get(node, [])
            if not kids: return _GATE_W + 30
            return max(_GATE_W + 30, sum(self.width_of(k, root) for k in kids) + _NODE_GAP*(len(kids)-1))
        return _GATE_W + 30

    def _child_path(self, parent_path, idx, child_id):
        return parent_path + ((idx, child_id),)

    def layout_gate(self, gid, x0, width, y, root, path=None):
        if path is None:
            path = ((0, gid),)
        cx = x0 + width/2
        self.pos[('gate', path)] = (cx-_GATE_W/2, y, _GATE_W, _TITLE_H+_ID_H+8)
        if gid in self.children:
            self.pos[('op', path)] = (cx-_OP_W/2, y+_TITLE_H+_ID_H+26, _OP_W, _OP_H)
            kids = self.children.get(gid, [])
            widths = [self.width_of(k, root) for k in kids]
            total = sum(widths) + _NODE_GAP*max(0,len(widths)-1)
            cur = cx - total/2
            child_y = y + _TITLE_H + _ID_H + 26 + _OP_H + _LEVEL_GAP
            for i,(k,w) in enumerate(zip(kids,widths)):
                child_path = self._child_path(path, i, k)
                if k in self.grows and not (self.gates.get(k,{}).get('is_page') and k != root):
                    self.layout_gate(k, cur, w, child_y, root, child_path)
                else:
                    self.pos[('leaf', child_path)] = (cur+w/2-_GATE_W/2, child_y, _GATE_W, _TITLE_H+_ID_H+_EVENT_VALUE_H+30)
                cur += w + _NODE_GAP

    def render(self, root, filepath):
        self.pos = {}
        total = self.width_of(root, root)
        root_path = ((0, root),)
        self.layout_gate(root, 40, total, 40, root, root_path)
        maxx = max(x+w for x,y,w,h in self.pos.values())+60; maxy = max(y+h for x,y,w,h in self.pos.values())+80
        self.svg = [f'<svg xmlns="http://www.w3.org/2000/svg" width="{maxx:.0f}" height="{maxy:.0f}" viewBox="0 0 {maxx:.0f} {maxy:.0f}">',
                    f'<style>text{{font-family:{_FONT};font-size:14px}} .small{{font-size:11px}} .val{{font-size:13px;font-weight:bold}}</style>']
        self.draw_gate(root, root, root_path)
        self.svg.append('</svg>')
        Path(filepath).write_text('\n'.join(self.svg), encoding='utf-8')

    def esc(self,s): return _html.escape(str(s))
    def rect(self,x,y,w,h): self.svg.append(f'<rect x="{x:.1f}" y="{y:.1f}" width="{w:.1f}" height="{h:.1f}" fill="{_FILL}" stroke="{_STROKE}" stroke-width="1.5"/>')
    def line(self,x1,y1,x2,y2): self.svg.append(f'<line x1="{x1:.1f}" y1="{y1:.1f}" x2="{x2:.1f}" y2="{y2:.1f}" stroke="{_STROKE}" stroke-width="1.4"/>')
    def texts(self, lines, cx, y, cls=''):
        c = f' class="{cls}"' if cls else ''
        for i,l in enumerate(lines): self.svg.append(f'<text{c} x="{cx:.1f}" y="{y+i*16:.1f}" text-anchor="middle">{self.esc(l)}</text>')
    def _markov_lines_for_gate(self,gid):
        g=self.gates.get(gid,{})
        lines=[]
        w=_fmt(g.get('w'),'/h'); s=_fmt(g.get('sdt'),'h')
        if w: lines.append('w = '+w)
        if s: lines.append('sdt = '+s)
        if not lines:
            q=_fmt(g.get('q'))
            if q: lines.append('q = '+q)
        return lines
    def op_lines(self,gid):
        return self._markov_lines_for_gate(gid) or [self.gtypes.get(gid,'GATE')]
    def transfer_lines(self,gid):
        lines=[gid]
        return lines + self._markov_lines_for_gate(gid)
    def transfer_value_lines(self,gid):
        return self._markov_lines_for_gate(gid)
    def event_lines(self,eid):
        e=self.events.get(eid,{}); mt=e.get('model','Unknown')
        if mt in ('ConstantRate','Fixed'):
            out=[]
            w=_fmt(e.get('alloc'),'/h'); s=_fmt(e.get('mrt'),'h')
            if w: out.append('w = '+w)
            if s: out.append('sdt = '+s)
            return out or ['w = ?']
        if mt=='Probability': return ['q = '+_fmt(e.get('alloc'))]
        if mt=='Multiplicity': return ['m = '+_fmt(e.get('alloc'))]
        if mt=='True': return ['q = 1']
        if mt=='False': return ['q = 0']
        return [mt]
    def _value_box(self,x,y,w,h,lines):
        self.rect(x,y,w,h)
        self.texts(lines, x+w/2, y+17, 'val')
    def _op_value_box_geometry(self,x,y,w,h):
        box_h = 42
        box_w = _GATE_W
        box_x = x + w/2 - box_w/2
        box_y = y + h/2 - box_h/2
        return box_x, box_y, box_w, box_h
    def and_shape(self,x,y,w,h,lines):
        box_x, box_y, box_w, box_h = self._op_value_box_geometry(x,y,w,h)
        cx = x + w/2
        top = y + 8
        bottom = y + h - 8
        r = min(w*0.50, (bottom-top)*0.55)
        sx = cx - r
        d = (f'M {sx:.1f} {top+r:.1f} ' f'A {r:.1f} {r:.1f} 0 0 1 {sx+2*r:.1f} {top+r:.1f} ' f'L {sx+2*r:.1f} {bottom:.1f} ' f'L {sx:.1f} {bottom:.1f} Z')
        self.svg.append(f'<path d="{d}" fill="{_FILL}" stroke="{_STROKE}" stroke-width="1.5"/>')
        self._value_box(box_x, box_y, box_w, box_h, lines)
    def or_shape(self,x,y,w,h,lines):
        box_x, box_y, box_w, box_h = self._op_value_box_geometry(x,y,w,h)
        sx = x + 8
        sw = w - 16
        top = y + 6
        bottom = y + h - 6
        d = (f'M {sx:.1f} {bottom:.1f} ' f'C {sx+sw*.14:.1f} {top:.1f}, {sx+sw*.86:.1f} {top:.1f}, {sx+sw:.1f} {bottom:.1f} ' f'C {sx+sw*.68:.1f} {y+h*.61:.1f}, {sx+sw*.32:.1f} {y+h*.61:.1f}, {sx:.1f} {bottom:.1f} Z')
        self.svg.append(f'<path d="{d}" fill="{_FILL}" stroke="{_STROKE}" stroke-width="1.5"/>')
        self._value_box(box_x, box_y, box_w, box_h, lines)
    def draw_gate(self,gid,root,path=None):
        if path is None:
            path = ((0, gid),)
        x,y,w,h=self.pos[('gate',path)]; self.rect(x,y,w,_TITLE_H); self.texts(_wrap(self.gates.get(gid,{}).get('label',gid),30,4),x+w/2,y+24)
        self.rect(x,y+_TITLE_H+7,w,_ID_H); self.texts([gid],x+w/2,y+_TITLE_H+25,'small'); self.line(x+w/2,y+_TITLE_H,x+w/2,y+_TITLE_H+7)
        if gid not in self.children: return
        ox,oy,ow,oh=self.pos[('op',path)]
        is_or = self.gtypes.get(gid)=='OR'
        draw_h = oh*1.5 if is_or else oh
        op_y = oy - 42 if is_or else oy
        self.line(x+w/2,y+_TITLE_H+7+_ID_H,x+w/2,op_y+draw_h)
        (self.and_shape if self.gtypes.get(gid)=='AND' else self.or_shape)(ox,op_y,ow,draw_h,self.op_lines(gid))
        tops=[]
        for i,ch in enumerate(self.children.get(gid,[])):
            child_path = self._child_path(path, i, ch)
            if ch in self.grows and not (self.gates.get(ch,{}).get('is_page') and ch!=root):
                self.draw_gate(ch,root,child_path); cx,cy,cw,chh=self.pos[('gate',child_path)]; tops.append((cx+cw/2,cy))
            else:
                self.draw_leaf(ch,root,child_path); lx,ly,lw,lh=self.pos[('leaf',child_path)]; tops.append((lx+lw/2,ly))
        if tops:
            op_bottom = op_y + draw_h
            bus=min(t[1] for t in tops)-28; self.line(ox+ow/2,op_bottom,ox+ow/2,bus); self.line(min(t[0] for t in tops),bus,max(t[0] for t in tops),bus)
            for tx,ty in tops: self.line(tx,bus,tx,ty)
    def draw_leaf(self,nid,root,path):
        x,y,w,h=self.pos[('leaf',path)]
        if nid in self.grows:
            href=self.page_hrefs.get(nid,'')
            tri_h = _OP_H
            pts=f'{x+w/2:.1f},{y:.1f} {x+w*.92:.1f},{y+tri_h:.1f} {x+w*.08:.1f},{y+tri_h:.1f}'
            if href: self.svg.append(f'<a href="{self.esc(href)}" target="_top">')
            self.svg.append(f'<polygon points="{pts}" fill="{_FILL}" stroke="{_STROKE}" stroke-width="1.5"/>')
            box_w = _GATE_W
            id_h = _ID_H
            val_h = 42
            gap = 16
            group_h = id_h + gap + val_h
            box_x = x + w/2 - box_w/2
            id_y = y + tri_h/2 - group_h/2
            val_y = id_y + id_h + gap
            self.rect(box_x, id_y, box_w, id_h)
            self.texts([nid], box_x + box_w/2, id_y + 18, 'small')
            self._value_box(box_x, val_y, box_w, val_h, self.transfer_value_lines(nid))
            if href: self.svg.append('</a>')
            return
        e=self.events.get(nid,{})
        self.rect(x,y,w,_TITLE_H); self.texts(_wrap(e.get('label',nid),30,4),x+w/2,y+24)
        self.rect(x,y+_TITLE_H+7,w,_ID_H); self.texts([nid],x+w/2,y+_TITLE_H+25,'small'); self.line(x+w/2,y+_TITLE_H,x+w/2,y+_TITLE_H+7)
        cx=x+w/2; cy=y+_TITLE_H+_ID_H+_EVENT_VALUE_H/2+26; r=_EVENT_VALUE_H/2
        self.svg.append(f'<circle cx="{cx:.1f}" cy="{cy:.1f}" r="{r:.1f}" fill="{_FILL}" stroke="{_STROKE}" stroke-width="1.5"/>')
        box_w = _GATE_W
        box_h = 42
        box_x = cx - box_w/2
        box_y = cy - box_h/2
        self._value_box(box_x, box_y, box_w, box_h, self.event_lines(nid))
        self.line(cx,y+_TITLE_H+7+_ID_H,cx,cy-r)

def build_diagrams(xlsx, diag_prefix=None, output_dir=None, tree_name="tree"):
    src=Path(xlsx).expanduser().resolve()
    validation_wb = openpyxl.load_workbook(src, data_only=False)
    validation_values = openpyxl.load_workbook(src, data_only=True)
    try:
        validate_model(validation_wb, tree_name, validation_values)
    finally:
        validation_wb.close()
        validation_values.close()
    out_dir=Path(output_dir).expanduser().resolve() if output_dir else Path(src.stem).resolve()
    out_dir.mkdir(parents=True,exist_ok=True)
    dst=out_dir/src.name
    if src.resolve()!=dst.resolve(): _shutil.copy2(src,dst)
    data=_diagram_data(str(src), tree_name=tree_name); children,gtypes,erows,grows,events,gates,roots=data[:7]
    pages=[]
    page_parents={}

    def collect_pages(gid, parent_page=None, is_root=False):
        is_page = is_root or (gid in grows and gid in children and gates.get(gid,{}).get('is_page'))
        current_page = gid if is_page else parent_page
        if is_page:
            if gid not in pages:
                pages.append(gid)
                page_parents[gid] = parent_page
        for child in children.get(gid, []):
            if child in grows:
                collect_pages(child, current_page)

    for gid in roots:
        collect_pages(gid, is_root=True)
    # Keep disconnected paged gates visible, while retaining workbook order
    # for this fallback since no parent relationship can be inferred.
    for gid in grows:
        if gates.get(gid,{}).get('is_page') and gid in children and gid not in pages:
            collect_pages(gid)
    prefix=diag_prefix or src.stem
    page_files={gid:f"{prefix}_fta_{'main' if i==0 else gid}.svg" for i,gid in enumerate(pages)}
    html_file=out_dir/f'{prefix}_fta.html'
    page_anchors={gid:f"fta-page-{_url_quote(gid, safe='')}" for gid in pages}
    page_hrefs={gid:f"{html_file.name}#{page_anchors[gid]}" for gid in pages}
    r=FtaSvg(data,page_files,page_hrefs)
    for gid in pages: r.render(gid,out_dir/page_files[gid])
    def page_links(parent=None):
        items=[]
        for gid in pages:
            if page_parents.get(gid) != parent:
                continue
            nested=page_links(gid)
            items.append(f'<li><a href="#{_html.escape(page_anchors[gid], quote=True)}">{_html.escape(gid)}</a>{nested}</li>')
        return '<ul>'+''.join(items)+'</ul>' if items else ''

    links=page_links()
    sections=''.join(f'<section id="{_html.escape(page_anchors[g], quote=True)}"><h2><a href="{_html.escape(page_files[g], quote=True)}" target="_blank" rel="noopener">{_html.escape(g)}</a></h2><object type="image/svg+xml" data="{_html.escape(page_files[g], quote=True)}" style="width:100%;min-height:850px;border:1px solid #ddd"></object></section>' for g in pages)
    html_file.write_text(f"<!doctype html><html><head><meta charset='utf-8'><title>FTA diagrams</title></head><body><h1>FTA diagrams</h1><p>Workbook: <code>{_html.escape(src.name)}</code></p>{links}{sections}</body></html>",encoding='utf-8')
    return str(html_file.resolve())
# --- End native SVG FTA renderer v7 -----------------------------------------

def main():
    ap = argparse.ArgumentParser(
        description=(
            "Allocative FTA Excel updater. By default the allocative model is Markov. "
            "Use --diag to generate Markov FTA diagrams."
        )
    )
    ap.add_argument("excel")

    # Backward-compatible / explicit model options.
    # --alloc is kept for older command lines, but allocative mode is now the default.
    ap.add_argument("--alloc", action="store_true", help="Backward-compatible no-op: allocative mode is now the default.")
    ap.add_argument("--markov", action="store_true", help="Explicitly select Markov allocative formulas.")

    # Output / diagram options.
    ap.add_argument("--diag", action="store_true", help="Generate FTA diagrams in addition to the Excel workbook.")
    ap.add_argument("--tree-name", default=None, help="Worksheet containing the FTA tree; defaults to 'tree'.")
    ap.add_argument("--alloc-out", default=None, help="Output path for the Markov workbook. Kept for backward compatibility.")
    ap.add_argument("--markov-out", default=None, help="Alias for --alloc-out.")
    ap.add_argument("--diag-prefix", default=None)
    ap.add_argument("--diag-dir", default=None)
    args = ap.parse_args()

    input_path = Path(args.excel).expanduser().resolve()
    tree_name = args.tree_name if args.tree_name is not None else "tree"
    try:
        workbook = openpyxl.load_workbook(input_path, data_only=False)
        values_workbook = openpyxl.load_workbook(input_path, data_only=True)
        try:
            validate_model(workbook, tree_name, values_workbook)
        finally:
            workbook.close()
            values_workbook.close()
    except ValueError as exc:
        raise SystemExit(f"Error: {exc}") from exc
    except FileNotFoundError:
        raise SystemExit(f"Error: workbook not found: {input_path}") from None

    out_dir = args.diag_dir
    if out_dir is None:
        out_dir = str(input_path.with_suffix(""))

    def build_markov() -> str:
        markov_out = args.markov_out or args.alloc_out
        if markov_out is None:
            tree_suffix = f"_{tree_name}" if args.tree_name is not None else ""
            markov_out = str(Path(out_dir) / (input_path.stem + tree_suffix + "_alloc" + input_path.suffix))
        try:
            path = build_markov_workbook(str(input_path), markov_out, tree_name=tree_name)
        except ValueError as exc:
            raise SystemExit(str(exc)) from None
        print("OK markov: " + path)
        return path

    Path(out_dir).mkdir(parents=True, exist_ok=True)
    markov_path = build_markov()

    # Diagrams are generated only when explicitly requested.
    if args.diag:
        prefix = args.diag_prefix
        if prefix and args.tree_name is not None:
            prefix = f"{prefix}_{tree_name}"
        html_out = build_diagrams(
            markov_path,
            prefix,
            output_dir=out_dir,
            tree_name=tree_name,
        )
        print(f"OK diag (markov): {html_out}")

if __name__ == "__main__": main()

