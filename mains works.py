from __future__ import annotations

import argparse
import ast
import csv
import logging
import random
import time
from collections import Counter, defaultdict
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Side

DAYS = 5
PERIODS = 10
DAY_NAMES = ("MON", "TUE", "WED", "THU", "FRI")
SLOTS = [f"{d}{p}" for d in range(DAYS) for p in range(PERIODS)]
SLOT_PAIRS = [[SLOTS[i], SLOTS[i + 1]] for i in range(len(SLOTS) - 1) if (i + 1) % PERIODS != 0]

logger = logging.getLogger("timetable")


class SolverTimeoutError(TimeoutError):
    """Raised when a solver attempt exceeds its time budget."""


@dataclass
class ProblemSpec:
    classes: list[str]
    lectures: dict[str, dict[str, int]]          # class -> subj -> hours
    singles: dict[str, dict[str, int]]           # class -> subj -> hours
    doubles: dict[str, dict[str, int]]           # class -> subj -> hours
    fixed: dict[str, dict[str, list[str]]]       # class -> subj -> ["01", ...]
    doublers: dict[str, dict[str, int]]          # class -> subj -> hours
    totals: dict[str, dict[str, int]]            # class -> subj -> total hours
    teacher_classes: dict[str, dict[str, list[str]]]  # teacher -> class -> [subjects]
    class_teachers: dict[str, dict[str, str]]    # class -> subj -> teacher
    class_meta: dict[str, dict[str, str]] = field(default_factory=dict)
    special_subjects: set[str] = field(default_factory=set)
    room_rules: list[list[str]] = field(default_factory=list)


def empty_grid() -> list[list[str]]:
    return [["" for _ in range(PERIODS)] for _ in range(DAYS)]


def day_label_for_row(row_index_1based: int) -> str:
    # Matches the original 8-row block cadence (header, column labels, 5 days, blank).
    offset = (row_index_1based - 3) % 8
    return DAY_NAMES[offset] if 0 <= offset < DAYS else "ERROR"


def count_grid(grid: list[list[str]]) -> Counter[str]:
    return Counter(cell for row in grid for cell in row)


def find_adjacent_slots(slots: list[str]) -> list[list[str]]:
    slot_set = set(slots)
    pairs: list[list[str]] = []
    for d in range(DAYS):
        for p in range(PERIODS - 1):
            a, b = f"{d}{p}", f"{d}{p + 1}"
            if a in slot_set and b in slot_set:
                pairs.append([a, b])
    return pairs


def check_budget(deadline: float) -> None:
    if time.monotonic() > deadline:
        raise SolverTimeoutError("Solver time budget exceeded.")


# ---------------------------------------------------------------------------
# Parsing
# ---------------------------------------------------------------------------

def parse_input0(path: Path) -> tuple[list[str], dict[str, dict[str, int]], dict[str, dict[str, int]], dict[str, dict[str, int]], dict[str, dict[str, list[str]]], dict[str, dict[str, int]], dict[str, dict[str, str]]]:
    rows: list[list[str]] = []
    with path.open("r", encoding="utf-8", newline="") as fh:
        for raw in csv.reader(fh):
            cleaned = [c.strip() for c in raw if c.strip()]
            if not cleaned or cleaned[0].startswith("-"):
                continue
            if cleaned[0] == "TOTAL":
                continue
            if cleaned[0] == "BREAK":
                rows.append(cleaned[:2])
            elif cleaned[0][0].upper() in {"V", "I", "X"} and len(cleaned) == 1:
                rows.append([cleaned[0]])
            else:
                rows.append(cleaned)

    classes: list[str] = []
    lectures: dict[str, dict[str, int]] = {}
    singles: dict[str, dict[str, int]] = {}
    doubles: dict[str, dict[str, int]] = {}
    fixed: dict[str, dict[str, list[str]]] = {}
    doublers: dict[str, dict[str, int]] = {}
    meta: dict[str, dict[str, str]] = {}

    i = 0
    while i < len(rows):
        entry = rows[i]
        if len(entry) == 1 and entry[0][0].upper() in {"V", "I", "X"}:
            cls = entry[0]
            if i + 2 >= len(rows):
                raise ValueError(f"Incomplete block for class {cls} in {path}")
            subjects = rows[i + 1]
            hours_raw = rows[i + 2]
            if len(subjects) != len(hours_raw):
                raise ValueError(f"Subject/hour count mismatch for {cls} in {path}")

            fixed_idx = i + 3
            fixed_lists: list[list[str]] = []
            if fixed_idx < len(rows) and rows[fixed_idx] and rows[fixed_idx][0].startswith("["):
                fixed_lists = [ast.literal_eval(item) for item in rows[fixed_idx]]
                i += 4
            else:
                i += 3

            break_period = "4"
            if i < len(rows) and rows[i] and rows[i][0] == "BREAK":
                break_period = rows[i][1]
                i += 1

            classes.append(cls)
            lec_d: dict[str, int] = {}
            sin_d: dict[str, int] = {}
            dbl_d: dict[str, int] = {}
            fix_d: dict[str, list[str]] = {}
            dbr_d: dict[str, int] = {}

            u_cursor = 0
            for subj, h_str in zip(subjects, hours_raw):
                hours = int(h_str)
                if "{" not in subj:
                    lec_d[subj] = hours
                elif "{U}" in subj:
                    name = subj[: subj.index("{")]
                    fix_d[name] = list(fixed_lists[u_cursor]) if u_cursor < len(fixed_lists) else []
                    u_cursor += 1
                elif "{S}" in subj and "{D}" in subj:
                    name = subj[: subj.index("{")]
                    if "COMP.PR.1" in name:
                        name = "COMP.PR.1"
                    elif "COMP.PR.2" in name:
                        name = "COMP.PR.2"
                    dbl_d[name] = hours
                elif "{S}" in subj:
                    name = subj[: subj.index("{")]
                    sin_d[name] = hours
                elif "{D}" in subj:
                    name = subj[: subj.index("{")]
                    dbr_d[name] = hours

            fix_d["BREAK"] = [f"{d}{break_period}" for d in range(DAYS)]
            lectures[cls] = lec_d
            singles[cls] = sin_d
            doubles[cls] = dbl_d
            fixed[cls] = fix_d
            if dbr_d:
                doublers[cls] = dbr_d
            meta[cls] = {"BREAK": break_period}
        else:
            i += 1

    return classes, lectures, singles, doubles, fixed, doublers, meta


def parse_input1(path: Path) -> tuple[dict[str, dict[str, list[str]]], dict[str, dict[str, str]], dict[str, dict[str, str]]]:
    teacher_classes: dict[str, dict[str, list[str]]] = defaultdict(dict)
    class_teachers: dict[str, dict[str, str]] = defaultdict(dict)
    all_teachers: dict[str, dict[str, str]] = defaultdict(dict)

    current_class: str | None = None
    with path.open("r", encoding="utf-8", newline="") as fh:
        for raw in csv.reader(fh):
            cells = [c.strip() for c in raw if c.strip() and not c.strip().startswith("-")]
            if not cells:
                continue
            if len(cells) == 1 and cells[0][0].upper() in {"V", "I", "X"}:
                current_class = cells[0]
                continue
            if current_class is None:
                continue

            subj = cells[0]
            teachers = cells[1:]
            teacher_classes[subj][current_class] = teachers
            for t in teachers:
                all_teachers[current_class][subj] = t
                if not subj.endswith(" PR"):
                    class_teachers[current_class][subj] = t

    return dict(teacher_classes), dict(class_teachers), dict(all_teachers)


def parse_input2(path: Path) -> list[list[str]]:
    if not path.exists():
        return []
    rules: list[list[str]] = []
    with path.open("r", encoding="utf-8", newline="") as fh:
        for raw in csv.reader(fh):
            cells = [c.strip() for c in raw if c.strip()]
            if not cells or cells[0].startswith("-"):
                continue
            rules.append(cells)
    return rules


def build_problem(input_dir: Path) -> ProblemSpec:
    classes, lectures, singles, doubles, fixed, doublers, meta = parse_input0(input_dir / "INPUT0.csv")
    teacher_classes, class_teachers, all_teachers = parse_input1(input_dir / "INPUT1.csv")
    room_rules = parse_input2(input_dir / "INPUT2.csv")

    totals: dict[str, dict[str, int]] = {}
    special_subjects: set[str] = set()
    for cls in classes:
        merged: dict[str, int] = {}
        for src in (lectures[cls], singles[cls], doubles[cls]):
            for k, v in src.items():
                merged[k] = merged.get(k, 0) + v
        for k, slots in fixed[cls].items():
            merged[k] = len(slots)
        totals[cls] = merged
        special_subjects.update(singles[cls].keys())
        special_subjects.update(doubles[cls].keys())
    special_subjects.discard("PED")

    for cls in classes:
        t_map = all_teachers.get(cls, {})
        meta[cls]["CT"] = t_map.get("CT", "")
        meta[cls]["CO-CT"] = t_map.get("CO-CT", "")

    return ProblemSpec(
        classes=classes,
        lectures=lectures,
        singles=singles,
        doubles=doubles,
        fixed=fixed,
        doublers=doublers,
        totals=totals,
        teacher_classes=dict(teacher_classes),
        class_teachers=dict(class_teachers),
        class_meta=meta,
        special_subjects=special_subjects,
        room_rules=room_rules,
    )


# ---------------------------------------------------------------------------
# Solver & Repair
# ---------------------------------------------------------------------------

def generate_initial_grids(spec: ProblemSpec, rng: random.Random, deadline: float) -> dict[str, list[list[str]]]:
    grids = {cls: empty_grid() for cls in spec.classes}

    for cls in spec.classes:
        check_budget(deadline)
        grid = grids[cls]

        # 1. Fixed slots (BREAK, labs, etc.)
        for subj, slots in spec.fixed[cls].items():
            for slot in slots:
                d, p = int(slot[0]), int(slot[1])
                if grid[d][p] == "":
                    grid[d][p] = subj

        # 2. Double-period subjects (adjacent pairs on same day)
        for subj, hours in spec.doubles[cls].items():
            pairs_needed = hours // 2
            candidates = list(SLOT_PAIRS)
            rng.shuffle(candidates)
            placed = 0
            for a, b in candidates:
                if placed >= pairs_needed:
                    break
                da, pa = int(a[0]), int(a[1])
                db, pb = int(b[0]), int(b[1])
                if grid[da][pa] == "" and grid[db][pb] == "" and subj not in grid[da]:
                    grid[da][pa] = subj
                    grid[db][pb] = subj
                    placed += 1

        # 3. Single special subjects
        for subj, hours in spec.singles[cls].items():
            open_slots = [s for s in SLOTS if grid[int(s[0])][int(s[1])] == ""]
            rng.shuffle(open_slots)
            placed = 0
            for slot in open_slots:
                if placed >= hours:
                    break
                d, p = int(slot[0]), int(slot[1])
                if grid[d][p] == "" and subj not in grid[d]:
                    grid[d][p] = subj
                    placed += 1

        # 4. Regular lectures (cap daily occurrences)
        for subj, hours in spec.lectures[cls].items():
            open_slots = [s for s in SLOTS if grid[int(s[0])][int(s[1])] == ""]
            rng.shuffle(open_slots)
            placed = 0
            for slot in open_slots:
                if placed >= hours:
                    break
                d, p = int(slot[0]), int(slot[1])
                if grid[d][p] == "" and grid[d].count(subj) < 3:
                    grid[d][p] = subj
                    placed += 1

        # 5. Fill any remaining blanks with deficit subjects or lectures
        counts = count_grid(grid)
        for d in range(DAYS):
            for p in range(PERIODS):
                if grid[d][p] != "":
                    continue
                deficits = [
                    (spec.totals[cls][s] - counts[s], s)
                    for s in spec.totals[cls]
                    if spec.totals[cls][s] > counts[s] and s not in spec.doubles[cls]
                ]
                if deficits:
                    deficits.sort(reverse=True)
                    choice = deficits[0][1]
                elif spec.lectures[cls]:
                    choice = rng.choice(list(spec.lectures[cls].keys()))
                else:
                    choice = ""
                grid[d][p] = choice
                counts[choice] += 1

    return grids


def find_teacher_clashes(spec: ProblemSpec, grids: dict[str, list[list[str]]]) -> dict[str, dict[str, list[str]]]:
    clashes: dict[str, dict[str, list[str]]] = {}
    for teacher, cls_map in spec.teacher_classes.items():
        slot_to_classes: dict[str, list[str]] = defaultdict(list)
        for cls, subjects in cls_map.items():
            if cls not in grids:
                continue
            grid = grids[cls]
            subj_set = set(subjects)
            for d in range(DAYS):
                for p in range(PERIODS):
                    if grid[d][p] in subj_set:
                        slot_to_classes[f"{d}{p}"].append(cls)
        dup_slots = {slot: clses for slot, clses in slot_to_classes.items() if len(clses) > 1}
        if dup_slots:
            clashes[teacher] = dup_slots
    return clashes


def find_special_clashes(spec: ProblemSpec, grids: dict[str, list[list[str]]]) -> list[str]:
    conflicted: list[str] = []
    for subj in spec.special_subjects:
        seen: set[str] = set()
        for cls, grid in grids.items():
            for d in range(DAYS):
                for p in range(PERIODS):
                    if subj in grid[d][p]:
                        slot = f"{d}{p}"
                        if slot in seen and subj not in conflicted:
                            conflicted.append(subj)
                        seen.add(slot)
    return conflicted


def repair_clashes(spec: ProblemSpec, grids: dict[str, list[list[str]]], rng: random.Random, deadline: float, max_iters: int = 250) -> None:
    fixed_positions = {
        cls: {(int(s[0]), int(s[1])) for slots in spec.fixed[cls].values() for s in slots}
        for cls in spec.classes
    }

    for _ in range(max_iters):
        check_budget(deadline)
        clashes = find_teacher_clashes(spec, grids)
        if not clashes:
            return

        teacher, slot_map = rng.choice(list(clashes.items()))
        slot, clses = rng.choice(list(slot_map.items()))
        d, p = int(slot[0]), int(slot[1])

        # Pick one conflicting class to move its lecture/single to a clash-free slot.
        target_cls = rng.choice(clses)
        grid = grids[target_cls]
        if (d, p) in fixed_positions[target_cls]:
            continue

        candidates = [
            (nd, np)
            for nd in range(DAYS)
            for np in range(PERIODS)
            if (nd, np) != (d, p)
            and (nd, np) not in fixed_positions[target_cls]
            and grid[nd][np] not in spec.doubles[target_cls]
        ]
        rng.shuffle(candidates)

        for nd, np in candidates:
            grid[d][p], grid[nd][np] = grid[nd][np], grid[d][p]
            new_clashes = find_teacher_clashes(spec, grids)
            if len(new_clashes.get(teacher, {}).get(slot, [])) <= 1:
                break
            grid[d][p], grid[nd][np] = grid[nd][np], grid[d][p]


def verify_grids(spec: ProblemSpec, grids: dict[str, list[list[str]]]) -> list[str]:
    errors: list[str] = []
    if set(grids.keys()) != set(spec.classes):
        errors.append("Missing or unexpected classes in solution.")
        return errors

    for cls in spec.classes:
        grid = grids[cls]
        for subj, slots in spec.fixed[cls].items():
            for slot in slots:
                d, p = int(slot[0]), int(slot[1])
                if grid[d][p] != subj:
                    errors.append(f"{cls}: fixed slot {slot} expected {subj!r}, got {grid[d][p]!r}")

        counts = count_grid(grid)
        if counts[""] > 0:
            errors.append(f"{cls}: {counts[""]} blank slots remain.")

    clashes = find_teacher_clashes(spec, grids)
    if clashes:
        errors.append(f"Teacher clashes remain: {sorted(clashes.keys())}")

    return errors


def solve(spec: ProblemSpec, seed: int | None = None, timeout_s: float = 30.0) -> dict[str, list[list[str]]]:
    rng = random.Random(seed)
    deadline = time.monotonic() + timeout_s
    best_grids: dict[str, list[list[str]]] | None = None
    best_score = float("inf")

    while True:
        check_budget(deadline)
        grids = generate_initial_grids(spec, rng, deadline)
        repair_clashes(spec, grids, rng, deadline)

        errors = verify_grids(spec, grids)
        if not errors:
            return grids

        clash_count = sum(len(v) for v in find_teacher_clashes(spec, grids).values())
        blank_count = sum(count_grid(g)[""] for g in grids.values())
        score = clash_count * 10 + blank_count
        if score < best_score:
            best_score = score
            best_grids = {k: [r[:] for r in v] for k, v in grids.items()}

    raise SolverTimeoutError(f"Could not find conflict-free timetable (best score={best_score}).")


# ---------------------------------------------------------------------------
# Routines & Direct Excel Export
# ---------------------------------------------------------------------------

def build_teacher_routines(spec: ProblemSpec, grids: dict[str, list[list[str]]]) -> dict[str, list[list[str]]]:
    teachers = {t for cls_map in spec.teacher_classes.values() for t_list in cls_map.values() for t in t_list}
    routines = {t: empty_grid() for t in sorted(teachers)}
    for cls, grid in grids.items():
        for d in range(DAYS):
            for p in range(PERIODS):
                subj = grid[d][p]
                for t in spec.teacher_classes.get(subj, {}).get(cls, []):
                    if routines[t][d][p] == "":
                        routines[t][d][p] = f"{cls}-{subj}"
    return routines


def build_special_routines(spec: ProblemSpec, grids: dict[str, list[list[str]]]) -> dict[str, list[list[str]]]:
    routines = {subj: empty_grid() for subj in sorted(spec.special_subjects)}
    for cls, grid in grids.items():
        for d in range(DAYS):
            for p in range(PERIODS):
                subj = grid[d][p]
                if subj in routines and routines[subj][d][p] == "":
                    routines[subj][d][p] = cls
    return routines


def build_rows(spec: ProblemSpec, grids: dict[str, list[list[str]]], routines: dict[str, list[list[str]]], kind: str) -> list[list[Any]]:
    rows: list[list[Any]] = []
    header = ["X", "-0-", "-1-", "-2-", "-3-", "-4-", "-5-", "-6-", "-7-", "-8-", "-9-"]
    for name, grid in routines.items():
        if kind == "class":
            meta = spec.class_meta.get(name, {})
            rows.append([name, "", "", "", "", "", "", "", "", f"CT-{meta.get('CT', '')}", f"CO:CT-{meta.get('CO-CT', '')}"])
        else:
            rows.append([name])
        rows.append(header)
        for d_grid in grid:
            label = day_label_for_row(len(rows) + 1)
            rows.append([label, *d_grid])
        rows.append([])
    return rows


def write_excel(rows: list[list[Any]], output_path: Path) -> None:
    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    ws = wb.active

    for row in rows:
        ws.append(row)

    thin = Side(style="thin")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    align = Alignment(horizontal="center", vertical="center")

    for col in ws.columns:
        ws.column_dimensions[col[0].column_letter].width = 17

    for row in ws.iter_rows():
        ws.row_dimensions[row[0].row].height = 22.5
        for cell in row:
            cell.alignment = align

    total_rows = ws.max_row
    base_ranges = [(2, 7), (10, 15), (18, 23), (26, 31)]
    for start_row, end_row in base_ranges:
        while end_row <= total_rows:
            for row in ws.iter_rows(min_row=start_row, max_row=end_row, min_col=1, max_col=11):
                for cell in row:
                    cell.border = border
            start_row += 8
            end_row += 8

    wb.save(output_path)


def main() -> None:
    parser = argparse.ArgumentParser(description="Generate class, teacher, and special timetables.")
    parser.add_argument("--input-dir", type=Path, default=Path("."), help="Directory containing INPUT0.csv / INPUT1.csv / INPUT2.csv")
    parser.add_argument("--output-dir", type=Path, default=Path("OUTPUT"), help="Directory for output Excel workbooks")
    parser.add_argument("--seed", type=int, default=None, help="Optional RNG seed for reproducibility")
    parser.add_argument("--timeout", type=float, default=30.0, help="Solver timeout in seconds")
    args = parser.parse_args()

    logging.basicConfig(level=logging.INFO, format="%(levelname)s: %(message)s")
    started = time.monotonic()

    spec = build_problem(args.input_dir)
    grids = solve(spec, seed=args.seed, timeout_s=args.timeout)

    teacher_routines = build_teacher_routines(spec, grids)
    special_routines = build_special_routines(spec, grids)

    write_excel(build_rows(spec, grids, grids, "class"), args.output_dir / "CLASS_ROUTINE.xlsx")
    write_excel(build_rows(spec, grids, teacher_routines, "teacher"), args.output_dir / "TEACHER_ROUTINE.xlsx")
    write_excel(build_rows(spec, grids, special_routines, "special"), args.output_dir / "SPECIAL_ROUTINE.xlsx")

    elapsed = time.monotonic() - started
    logger.info("Output saved in %.3fs", elapsed)


if __name__ == "__main__":
    main()
