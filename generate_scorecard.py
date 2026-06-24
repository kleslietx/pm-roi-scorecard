#!/usr/bin/env python3
"""
PM ROI Scorecard Generator

Reads config/roi_dimensions.json and data/projects.csv,
outputs output/roi_scorecard.xlsx with ranked projects and breakdowns.

Usage: python generate_scorecard.py
"""

import csv
import json
import os
import sys
from datetime import datetime

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


CONFIG_PATH = os.path.join(os.path.dirname(__file__), "config", "roi_dimensions.json")
DATA_PATH = os.path.join(os.path.dirname(__file__), "data", "projects.csv")
OUTPUT_DIR = os.path.join(os.path.dirname(__file__), "output")
OUTPUT_PATH = os.path.join(OUTPUT_DIR, "roi_scorecard.xlsx")


# ---------------------------------------------------------------------------
# Style constants
# ---------------------------------------------------------------------------

GREEN_FILL = PatternFill("solid", fgColor="00B050")
YELLOW_FILL = PatternFill("solid", fgColor="FFEB9C")
RED_FILL = PatternFill("solid", fgColor="FFC7CE")
HEADER_FILL = PatternFill("solid", fgColor="1F4E79")
SUBHEADER_FILL = PatternFill("solid", fgColor="2E75B6")
ALT_ROW_FILL = PatternFill("solid", fgColor="EBF3FB")
TOTAL_ROW_FILL = PatternFill("solid", fgColor="D6E4F0")

HEADER_FONT = Font(name="Calibri", bold=True, color="FFFFFF", size=11)
SUBHEADER_FONT = Font(name="Calibri", bold=True, color="FFFFFF", size=10)
BOLD_FONT = Font(name="Calibri", bold=True, size=10)
NORMAL_FONT = Font(name="Calibri", size=10)
TITLE_FONT = Font(name="Calibri", bold=True, size=14, color="1F4E79")
MONO_FONT = Font(name="Courier New", size=9)

_BORDER_SIDE = Side(style="thin", color="BFBFBF")
THIN_BORDER = Border(
    left=_BORDER_SIDE, right=_BORDER_SIDE,
    top=_BORDER_SIDE, bottom=_BORDER_SIDE,
)

CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)


# ---------------------------------------------------------------------------
# Data loading
# ---------------------------------------------------------------------------

def load_dimensions(config_path):
    try:
        with open(config_path) as f:
            config = json.load(f)
    except FileNotFoundError:
        sys.exit(f"ERROR: Config file not found: {config_path}")
    except json.JSONDecodeError as e:
        sys.exit(f"ERROR: Invalid JSON in config file: {e}")

    dims = config.get("dimensions", [])
    if not dims:
        sys.exit("ERROR: No dimensions found in config file.")

    for i, dim in enumerate(dims):
        for field in ("id", "name", "description", "default_weight", "scoring_rubric"):
            if field not in dim:
                sys.exit(f"ERROR: Dimension at index {i} is missing required field '{field}'")
        w = dim["default_weight"]
        if not isinstance(w, int) or not (1 <= w <= 5):
            sys.exit(f"ERROR: Dimension '{dim['id']}' default_weight must be an integer 1-5, got: {w}")

    return dims


def load_projects(data_path, dimensions):
    dim_ids = [d["id"] for d in dimensions]
    required_cols = {"project_id", "project_name", "description", "owner", "quarter"}
    required_cols |= {f"score_{d}" for d in dim_ids}

    try:
        with open(data_path, newline="") as f:
            reader = csv.DictReader(f)
            if not reader.fieldnames:
                sys.exit("ERROR: CSV file is empty or has no headers.")

            missing = required_cols - set(reader.fieldnames)
            if missing:
                sys.exit(
                    f"ERROR: CSV is missing required columns: {', '.join(sorted(missing))}\n"
                    f"  Each active dimension needs a score_<id> column.\n"
                    f"  Active dimension IDs: {', '.join(dim_ids)}"
                )

            projects = []
            seen_ids = {}
            for row_num, row in enumerate(reader, start=2):
                pid = row.get("project_id", "").strip()
                pname = row.get("project_name", "").strip()

                if not pid:
                    sys.exit(f"ERROR: Row {row_num}: 'project_id' is blank.")
                if not pname:
                    sys.exit(f"ERROR: Row {row_num}: 'project_name' is blank.")
                if pid in seen_ids:
                    sys.exit(
                        f"ERROR: Row {row_num}: Duplicate project_id '{pid}' "
                        f"(first seen on row {seen_ids[pid]})."
                    )
                seen_ids[pid] = row_num

                scores = {}
                for dim_id in dim_ids:
                    col = f"score_{dim_id}"
                    raw = row.get(col, "").strip()
                    if not raw:
                        sys.exit(f"ERROR: Row {row_num} ('{pid}'): '{col}' is blank. All dimension scores are required.")
                    try:
                        val = int(raw)
                    except ValueError:
                        sys.exit(f"ERROR: Row {row_num} ('{pid}'): '{col}' value '{raw}' is not an integer.")
                    if not (1 <= val <= 10):
                        sys.exit(f"ERROR: Row {row_num} ('{pid}'): '{col}' value {val} must be between 1 and 10.")
                    scores[dim_id] = val

                weight_overrides = {}
                for dim_id in dim_ids:
                    col = f"weight_{dim_id}"
                    raw = row.get(col, "").strip()
                    if raw:
                        try:
                            val = int(raw)
                        except ValueError:
                            sys.exit(f"ERROR: Row {row_num} ('{pid}'): '{col}' value '{raw}' is not an integer.")
                        if not (1 <= val <= 5):
                            sys.exit(f"ERROR: Row {row_num} ('{pid}'): '{col}' value {val} must be between 1 and 5.")
                        weight_overrides[dim_id] = val

                projects.append({
                    "project_id": pid,
                    "project_name": pname,
                    "description": row.get("description", "").strip(),
                    "owner": row.get("owner", "").strip(),
                    "quarter": row.get("quarter", "").strip(),
                    "notes": row.get("notes", "").strip(),
                    "scores": scores,
                    "weight_overrides": weight_overrides,
                })

    except FileNotFoundError:
        sys.exit(f"ERROR: Data file not found: {data_path}")

    if not projects:
        sys.exit("ERROR: No project rows found in the CSV file.")

    return projects


# ---------------------------------------------------------------------------
# Score calculation
# ---------------------------------------------------------------------------

def calculate_scores(projects, dimensions):
    """
    normalized_score = (sum of score_i * effective_weight_i) / (sum of effective_weights) * 10

    Dividing by the actual weight sum keeps 0-100 range correct regardless
    of how many dimensions exist or which per-project overrides are active.
    """
    for project in projects:
        effective_weights = {
            d["id"]: project["weight_overrides"].get(d["id"], d["default_weight"])
            for d in dimensions
        }
        total_weight = sum(effective_weights.values())
        raw = sum(project["scores"][d["id"]] * effective_weights[d["id"]] for d in dimensions)
        normalized = (raw / total_weight) * 10

        contributions = {
            d["id"]: round((project["scores"][d["id"]] * effective_weights[d["id"]] / total_weight) * 10, 1)
            for d in dimensions
        }

        project["effective_weights"] = effective_weights
        project["total_weight"] = total_weight
        project["total_score"] = round(normalized, 1)
        project["contributions"] = contributions

    return sorted(projects, key=lambda p: p["total_score"], reverse=True)


# ---------------------------------------------------------------------------
# Shared helper
# ---------------------------------------------------------------------------

def _cell(ws, row, col, value, font=None, fill=None, alignment=None, border=None, number_format=None):
    c = ws.cell(row=row, column=col, value=value)
    if font:
        c.font = font
    if fill:
        c.fill = fill
    if alignment:
        c.alignment = alignment
    if border:
        c.border = border
    if number_format:
        c.number_format = number_format
    return c


# ---------------------------------------------------------------------------
# Sheet 1: Dashboard
# ---------------------------------------------------------------------------

def write_dashboard_sheet(ws, projects, dimensions, generated_at):
    ws.sheet_view.showGridLines = False
    n_dim = len(dimensions)
    last_col = 4 + n_dim + 1  # rank, name, owner, quarter, dims..., total

    def merge_title(row, text, font, height=None):
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=last_col)
        _cell(ws, row, 1, text, font=font, alignment=LEFT)
        if height:
            ws.row_dimensions[row].height = height

    merge_title(1, f"PM ROI Scorecard  |  Generated: {generated_at}", TITLE_FONT, height=28)
    merge_title(2, "Projects ranked by Total Score (highest = highest ROI priority)",
                Font(name="Calibri", italic=True, size=10, color="595959"))
    merge_title(3, "Score Tiers:   Green = High Priority (75-100)   |   Yellow = Medium Priority (50-74)   |   Red = Low Priority (0-49)",
                Font(name="Calibri", size=9, color="595959"), height=16)

    # Column headers
    headers = ["Rank", "Project Name", "Owner", "Quarter"] + [d["name"] for d in dimensions] + ["TOTAL SCORE"]
    for col, h in enumerate(headers, 1):
        _cell(ws, 5, col, h, font=HEADER_FONT, fill=HEADER_FILL, alignment=CENTER, border=THIN_BORDER)
    ws.row_dimensions[5].height = 36

    score_col = last_col
    for rank, project in enumerate(projects, 1):
        row = rank + 5
        alt_fill = ALT_ROW_FILL if rank % 2 == 0 else None

        _cell(ws, row, 1, rank, font=BOLD_FONT, fill=alt_fill, alignment=CENTER, border=THIN_BORDER)
        _cell(ws, row, 2, project["project_name"], font=BOLD_FONT, fill=alt_fill, alignment=LEFT, border=THIN_BORDER)
        _cell(ws, row, 3, project["owner"], font=NORMAL_FONT, fill=alt_fill, alignment=CENTER, border=THIN_BORDER)
        _cell(ws, row, 4, project["quarter"], font=NORMAL_FONT, fill=alt_fill, alignment=CENTER, border=THIN_BORDER)

        for offset, dim in enumerate(dimensions):
            _cell(ws, row, 5 + offset, project["scores"][dim["id"]],
                  font=NORMAL_FONT, fill=alt_fill, alignment=CENTER, border=THIN_BORDER)

        total = project["total_score"]
        tier_fill = GREEN_FILL if total >= 75 else (YELLOW_FILL if total >= 50 else RED_FILL)
        _cell(ws, row, score_col, total,
              font=BOLD_FONT, fill=tier_fill, alignment=CENTER, border=THIN_BORDER, number_format="0.0")
        ws.row_dimensions[row].height = 20

    # Column widths
    ws.column_dimensions["A"].width = 6
    ws.column_dimensions["B"].width = 32
    ws.column_dimensions["C"].width = 14
    ws.column_dimensions["D"].width = 12
    for i in range(n_dim):
        ws.column_dimensions[get_column_letter(5 + i)].width = 14
    ws.column_dimensions[get_column_letter(score_col)].width = 14

    # Bar chart below table
    chart_row = len(projects) + 8
    chart = BarChart()
    chart.type = "bar"
    chart.title = "ROI Score by Project"
    chart.y_axis.title = "Project"
    chart.x_axis.title = "Total Score (0-100)"
    chart.x_axis.scaling.min = 0
    chart.x_axis.scaling.max = 100
    chart.style = 10
    chart.height = max(6, len(projects) * 1.4)
    chart.width = 18

    data_ref = Reference(ws, min_col=score_col, min_row=5, max_row=5 + len(projects))
    names_ref = Reference(ws, min_col=2, min_row=6, max_row=5 + len(projects))
    chart.add_data(data_ref, titles_from_data=True)
    chart.set_categories(names_ref)
    chart.series[0].graphicalProperties.solidFill = "2E75B6"
    ws.add_chart(chart, f"A{chart_row}")


# ---------------------------------------------------------------------------
# Sheet 2: Project Details
# ---------------------------------------------------------------------------

def write_details_sheet(ws, projects, dimensions):
    ws.sheet_view.showGridLines = False
    ws.merge_cells("A1:G1")
    _cell(ws, 1, 1, "Project Score Breakdowns", font=TITLE_FONT, alignment=LEFT)
    ws.row_dimensions[1].height = 28

    ws.merge_cells("A2:G2")
    _cell(ws, 2, 1,
          "Shows how each ROI dimension contributes to a project's total score. * = per-project weight override applied.",
          font=Font(name="Calibri", italic=True, size=9, color="595959"), alignment=LEFT)

    ws.column_dimensions["A"].width = 32
    ws.column_dimensions["B"].width = 14
    ws.column_dimensions["C"].width = 16
    ws.column_dimensions["D"].width = 18
    ws.column_dimensions["E"].width = 12
    ws.column_dimensions["F"].width = 22
    ws.column_dimensions["G"].width = 42

    sub_headers = ["Dimension", "Score (1-10)", "Effective Weight", "Contribution (pts)", "% of Total", "Weight Source", "Project Description / Notes"]

    row = 4
    for rank, project in enumerate(projects):
        # Block header
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=7)
        _cell(ws, row, 1,
              f"#{rank + 1}  {project['project_name']}  |  Total Score: {project['total_score']}",
              font=Font(name="Calibri", bold=True, size=11, color="FFFFFF"),
              fill=HEADER_FILL, alignment=LEFT, border=THIN_BORDER)
        ws.row_dimensions[row].height = 22
        row += 1

        # Sub-header
        for col, h in enumerate(sub_headers, 1):
            _cell(ws, row, col, h, font=SUBHEADER_FONT, fill=SUBHEADER_FILL, alignment=CENTER, border=THIN_BORDER)
        ws.row_dimensions[row].height = 20
        row += 1

        # Dimension rows
        n_dims = len(dimensions)
        desc_start_row = row
        for alt, dim in enumerate(dimensions):
            did = dim["id"]
            score = project["scores"][did]
            eff_w = project["effective_weights"][did]
            default_w = dim["default_weight"]
            contrib = project["contributions"][did]
            pct = round(contrib / project["total_score"] * 100, 1) if project["total_score"] else 0.0
            is_override = did in project["weight_overrides"]
            alt_fill = ALT_ROW_FILL if alt % 2 == 0 else None

            _cell(ws, row, 1, dim["name"], font=NORMAL_FONT, fill=alt_fill, alignment=LEFT, border=THIN_BORDER)
            _cell(ws, row, 2, score, font=NORMAL_FONT, fill=alt_fill, alignment=CENTER, border=THIN_BORDER)
            _cell(ws, row, 3,
                  f"{eff_w} *" if is_override else str(eff_w),
                  font=BOLD_FONT if is_override else NORMAL_FONT,
                  fill=alt_fill, alignment=CENTER, border=THIN_BORDER)
            _cell(ws, row, 4, contrib, font=NORMAL_FONT, fill=alt_fill, alignment=CENTER,
                  border=THIN_BORDER, number_format="0.0")
            _cell(ws, row, 5, f"{pct}%", font=NORMAL_FONT, fill=alt_fill, alignment=CENTER, border=THIN_BORDER)
            _cell(ws, row, 6,
                  f"Override (default: {default_w})" if is_override else "Default",
                  font=NORMAL_FONT, fill=alt_fill, alignment=CENTER, border=THIN_BORDER)

            if alt == 0:
                desc_text = project["description"]
                if project["notes"]:
                    desc_text += f"\n\nNotes: {project['notes']}"
                _cell(ws, row, 7, desc_text, font=NORMAL_FONT, fill=alt_fill, alignment=LEFT, border=THIN_BORDER)
                if n_dims > 1:
                    ws.merge_cells(start_row=row, start_column=7, end_row=row + n_dims - 1, end_column=7)

            ws.row_dimensions[row].height = 18
            row += 1

        # Summary row
        has_overrides = bool(project["weight_overrides"])
        _cell(ws, row, 1, "TOTAL", font=BOLD_FONT, fill=TOTAL_ROW_FILL, alignment=LEFT, border=THIN_BORDER)
        _cell(ws, row, 2, "—", font=NORMAL_FONT, fill=TOTAL_ROW_FILL, alignment=CENTER, border=THIN_BORDER)
        _cell(ws, row, 3, project["total_weight"], font=BOLD_FONT, fill=TOTAL_ROW_FILL, alignment=CENTER, border=THIN_BORDER)
        _cell(ws, row, 4, project["total_score"], font=BOLD_FONT, fill=TOTAL_ROW_FILL,
              alignment=CENTER, border=THIN_BORDER, number_format="0.0")
        _cell(ws, row, 5, "100%", font=BOLD_FONT, fill=TOTAL_ROW_FILL, alignment=CENTER, border=THIN_BORDER)
        _cell(ws, row, 6, "—", font=NORMAL_FONT, fill=TOTAL_ROW_FILL, alignment=CENTER, border=THIN_BORDER)
        footnote = "* Per-project weight override applied" if has_overrides else ""
        _cell(ws, row, 7, footnote,
              font=Font(name="Calibri", italic=True, size=9, color="595959"),
              fill=TOTAL_ROW_FILL, alignment=LEFT, border=THIN_BORDER)
        ws.row_dimensions[row].height = 18
        row += 2  # blank row between projects


# ---------------------------------------------------------------------------
# Sheet 3: Scoring Guide
# ---------------------------------------------------------------------------

def write_scoring_guide_sheet(ws, dimensions):
    ws.sheet_view.showGridLines = False
    ws.merge_cells("A1:C1")
    _cell(ws, 1, 1, "ROI Dimension Scoring Rubric", font=TITLE_FONT, alignment=LEFT)
    ws.row_dimensions[1].height = 28

    ws.merge_cells("A2:C2")
    _cell(ws, 2, 1,
          "Use this guide when entering scores in data/projects.csv to ensure consistent scoring across the team.",
          font=Font(name="Calibri", italic=True, size=10, color="595959"), alignment=LEFT)

    ws.column_dimensions["A"].width = 36
    ws.column_dimensions["B"].width = 14
    ws.column_dimensions["C"].width = 80

    row = 4
    for dim in dimensions:
        # Dimension header
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=3)
        _cell(ws, row, 1, dim["name"],
              font=Font(name="Calibri", bold=True, size=12, color="FFFFFF"),
              fill=HEADER_FILL, alignment=LEFT, border=THIN_BORDER)
        ws.row_dimensions[row].height = 24
        row += 1

        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=3)
        _cell(ws, row, 1, dim["description"],
              font=Font(name="Calibri", italic=True, size=10, color="595959"), alignment=LEFT)
        ws.row_dimensions[row].height = 18
        row += 1

        # Rubric table header
        for col, h in enumerate(["Dimension", "Score Range", "Guidance"], 1):
            _cell(ws, row, col, h, font=SUBHEADER_FONT, fill=SUBHEADER_FILL, alignment=CENTER, border=THIN_BORDER)
        ws.row_dimensions[row].height = 18
        row += 1

        rubric_items = list(dim["scoring_rubric"].items())
        span_start = row
        for alt, (score_range, guidance) in enumerate(rubric_items):
            alt_fill = ALT_ROW_FILL if alt % 2 == 0 else None
            if alt == 0:
                _cell(ws, row, 1, dim["name"], font=NORMAL_FONT, fill=alt_fill, alignment=LEFT, border=THIN_BORDER)
                if len(rubric_items) > 1:
                    ws.merge_cells(start_row=span_start, start_column=1,
                                   end_row=span_start + len(rubric_items) - 1, end_column=1)
            _cell(ws, row, 2, score_range, font=BOLD_FONT, fill=alt_fill, alignment=CENTER, border=THIN_BORDER)
            _cell(ws, row, 3, guidance, font=NORMAL_FONT, fill=alt_fill, alignment=LEFT, border=THIN_BORDER)
            ws.row_dimensions[row].height = 30
            row += 1

        row += 1  # blank row between dimensions


# ---------------------------------------------------------------------------
# Sheet 4: Configuration
# ---------------------------------------------------------------------------

def write_config_sheet(ws, dimensions, projects, generated_at):
    ws.sheet_view.showGridLines = False
    ws.merge_cells("A1:E1")
    _cell(ws, 1, 1, "Active Configuration", font=TITLE_FONT, alignment=LEFT)
    ws.row_dimensions[1].height = 28

    ws.merge_cells("A2:E2")
    _cell(ws, 2, 1,
          f"Source: config/roi_dimensions.json  |  Generated: {generated_at}",
          font=Font(name="Calibri", italic=True, size=10, color="595959"), alignment=LEFT)

    ws.column_dimensions["A"].width = 22
    ws.column_dimensions["B"].width = 32
    ws.column_dimensions["C"].width = 16
    ws.column_dimensions["D"].width = 16
    ws.column_dimensions["E"].width = 52

    row = 4

    # Dimensions defaults table
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=5)
    _cell(ws, row, 1, "Dimension Defaults",
          font=Font(name="Calibri", bold=True, size=11, color="FFFFFF"),
          fill=HEADER_FILL, alignment=LEFT, border=THIN_BORDER)
    ws.row_dimensions[row].height = 22
    row += 1

    for col, h in enumerate(["Dimension ID", "Dimension Name", "Default Weight", "Max Score", "Description"], 1):
        _cell(ws, row, col, h, font=SUBHEADER_FONT, fill=SUBHEADER_FILL, alignment=CENTER, border=THIN_BORDER)
    ws.row_dimensions[row].height = 18
    row += 1

    for alt, dim in enumerate(dimensions):
        alt_fill = ALT_ROW_FILL if alt % 2 == 0 else None
        _cell(ws, row, 1, dim["id"], font=MONO_FONT, fill=alt_fill, alignment=LEFT, border=THIN_BORDER)
        _cell(ws, row, 2, dim["name"], font=NORMAL_FONT, fill=alt_fill, alignment=LEFT, border=THIN_BORDER)
        _cell(ws, row, 3, dim["default_weight"], font=NORMAL_FONT, fill=alt_fill, alignment=CENTER, border=THIN_BORDER)
        _cell(ws, row, 4, 10, font=NORMAL_FONT, fill=alt_fill, alignment=CENTER, border=THIN_BORDER)
        _cell(ws, row, 5, dim["description"], font=NORMAL_FONT, fill=alt_fill, alignment=LEFT, border=THIN_BORDER)
        ws.row_dimensions[row].height = 20
        row += 1

    row += 1

    # Per-project overrides table
    overrides = []
    for p in projects:
        for dim_id, override_w in p["weight_overrides"].items():
            default_w = next(d["default_weight"] for d in dimensions if d["id"] == dim_id)
            overrides.append({
                "project": p["project_name"],
                "dim_id": dim_id,
                "override": override_w,
                "default": default_w,
                "delta": override_w - default_w,
            })

    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=5)
    _cell(ws, row, 1, "Per-Project Weight Overrides",
          font=Font(name="Calibri", bold=True, size=11, color="FFFFFF"),
          fill=HEADER_FILL, alignment=LEFT, border=THIN_BORDER)
    ws.row_dimensions[row].height = 22
    row += 1

    for col, h in enumerate(["Project", "Dimension ID", "Override Weight", "Default Weight", "Delta"], 1):
        _cell(ws, row, col, h, font=SUBHEADER_FONT, fill=SUBHEADER_FILL, alignment=CENTER, border=THIN_BORDER)
    ws.row_dimensions[row].height = 18
    row += 1

    if overrides:
        for alt, ov in enumerate(overrides):
            alt_fill = ALT_ROW_FILL if alt % 2 == 0 else None
            delta = ov["delta"]
            delta_color = "00B050" if delta > 0 else ("FF0000" if delta < 0 else "000000")
            delta_font = Font(name="Calibri", size=10, bold=True, color=delta_color)
            _cell(ws, row, 1, ov["project"], font=NORMAL_FONT, fill=alt_fill, alignment=LEFT, border=THIN_BORDER)
            _cell(ws, row, 2, ov["dim_id"], font=MONO_FONT, fill=alt_fill, alignment=LEFT, border=THIN_BORDER)
            _cell(ws, row, 3, ov["override"], font=BOLD_FONT, fill=alt_fill, alignment=CENTER, border=THIN_BORDER)
            _cell(ws, row, 4, ov["default"], font=NORMAL_FONT, fill=alt_fill, alignment=CENTER, border=THIN_BORDER)
            _cell(ws, row, 5,
                  f"+{delta}" if delta > 0 else str(delta),
                  font=delta_font, fill=alt_fill, alignment=CENTER, border=THIN_BORDER)
            ws.row_dimensions[row].height = 18
            row += 1
    else:
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=5)
        _cell(ws, row, 1, "No per-project weight overrides in current dataset.",
              font=Font(name="Calibri", italic=True, size=10, color="595959"), alignment=LEFT)


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def main():
    generated_at = datetime.now().strftime("%Y-%m-%d %H:%M")

    print("Loading dimensions from config...")
    dimensions = load_dimensions(CONFIG_PATH)
    print(f"  Found {len(dimensions)} dimensions: {', '.join(d['id'] for d in dimensions)}")

    print("Loading projects from CSV...")
    projects = load_projects(DATA_PATH, dimensions)
    print(f"  Found {len(projects)} project(s)")

    print("Calculating scores...")
    projects = calculate_scores(projects, dimensions)
    for p in projects:
        print(f"  {p['project_name']}: {p['total_score']}")

    print("Building Excel workbook...")
    wb = Workbook()
    wb.remove(wb.active)

    write_dashboard_sheet(wb.create_sheet("Dashboard"), projects, dimensions, generated_at)
    print("  Sheet 1: Dashboard")

    write_details_sheet(wb.create_sheet("Project Details"), projects, dimensions)
    print("  Sheet 2: Project Details")

    write_scoring_guide_sheet(wb.create_sheet("Scoring Guide"), dimensions)
    print("  Sheet 3: Scoring Guide")

    write_config_sheet(wb.create_sheet("Configuration"), dimensions, projects, generated_at)
    print("  Sheet 4: Configuration")

    os.makedirs(OUTPUT_DIR, exist_ok=True)
    wb.save(OUTPUT_PATH)
    print(f"\nScorecard saved: {OUTPUT_PATH}")


if __name__ == "__main__":
    main()
