#!/usr/bin/env python3
###############################################################################
# Copyright 2025 Calian Ltd., Saskatoon, Canada.                              #
# All rights reserved.                                                        #
###############################################################################
import argparse
import yaml
import sys
import re
import datetime

from collections import defaultdict, namedtuple
from openpyxl import load_workbook
from datetime import datetime
from xlsxwriter import Workbook
from xlsxwriter.utility import xl_rowcol_to_cell

MIN_COLUMN_WIDTH = 10

class DetailedReplacement(object):

    def __init__(self, config_dict):

        date_str = config_dict.get("date", None)

        if date_str is None:
            self.date = None
        else:
            dt = datetime.strptime(date_str, "%m/%d/%Y")
            self.date = dt.replace(second=0, minute=0, hour=0)

        self.position = config_dict.get("position", None)
        self.quantity = config_dict.get("quantity", None)
        self.description = config_dict.get("description", None)
        self.replacement = config_dict["replacement-description"]

        if all(t is None for t in (self.date, self.position, self.quantity, self.description)):
            raise ValueError("Need at least one match criteria for detailed replacement")

    def test(self, date, position, quantity, description):

        if self.date is not None and self.date != date:
            return False
        if self.position is not None and self.position != position:
            return False
        if self.quantity is not None and self.quantity != quantity:
            return False
        if self.description is not None and self.description != description:
            return False

        return True

class EmployeeRateOverride:
    """One effective-date window for a specific employee."""

    def __init__(self, rule_dict):
        from_str = rule_dict.get("from")
        to_str = rule_dict.get("to", None)
        if from_str is None:
            raise ValueError("employee-rate-overrides rule missing 'from' date")
        self.from_date = datetime.strptime(from_str, "%m/%d/%Y").replace(hour=0, minute=0, second=0)
        self.to_date = datetime.strptime(to_str, "%m/%d/%Y").replace(hour=23, minute=59, second=59) if to_str else None
        self.bill_as = rule_dict["bill-as"]

    def applies(self, work_date):
        if work_date is None:
            return False
        dt = work_date if isinstance(work_date, datetime) else datetime(work_date.year, work_date.month, work_date.day)
        if dt < self.from_date:
            return False
        if self.to_date is not None and dt > self.to_date:
            return False
        return True


class ConfigSettings:
    def __init__(self, config_data, regex_enabled_cli_flag):
        self.project_map = config_data["project-map"]
        self.position_map = config_data["position-map"]
        self.charge_rates = config_data["charge-rates"]

        if regex_enabled_cli_flag:
            self.regex_enabled = True
        elif "use-regex" in config_data:
            self.regex_enabled = config_data["use-regex"]
        else:
            self.regex_enabled = False

        if self.regex_enabled:
            self.description_replacements = {re.compile(key):value for key,value in config_data["description-replacements"].items()}
        else:
            self.description_replacements = config_data["description-replacements"]

        self.detailed_replacements = [
            DetailedReplacement(dr) for dr in config_data.get("detailed-replacements", [])
        ]

        if "monthly-credits" not in config_data or not config_data["monthly-credits"]:
            self.monthly_credits = {}
        else:
            self.monthly_credits = config_data["monthly-credits"]

        if "comment-overrides" not in config_data or not config_data["comment-overrides"]:
            self.comment_overrides = {}
        else:
            self.comment_overrides = config_data["comment-overrides"]

        raw_overrides = config_data.get("employee-rate-overrides") or {}
        self.employee_rate_overrides = {
            employee: [EmployeeRateOverride(rule) for rule in rules]
            for employee, rules in raw_overrides.items()
        }

    def __str__(self):
        return str(self.project_map) + str(self.position_map) + str(self.charge_rates) + str(self.description_replacements) + str(self.detailed_replacements) + str(self.monthly_credits) + str(self.comment_overrides)

class Project:
    def __init__(self, name):
        self.name = name
        self.work_items = []
        self.total_hours_row = None
        self.total_charges_row = None

class DataRow:
    def __init__(self, row, row_num, column_indices):
        self._row = list(row)
        self._row_num = row_num
        self._indices = column_indices

    @property
    def row_num(self):
        return self._row_num

    @property
    def employee(self):
        val = self._row[self._indices['employee']]
        return str(val).strip() if val is not None else None
    
    @property
    def work_date(self):
        return self._row[self._indices['work_date']]
    
    @property
    def description(self):
        return self._row[self._indices['description']]
    
    @property
    def quantity(self):
        try:
            return float(self._row[self._indices['quantity']])
        except (TypeError, ValueError):
            return None
    
    @property
    def position(self):
        return self._row[self._indices['position']]
    
    @property
    def project(self):
        return self._row[self._indices['project']]
    
    @property
    def ref_key(self):
        return self._row[self._indices['ref_key']]

    def with_description(self, description):
        new_row = list(self._row)
        new_row[self._indices['description']] = description
        return DataRow(new_row, self._row_num, self._indices)

WorkItem = namedtuple("WorkItem", ["date", "hours", "description", "position"])
WorkMonth = namedtuple("WorkMonth", ["month", "projects"])

def parse_args():
    parser = argparse.ArgumentParser(
        description="Generate a support report spreadsheet using a given yml configuration file and input spreadsheet containing support ticket data.",
        formatter_class=argparse.RawDescriptionHelpFormatter
    )

    parser.add_argument(
        "input_spreadsheet",
        type=str,
        metavar="spreadsheet.xlsx",
        help="Path to the input spreadsheet containing the support ticket data."
    )

    parser.add_argument(
        "config_file",
        type=str,
        metavar="config.yml",
        help="A yaml configuration file that maps values from the input spreadsheet to the output spreadsheet."
    )

    parser.add_argument(
        "output_file",
        type=str,
        metavar="output.xlsx",
        help="The output xlsx file."
    )

    parser.add_argument(
        "-e",
        action="store_true",
        help="Enable regex in the description-replacements config table. i.e.: description-replacement: 'AEROACSE-([0-9]+):AERO-${1}', input: 'AEROACSE-833', output: 'AERO-833'"
    )

    return parser.parse_args()

def iter_skip(itr, count=1):

    for i in range(count):
        try:
            next(itr)
        except StopIteration:
            return (_ for _ in [])

    return itr

def read_config(config_file, regex_enabled):
    with open(config_file, 'r') as file:
        config_data = yaml.safe_load(file)
    return ConfigSettings(config_data, regex_enabled)

def month_from_date(date):
    return datetime(date.year, date.month, 1)

def project_name_replaced(config, project_name):
    try:
        project_name = config.project_map[project_name]
    except KeyError:
        pass
    finally:
        return project_name

def project_with_replacements(config, data_row):
    project_name = project_name_replaced(config, data_row.project)

    return Project(project_name)

def apply_comment_override_by_reference_key(description, ref_key, comment_overrides):
    if ref_key is not None:
        ref_key_str = str(ref_key)
        if ref_key_str in comment_overrides:
            return comment_overrides[ref_key_str]
    return description

def resolve_position(config, employee, work_date, position):
    """Return billing category, checking employee-specific overrides before position-map."""
    if employee and employee in config.employee_rate_overrides:
        for override in config.employee_rate_overrides[employee]:
            if override.applies(work_date):
                return override.bill_as
    try:
        return config.position_map[position]
    except KeyError:
        return position


def work_item_with_replacements(config, data_row):
    position_name = resolve_position(config, data_row.employee, data_row.work_date, data_row.position)

    description = description_with_replacements(
        config.description_replacements,
        config.detailed_replacements,
        data_row.description,
        data_row.work_date,
        position_name,
        data_row.quantity,
        config.regex_enabled
    )

    description = apply_comment_override_by_reference_key(description, data_row.ref_key, config.comment_overrides)

    return WorkItem(data_row.work_date, data_row.quantity, description, position_name)

def substitute_groups(match, output_replacement):
    groups = (match.group(0),) + match.groups()

    def replace_token(m):
        if m.group(1):
            return m.group(1)
        elif m.group(2):
            index = int(m.group(2))
            try:
                return groups[index]
            except IndexError:
                return ''
        else:
            return m.group(0)

    return re.sub(r'\$(\$\{\d+\})|\$\{(\d+)\}', replace_token, output_replacement)

def description_with_regex_replacements(description_replacements, description):
    for key, item in description_replacements.items():
        match = key.match(description)
        if not match:
            continue
        return substitute_groups(match, item)

    return description

def description_with_replacements(
    description_replacements, detailed_replacements, description, date, position, quantity, regex_enabled
):
    if description is None:
        description = ""

    if regex_enabled:
        repl = description_with_regex_replacements(description_replacements, description)
    else:
        try:
            repl = description_replacements[description]
        except KeyError:
            repl = description

    detailed_replacer = next((d for d in detailed_replacements if d.test(date, position, quantity, repl)), None)

    if detailed_replacer is not None:
        repl = detailed_replacer.replacement

    return repl

def determine_column_indices(header_row):
    header_lower = [str(h).strip().lower() if h else '' for h in header_row]
    
    default_indices = {
        'work_date': 0,
        'employee': 1,
        'quantity': 2,
        'description': 3,
        'position': 4,
        'project': 5,
        "ref_key": 6
    }
    
    header_map = {
        'work_date': ['ALC Work Date'],
        'employee': ['Employee/Subcontractor Name', 'Employee Name', 'Employee'],
        'quantity': ['Total quantity'],
        'description': ['Name'],
        'position': ['Position'],
        'project': ['CO Object Name'],
        "ref_key": ['Reference Key']
    }
    
    column_indices = {}
    for field, possible_names in header_map.items():
        found_index = None
        for name in possible_names:
            try:
                found_index = header_lower.index(name.lower())
                break
            except ValueError:
                continue
        
        column_indices[field] = found_index if found_index is not None else default_indices[field]
        if found_index is not None:
            print(f"Found column '{field}' at index {found_index} with header '{header_row[found_index]}'")
        else:
            print(f"Column '{field}' not found in headers, using default index {default_indices[field]}")
    
    return column_indices

def group_rows_for_zero_out_processing(data_rows):
    blank_description_rows = defaultdict(list)
    zero_out_groups = defaultdict(lambda: {"positive": [], "negative": []})

    for data_row in data_rows:
        quantity = data_row.quantity
        if quantity is None or quantity == 0:
            continue

        zero_out_key = (
            data_row.work_date,
            data_row.position,
            data_row.project,
            data_row.description,
            abs(quantity)
        )
        if quantity > 0:
            zero_out_groups[zero_out_key]["positive"].append(data_row)

            if is_blank_description(data_row.description):
                blank_description_key = (
                    data_row.work_date,
                    data_row.position,
                    data_row.project,
                    quantity
                )
                blank_description_rows[blank_description_key].append(data_row)
        else:
            zero_out_groups[zero_out_key]["negative"].append(data_row)

    return zero_out_groups, blank_description_rows

def is_blank_description(description):
    return description is None or (isinstance(description, str) and description.strip() == "")

def find_zero_out_rows_to_remove(zero_out_groups):
    rows_to_remove = set()
    zero_out_matches = []

    for zero_out_key, grouped_entries in zero_out_groups.items():
        pair_count = min(len(grouped_entries["positive"]), len(grouped_entries["negative"]))
        if pair_count == 0:
            continue

        zero_out_matches.append((zero_out_key, pair_count))
        for pair_index in range(pair_count):
            positive_entry = grouped_entries["positive"][pair_index]
            negative_entry = grouped_entries["negative"][pair_index]
            rows_to_remove.add(positive_entry.row_num)
            rows_to_remove.add(negative_entry.row_num)

    return rows_to_remove, zero_out_matches

def restore_descriptions_lost_to_zero_out(zero_out_matches, blank_description_rows, rows_to_remove, data_rows_by_row_num):
    for zero_out_key, pair_count in zero_out_matches:
        work_date, position, project, description, quantity = zero_out_key
        if is_blank_description(description):
            continue

        blank_key = (work_date, position, project, quantity)
        blank_candidates = blank_description_rows.get(blank_key, [])

        for _ in range(pair_count):
            blank_entry = next(
                (candidate for candidate in blank_candidates if candidate.row_num not in rows_to_remove),
                None
            )
            if blank_entry is None:
                break

            blank_candidates.remove(blank_entry)
            data_rows_by_row_num[blank_entry.row_num] = blank_entry.with_description(description)

def preprocess_input_rows(data_rows):
    data_rows_by_row_num = {data_row.row_num: data_row for data_row in data_rows}
    zero_out_groups, blank_description_rows = group_rows_for_zero_out_processing(data_rows)
    rows_to_remove, zero_out_matches = find_zero_out_rows_to_remove(zero_out_groups)
    print("Identified {} pairs of rows to zero out, affecting {} total rows".format(len(zero_out_matches), len(rows_to_remove)))
    print("""Zero out matches (work_date, position, project, description, quantity) and pair counts:""")
    for zero_out_key, pair_count in zero_out_matches:
        print("  {}: {}".format(zero_out_key, pair_count))
    restore_descriptions_lost_to_zero_out(
        zero_out_matches,
        blank_description_rows,
        rows_to_remove,
        data_rows_by_row_num
    )

    return [
        data_rows_by_row_num[data_row.row_num]
        for data_row in data_rows
        if data_row.row_num not in rows_to_remove
    ]

def read_input(input_spreadsheet, config):
    wb = load_workbook(input_spreadsheet)
    ws = wb.active
    iter = ws.iter_rows(values_only=True)

    header_row = next(iter, None)
    if header_row is None:
        raise ValueError("Input spreadsheet is empty")
    
    column_indices = determine_column_indices(header_row)
    data_rows = [DataRow(row, row_num, column_indices) for row_num, row in enumerate(iter, start=2)]
    data_rows = preprocess_input_rows(data_rows)

    projects = {}
    work_months = {}
    for data_row in data_rows:
        if not data_row.work_date:
            print("WARNING: skipped row {} because there was no Work Date".format(str(data_row.row_num)))
            continue
        if not data_row.quantity:
            print("WARNING: skipped row {} because there was no Quantity".format(str(data_row.row_num)))
            continue
        if not data_row.position:
            print("WARNING: skipped row {} because there was no Position".format(str(data_row.row_num)))
            continue
        if not data_row.project:
            print("WARNING: skipped row {} because there was no Project".format(str(data_row.row_num)))
            continue
        if not data_row.project.casefold() in (project_name.casefold() for project_name in config.project_map.keys()):
            print("WARNING: skipped row {} because the project is not included in the config file".format(str(data_row.row_num)))
            continue

        month = month_from_date(data_row.work_date)
        month_project_name_tuple = (month, project_name_replaced(config, data_row.project))

        try:
            work_month = work_months[month]
        except KeyError:
            work_month = WorkMonth(month, {})
            work_months[month] = work_month

        try:
            project = projects[month_project_name_tuple]
        except KeyError:
            project = project_with_replacements(config, data_row)
            projects[month_project_name_tuple] = project
            work_month.projects[project.name] = project

        work_item = work_item_with_replacements(config, data_row)
        project.work_items.append(work_item)

    position_names = list(config.charge_rates.keys())
    project_names = []
    for project_name in config.project_map.values():
        if project_name in project_names:
            continue
        project_names.append(project_name)
    sorted_work_months = list(work_months[key] for key in sorted(work_months.keys()))
    for work_month in sorted_work_months:
        for project in work_month.projects.values():
            project.work_items = sorted(project.work_items, key=lambda work_item: work_item.date)

    return sorted_work_months, position_names, project_names

def get_project_summary_worksheet_name(project_name):
    ws_name = "Summary - {}".format(project_name)
    return ws_name[:31]

def init_worksheets(workbook, project_names, work_months):
    workbook.add_worksheet("Summary")

    for project_name in project_names:
        workbook.add_worksheet(get_project_summary_worksheet_name(project_name))

    for work_month in work_months:
        workbook.add_worksheet(work_month.month.strftime('%b %Y'))

def get_sorted_positions(config_defined_positions, work_items):
    unmapped_positions = set()
    for work_item in work_items:
        unmapped_positions.add(work_item.position)
    unmapped_positions -= set(config_defined_positions)

    return config_defined_positions + sorted(list(unmapped_positions))

def add_project_to_worksheet(ws, current_row, project, config_defined_positions, cell_formats):
    position_names = get_sorted_positions(config_defined_positions, project.work_items)

    ws.write(current_row, 0, "Item/Task", cell_formats["bold_gray_bg"])
    for i, position in enumerate(position_names):
        ws.write(current_row, i + 1, position, cell_formats["bold_gray_bg"])
    ws.write(current_row, len(position_names) + 1, "Descriptions", cell_formats["bold_gray_bg"])
    current_row += 1

    ws.write(current_row, 0, project.name, cell_formats["bold_yellow_bg"])
    for i in range(1, len(position_names) + 2):
        ws.write(current_row, i, "", cell_formats["bold_yellow_bg"])
    current_row += 1

    for work_item in project.work_items:
        for i, position in enumerate(position_names):
            if position == work_item.position:
                ws.write_number(current_row, i + 1, work_item.hours, cell_formats["borders"])
            else:
                ws.write(current_row, i + 1, "", cell_formats["borders"])
        ws.write(current_row, len(position_names) + 1, work_item.description)
        current_row += 1

    project.total_hours_row = current_row
    ws.write(current_row, 0, "Total hours:", cell_formats["bold"])
    for i in range(1, len(position_names) + 1):
        total_hours_formula = safe_excel_sum_formula("=SUM({}:{})".format(xl_rowcol_to_cell(current_row - len(project.work_items), i), xl_rowcol_to_cell(current_row - 1, i)))
        ws.write_formula(current_row, i, total_hours_formula, cell_formats["borders"], '')
    current_row += 1

    project.total_charges_row = current_row
    ws.write(current_row, 0, "Total Subtask ($):", cell_formats["bold"])

    return current_row, position_names

def get_all_total_hours_cells_for_position(position, work_month, project_names):
    total_project_hour_cells = []
    current_row = 5
    for project_name in project_names:
        try:
            project = work_month.projects[project_name]
        except KeyError:
            continue

        current_row += len(project.work_items)

        try:
            position_index = get_sorted_positions(position_names, project.work_items).index(position)
            total_project_hour_cells.append(xl_rowcol_to_cell(current_row, position_index + 1))
        except ValueError:
            pass

        current_row += 5

    return total_project_hour_cells

def write_total_subtask_formula(ws, num_positions, total_subtask_row, charge_rates_row, cell_formats):
    total_subtask_formula = "="

    for i in range(1, num_positions + 1):
        total_subtask_formula += "{}*{}".format(xl_rowcol_to_cell(total_subtask_row - 1, i), xl_rowcol_to_cell(charge_rates_row, i))
        total_subtask_formula += " + "

    total_subtask_formula = total_subtask_formula[:-3]

    ws.write_formula(total_subtask_row, 1, total_subtask_formula, cell_formats["gray_bg_currency"], '')

def adjust_column_widths_for_worksheet(ws):
    ws.autofit()
    for col_num in ws.col_info:
        width = ws.col_info[col_num][0]
        cell_format = ws.col_info[col_num][1]
        if width < MIN_COLUMN_WIDTH:
            width = MIN_COLUMN_WIDTH
        ws.set_column(col_num, col_num, width, cell_format)

def add_summary_to_monthly_worksheet(ws, current_row, work_month, charge_rates, position_names, project_names, cell_formats):
    ws.write(current_row + 1, 0, "Total Hours")
    ws.write(current_row + 2, 0, "Labour rate ($/hr)")
    ws.write(current_row + 3, 0, "Total Labour $")
    ws.write(current_row + 5, 0, "Grand Total $", cell_formats["bold"])

    for i, position in enumerate(position_names):
        total_project_hours_cells = get_all_total_hours_cells_for_position(position, work_month, project_names)

        summary_row = current_row

        ws.write(summary_row, i + 1, position, cell_formats["bold_gray_bg"])
        summary_row += 1

        ws.write_formula(summary_row, i + 1, safe_excel_sum_formula("=SUM({})".format(",".join(total_project_hours_cells))), cell_formats["borders"], '')
        summary_row += 1

        try:
            rate = float(charge_rates[position])
        except KeyError:
            rate = 0
        ws.write_number(summary_row, i + 1, rate, cell_formats["borders_currency_gray_bg"])
        summary_row += 1

        total_labour_formula = "={}*{}".format(xl_rowcol_to_cell(summary_row - 2, i + 1), xl_rowcol_to_cell(summary_row - 1, i + 1))
        ws.write_formula(summary_row, i + 1, total_labour_formula, cell_formats["borders_currency"], '')

    summary_row = current_row + 5
    grand_total_formula = safe_excel_sum_formula("=SUM({}:{})".format(xl_rowcol_to_cell(summary_row - 2, 1), xl_rowcol_to_cell(summary_row - 2, len(position_names))))
    ws.write_formula(summary_row, 1, grand_total_formula, cell_formats["bold_currency"], '')

def merge_cells(worksheet, start_row, start_col, end_row, end_col, text, format):
    if start_row == end_row and start_col == end_col:
        worksheet.write(start_row, start_col, text, format)
    else:
        worksheet.merge_range(start_row, start_col, end_row, end_col, text, format)

def create_worksheet_for_month(ws, config_defined_positions, work_month, charge_rates, project_names, cell_formats):
    ws.set_tab_color("yellow")

    current_row = 3
    project_to_total_subtask_row_map = {}
    unmapped_positions_used_in_month = set()
    for project_name in project_names:
        try:
            project = work_month.projects[project_name]
        except KeyError:
            continue
        current_row, position_names_for_project = add_project_to_worksheet(ws, current_row, project, config_defined_positions, cell_formats)
        project_to_total_subtask_row_map[project] = current_row
        for position in position_names_for_project:
            if position not in config_defined_positions:
                unmapped_positions_used_in_month.add(position)
        current_row += 2

    position_names_for_summary = config_defined_positions + sorted(list(unmapped_positions_used_in_month))
    merge_cells(ws, 0, 0, 0, len(position_names_for_summary) + 1, "Detailed Labour", cell_formats["bold_centered"])
    merge_cells(ws, 2, 0, 2, len(position_names_for_summary) + 1, "Category & Hours", cell_formats["bold_gray_bg_centered"])
    merge_cells(ws, current_row, 0, current_row, len(position_names_for_summary) + 1, "Summary", cell_formats["bold_centered"])
    current_row += 1

    add_summary_to_monthly_worksheet(ws, current_row, work_month, charge_rates, position_names_for_summary, project_names, cell_formats)

    for project, row in project_to_total_subtask_row_map.items():
        num_positions = len(get_sorted_positions(config_defined_positions, project.work_items))
        write_total_subtask_formula(ws, num_positions, row, current_row + 2, cell_formats)

    adjust_column_widths_for_worksheet(ws)

def create_summary_worksheet(ws, work_months, project_names, config_defined_positions, cell_formats):
    current_row = 1

    merge_cells(ws, current_row, 1, current_row, len(work_months), "Total Labour Hours", cell_formats["bold_gray_bg_centered"])
    current_row += 1

    ws.write(current_row, 0, "Service", cell_formats["bold_borders"])
    for i, work_month in enumerate(work_months):
        ws.write(current_row, i + 1, work_month.month.strftime('%b-%y'), cell_formats["bold_borders"])
    ws.write(current_row, len(work_months) + 1, "Total", cell_formats["bold_borders"])
    current_row += 1

    for project_name in project_names:
        ws.write(current_row, 0, project_name, cell_formats["borders"])
        for i, work_month in enumerate(work_months):
            try:
                project = work_month.projects[project_name]
            except KeyError:
                ws.write(current_row, i + 1, 0, cell_formats["borders"])
                continue
            total_labour_time_for_project_for_month_formula = safe_excel_sum_formula("=SUM('{}'!{}:{})".format(
                work_month.month.strftime('%b %Y'),
                xl_rowcol_to_cell(project.total_hours_row, 1),
                xl_rowcol_to_cell(project.total_hours_row, len(get_sorted_positions(config_defined_positions, project.work_items)))
            ))
            ws.write_formula(current_row, i + 1, total_labour_time_for_project_for_month_formula, cell_formats["borders"], '')
        total_labour_time_for_project_formula = safe_excel_sum_formula("=SUM({}:{})".format(
            xl_rowcol_to_cell(current_row, 1),
            xl_rowcol_to_cell(current_row, len(work_months))
        ))
        ws.write_formula(current_row, len(work_months) + 1, total_labour_time_for_project_formula, cell_formats["borders"], '')
        current_row += 1

    ws.write(current_row, 0, "Total:", cell_formats["bold_green_bg_borders"])
    for i in range(1, len(work_months) + 2):
        total_labour_time_for_month_formula = safe_excel_sum_formula("=SUM({}:{})".format(
            xl_rowcol_to_cell(current_row - len(project_names), i),
            xl_rowcol_to_cell(current_row - 1, i)
        ))
        ws.write_formula(current_row, i, total_labour_time_for_month_formula, cell_formats["bold_green_bg_borders"], '')

    current_row += 3

    merge_cells(ws, current_row, 1, current_row, len(work_months), "Total Charges", cell_formats["bold_gray_bg_centered"])
    current_row += 1

    ws.write(current_row, 0, "Service", cell_formats["bold_borders"])
    for i, work_month in enumerate(work_months):
        ws.write(current_row, i + 1, work_month.month.strftime('%b-%y'), cell_formats["bold_borders"])
    ws.write(current_row, len(work_months) + 1, "Total", cell_formats["bold_borders"])
    current_row += 1

    for project_name in project_names:
        ws.write(current_row, 0, project_name, cell_formats["borders"])
        for i, work_month in enumerate(work_months):
            try:
                project = work_month.projects[project_name]
            except KeyError:
                ws.write(current_row, i + 1, 0, cell_formats["borders_currency"])
                continue
            total_charges_for_project_for_month_formula = "'{}'!{}".format(
                work_month.month.strftime('%b %Y'),
                xl_rowcol_to_cell(project.total_charges_row, 1)
            )
            ws.write_formula(current_row, i + 1, total_charges_for_project_for_month_formula, cell_formats["borders_currency"], '')
        total_charges_for_project_formula = safe_excel_sum_formula("=SUM({}:{})".format(
            xl_rowcol_to_cell(current_row, 1),
            xl_rowcol_to_cell(current_row, len(work_months))
        ))
        ws.write_formula(current_row, len(work_months) + 1, total_charges_for_project_formula, cell_formats["borders_currency"], '')
        current_row += 1

    ws.write(current_row, 0, "Total:", cell_formats["bold_green_bg_borders"])
    for i in range(1, len(work_months) + 2):
        total_charges_for_month_formula = safe_excel_sum_formula("=SUM({}:{})".format(
            xl_rowcol_to_cell(current_row - len(project_names), i),
            xl_rowcol_to_cell(current_row - 1, i)
        ))
        ws.write_formula(current_row, i, total_charges_for_month_formula, cell_formats["bold_green_bg_borders_currency"], '')
    current_row += 1

    merge_cells(ws, current_row, 0, current_row, len(work_months) + 1, "Balance", cell_formats["bold_gray_bg_centered"])
    current_row += 1

    for i, work_month in enumerate(work_months):
        ws.write(current_row, i + 1, work_month.month.strftime('%b-%y'), cell_formats["bold_borders"])
    ws.write(current_row, len(work_months) + 1, "Total", cell_formats["bold_borders"])
    current_row += 1

    ws.write(current_row, 0, "Credit", cell_formats["borders"])
    for i, work_month in enumerate(work_months):
        try:
            credit_for_month = float(config.monthly_credits[work_month.month.strftime('%m-%Y')])
        except (KeyError, ValueError):
            credit_for_month = 0
        ws.write(current_row, i + 1, credit_for_month, cell_formats["borders_currency"])
    total_credits_formula = safe_excel_sum_formula("=SUM({}:{})".format(
        xl_rowcol_to_cell(current_row, 1),
        xl_rowcol_to_cell(current_row, len(work_months))
    ))
    ws.write_formula(current_row, len(work_months) + 1, total_credits_formula, cell_formats["borders_currency"], '')
    current_row += 1

    ws.write(current_row, 0, "% Spent", cell_formats["borders"])
    for i, work_month in enumerate(work_months):
        percent_spent_formula = safe_excel_sum_formula("=SUM({}:{})/(SUM({}:{}))".format(
            xl_rowcol_to_cell(current_row - 4, 1),
            xl_rowcol_to_cell(current_row - 4, i + 1),
            xl_rowcol_to_cell(current_row - 1, 1),
            xl_rowcol_to_cell(current_row - 1, i + 1)
        ))
        ws.write_formula(current_row, i + 1, percent_spent_formula, cell_formats["borders_percent"], '')
    ws.write_formula(current_row, len(work_months) + 1, "={}".format(xl_rowcol_to_cell(current_row, len(work_months))), cell_formats["borders_percent"], '')
    current_row += 1

    ws.write(current_row, 0, "Remaining Balance", cell_formats["borders"])
    for i, work_month in enumerate(work_months):
        remaining_balance_formula = safe_excel_sum_formula("=SUM({}:{})-SUM({}:{})".format(
            xl_rowcol_to_cell(current_row - 2, 1),
            xl_rowcol_to_cell(current_row - 2, i + 1),
            xl_rowcol_to_cell(current_row - 5, 1),
            xl_rowcol_to_cell(current_row - 5, i + 1)
        ))
        ws.write_formula(current_row, i + 1, remaining_balance_formula, cell_formats["borders_currency"], '')
    ws.write_formula(current_row, len(work_months) + 1, "={}".format(xl_rowcol_to_cell(current_row, len(work_months))), cell_formats["borders_currency"], '')

    adjust_column_widths_for_worksheet(ws)

def write_labour_rates_breakdown(ws, position_names, charge_rates, cell_formats):
    current_row = 0
    labour_category_column = len(position_names) * 2 + 3
    labour_rate_column = len(position_names) * 2 + 4

    ws.write(current_row, labour_category_column, "Labour Category", cell_formats["bold_gray_bg"])
    ws.write(current_row, labour_rate_column, "T&M Labour Rate", cell_formats["bold_gray_bg"])
    current_row += 1

    for position in position_names:
        ws.write(current_row, labour_category_column, position)
        rate = float(charge_rates[position])
        ws.write(current_row, labour_rate_column, rate, cell_formats["currency"])
        current_row += 1

    return labour_rate_column

def row_format(current_row, cell_formats, bold=False, currency=False):
    format = ""

    if bold:
        format += "bold_"

    if current_row % 2 == 0:
        format += "light_gray_stripe"
    else:
        format += "dark_gray_stripe"

    if currency:
        format += "_currency"

    return cell_formats[format]

def safe_excel_sum_formula(formula):
    formula = formula.upper()
    formula = formula.replace("SUMIF()", "SUMIF(0)")
    formula = formula.replace("SUM()", "SUM(0)")
    return formula

def create_project_summary_worksheet(ws, work_months, project_name, config_defined_positions, charge_rates, cell_formats):
    current_row = 0

    labour_rate_column = write_labour_rates_breakdown(ws, config_defined_positions, charge_rates, cell_formats)
    total_dollars_spent_column = labour_rate_column - 3

    ws.write(current_row, 0, "Row Labels", cell_formats["bold_dark_gray_bg_white_font"])
    for i, position_name in enumerate(config_defined_positions):
        ws.write(current_row, i + 1, "Sum of T&M Hours {}".format(position_name), cell_formats["bold_dark_gray_bg_white_font"])
    for i, position_name in enumerate(config_defined_positions):
        ws.write(current_row, i + len(config_defined_positions) + 1, "Sum of T&M Dollars {}".format(position_name), cell_formats["bold_dark_gray_bg_white_font"])
    ws.write(current_row, len(config_defined_positions) * 2 + 1, "Total Dollars Spent", cell_formats["bold_dark_gray_bg_white_font"])
    current_row += 1

    total_for_month_rows = []
    for work_month in work_months:
        monthly_worksheet_name = work_month.month.strftime('%b %Y')
        try:
            project = work_month.projects[project_name]
        except KeyError:
            continue

        ordered_work_item_descriptions = []
        all_work_item_descriptions = set()
        for work_item in project.work_items:
            if work_item.description not in all_work_item_descriptions:
                all_work_item_descriptions.add(work_item.description)
                ordered_work_item_descriptions.append(work_item.description)

        position_names_for_project = get_sorted_positions(config_defined_positions, project.work_items)

        for i, work_item_description in enumerate(ordered_work_item_descriptions):
            current_row_format = row_format(current_row, cell_formats)
            current_row_currency_format = row_format(current_row, cell_formats, currency=True)
            ws.write(current_row, 0, work_item_description, current_row_format)

            for i in range(1, len(config_defined_positions) + 1):
                labour_hours_for_position_and_work_description_formula = safe_excel_sum_formula("=SUMIF('{monthly_worksheet}'!{0}:{1}, \"=\"&{2}, '{monthly_worksheet}'!{3}:{4})".format(
                    xl_rowcol_to_cell(project.total_charges_row - len(project.work_items) - 1, len(position_names_for_project) + 1),
                    xl_rowcol_to_cell(project.total_charges_row - 2, len(position_names_for_project) + 1),
                    xl_rowcol_to_cell(current_row, 0),
                    xl_rowcol_to_cell(project.total_charges_row - len(project.work_items) - 1, i),
                    xl_rowcol_to_cell(project.total_charges_row - 2, i),
                    monthly_worksheet=monthly_worksheet_name
                ))
                ws.write_formula(current_row, i, labour_hours_for_position_and_work_description_formula, current_row_format, '')

            for i in range(1, len(config_defined_positions) + 1):
                labour_hours_for_position_and_work_description_formula = "={}*{}".format(
                    xl_rowcol_to_cell(current_row, i),
                    xl_rowcol_to_cell(i, labour_rate_column)
                )
                ws.write_formula(current_row, i + len(config_defined_positions), labour_hours_for_position_and_work_description_formula, current_row_currency_format, '')

            total_dollars_spent_formula = safe_excel_sum_formula("=SUM({}:{})".format(
                xl_rowcol_to_cell(current_row, total_dollars_spent_column - len(config_defined_positions)),
                xl_rowcol_to_cell(current_row, total_dollars_spent_column - 1)
            ))
            ws.write_formula(current_row, labour_rate_column - 3, total_dollars_spent_formula, current_row_currency_format, '')

            current_row += 1

        current_row_format = row_format(current_row, cell_formats, bold=True)
        current_row_currency_format = row_format(current_row, cell_formats, bold=True, currency=True)

        total_for_month_rows.append(current_row)
        ws.write(current_row, 0, "{} Total".format(monthly_worksheet_name), current_row_format)

        for i in range(1, len(config_defined_positions) + 1):
            monthly_hours_total_formula = safe_excel_sum_formula("=SUM({}:{})".format(
                xl_rowcol_to_cell(current_row - len(ordered_work_item_descriptions), i),
                xl_rowcol_to_cell(current_row - 1, i)
            ))
            ws.write_formula(current_row, i, monthly_hours_total_formula, current_row_format, '')

        for i in range(1, len(config_defined_positions) + 1):
            monthly_hours_total_formula = safe_excel_sum_formula("=SUM({}:{})".format(
                xl_rowcol_to_cell(current_row - len(ordered_work_item_descriptions), i + len(config_defined_positions)),
                xl_rowcol_to_cell(current_row - 1, i + len(config_defined_positions))
            ))
            ws.write_formula(current_row, i + len(config_defined_positions), monthly_hours_total_formula, current_row_currency_format, '')

        total_dollars_spent_formula = safe_excel_sum_formula("=SUM({}:{})".format(
            xl_rowcol_to_cell(current_row, total_dollars_spent_column - len(config_defined_positions)),
            xl_rowcol_to_cell(current_row, total_dollars_spent_column - 1)
        ))
        ws.write_formula(current_row, labour_rate_column - 3, total_dollars_spent_formula, current_row_currency_format, '')

        current_row += 1

    current_row_format = cell_formats["bold_dark_gray_bg_white_font"]
    current_row_currency_format = cell_formats["bold_dark_gray_bg_white_font_currency"]
    ws.write(current_row, 0, "Grand Total", current_row_format)

    for i in range(1, len(config_defined_positions) + 1):
        cells_to_sum = []
        for row in total_for_month_rows:
            cells_to_sum.append(xl_rowcol_to_cell(row, i))
        grand_total_formula = safe_excel_sum_formula("=SUM({})".format(",".join(cells_to_sum)))
        ws.write_formula(current_row, i, grand_total_formula, current_row_format, '')

    for i in range(1, len(config_defined_positions) + 1):
        cells_to_sum = []
        for row in total_for_month_rows:
            cells_to_sum.append(xl_rowcol_to_cell(row, i + len(config_defined_positions)))
        grand_total_formula = safe_excel_sum_formula("=SUM({})".format(",".join(cells_to_sum)))
        ws.write_formula(current_row, i + len(config_defined_positions), grand_total_formula, current_row_currency_format, '')

    cells_to_sum = []
    for row in total_for_month_rows:
        cells_to_sum.append(xl_rowcol_to_cell(row, i + len(config_defined_positions) + 1))
    grand_total_formula = safe_excel_sum_formula("=SUM({})".format(",".join(cells_to_sum)))
    ws.write_formula(current_row, total_dollars_spent_column, grand_total_formula, current_row_currency_format, '')

    adjust_column_widths_for_worksheet(ws)

def generate_spreadsheet(charge_rates, work_months, config_defined_positions, project_names, output_file):
    workbook  = Workbook(output_file)
    currency_format = "[$$-1009]#,##0.00;-[$$-1009]#,##0.00"
    cell_formats = {
        "bold": workbook.add_format({'bold': True}),
        "bold_currency": workbook.add_format({'bold': True, 'num_format': currency_format}),
        "bold_centered": workbook.add_format({'bold': True, 'align': 'center'}),
        "bold_gray_bg": workbook.add_format({'bold': True, 'bg_color': '#dddddd'}),
        "bold_gray_bg_centered": workbook.add_format({'bold': True, 'bg_color': '#dddddd', 'align': 'center'}),
        "gray_bg": workbook.add_format({'bg_color': '#dddddd'}),
        "gray_bg_currency": workbook.add_format({'bg_color': '#dddddd', 'num_format': currency_format}),
        "bold_yellow_bg": workbook.add_format({'bold': True, 'bg_color': '#ffffd7'}),
        "bold_green_bg_borders": workbook.add_format({'bold': True, 'bg_color': '#dde8cb', 'border': 1}),
        "bold_green_bg_borders_currency": workbook.add_format({'bold': True, 'bg_color': '#dde8cb', 'border': 1, 'num_format': currency_format}),
        "borders": workbook.add_format({'border': 1}),
        "borders_currency": workbook.add_format({'border': 1, 'num_format': currency_format}),
        "borders_currency_gray_bg": workbook.add_format({'border': 1, 'num_format': currency_format, 'bg_color': '#dddddd'}),
        "borders_percent": workbook.add_format({'border': 1, 'num_format': "0.00%"}),
        "bold_borders": workbook.add_format({'bold': True, 'border': 1}),
        "bold_dark_gray_bg_white_font": workbook.add_format({'bold': True, 'bg_color': '#666666', 'font_color': '#ffffff'}),
        "bold_dark_gray_bg_white_font_currency": workbook.add_format({'bold': True, 'bg_color': '#666666', 'font_color': '#ffffff', 'num_format': currency_format}),
        "light_gray_stripe": workbook.add_format({'bg_color': '#cccccc'}),
        "dark_gray_stripe": workbook.add_format({'bg_color': '#999999'}),
        "light_gray_stripe_currency": workbook.add_format({'bg_color': '#cccccc', 'num_format': currency_format}),
        "dark_gray_stripe_currency": workbook.add_format({'bg_color': '#999999', 'num_format': currency_format}),
        "bold_light_gray_stripe": workbook.add_format({'bg_color': '#cccccc', 'bold': True}),
        "bold_dark_gray_stripe": workbook.add_format({'bg_color': '#999999', 'bold': True}),
        "bold_light_gray_stripe_currency": workbook.add_format({'bg_color': '#cccccc', 'bold': True, 'num_format': currency_format}),
        "bold_dark_gray_stripe_currency": workbook.add_format({'bg_color': '#999999', 'bold': True, 'num_format': currency_format}),
        "currency": workbook.add_format({'num_format': currency_format})
    }

    init_worksheets(workbook, project_names, work_months)

    for work_month in work_months:
        create_worksheet_for_month(workbook.get_worksheet_by_name(work_month.month.strftime('%b %Y')), config_defined_positions, work_month, charge_rates, project_names, cell_formats)

    create_summary_worksheet(workbook.get_worksheet_by_name("Summary"), work_months, project_names, config_defined_positions, cell_formats)

    for project_name in project_names:
        create_project_summary_worksheet(
            workbook.get_worksheet_by_name(get_project_summary_worksheet_name(project_name)),
            work_months,
            project_name,
            config_defined_positions,
            charge_rates,
            cell_formats
        )

    workbook.close()

if __name__ == '__main__':
    args = parse_args()

    try:
        config = read_config(args.config_file, args.e)
    except:
        print("An error occurred while reading the yaml configuration file. It may be formatted incorrectly.", file=sys.stderr)
        raise

    try:
        work_months, position_names, project_names = read_input(args.input_spreadsheet, config)
    except:
        print("An error occurred while reading the input spreadsheet file.", file=sys.stderr)
        raise

    generate_spreadsheet(config.charge_rates, work_months, position_names, project_names, args.output_file)
