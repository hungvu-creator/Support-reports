#!/usr/bin/env python3
###############################################################################
# Copyright 2025 Calian Ltd., Saskatoon, Canada.                              #
# All rights reserved.                                                        #
###############################################################################
import argparse
import yaml
import sys

from collections import namedtuple
from openpyxl import load_workbook
from datetime import datetime
from xlsxwriter import Workbook
from xlsxwriter.utility import xl_rowcol_to_cell

MIN_COLUMN_WIDTH = 10

class ConfigSettings:
    def __init__(self, config_data):
        self.project_map = {k.lower():v for k,v in config_data["project-map"].items()}
        self.project_map = {k.lower():v for k,v in config_data["project-map"].items()}
        self.position_map = {k.lower():v for k,v in config_data["position-map"].items()}
        self.charge_rates = {k.lower():v for k,v in config_data["charge-rates"].items()}
        self.description_replacements = {k.lower():v for k,v in config_data["description-replacements"].items()}

    def __str__(self):
        return str(self.project_map) + str(self.position_map) + str(self.charge_rates) + str(self.description_replacements)
    
class Project:
    def __init__(self, name):
        self.name = name
        self.work_items = []
        self.total_hours_row = None
        self.total_charges_row = None
    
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

    return parser.parse_args()

def read_config(config_file):
    with open(config_file, 'r') as file:
        config_data = yaml.safe_load(file)
    return ConfigSettings(config_data)

def month_from_date(date):
    return datetime(date.year, date.month, 1)

def project_name_replaced(config, project_name):
    try:
        project_name = config.project_map[project_name.lower()]
    except KeyError:
        pass
    finally:
        return project_name

def project_with_replacements(config, data_row):
    project_name = project_name_replaced(config, data_row[5])
    
    return Project(project_name)

def work_item_with_replacements(config, data_row):
    try:
        position_name = config.position_map[data_row[4].lower()]
    except KeyError:
        position_name = data_row[4]

    if not data_row[3]:
        return WorkItem(data_row[0], float(data_row[2]), "", position_name)

    try:
        description = config.description_replacements[data_row[3].lower()]
    except KeyError:
        description = data_row[3]

    return WorkItem(data_row[0], float(data_row[2]), description, position_name)

def read_input(input_spreadsheet, config):
    wb = load_workbook(input_spreadsheet)
    ws = wb.active
    iter = ws.iter_rows(values_only=True)
    next(iter)

    position_names = set()
    projects = {}
    work_months = {}
    for row in iter:
        if not row[4]:
            continue
        if not row[5].casefold() in (project_name.casefold() for project_name in config.project_map.keys()):
            continue

        month = month_from_date(row[0])
        month_project_name_tuple = (month, row[5])
        
        try:
            work_month = work_months[month]
        except KeyError:
            work_month = WorkMonth(month, {})
            work_months[month] = work_month

        try:
            project = projects[month_project_name_tuple]
        except KeyError:
            project = project_with_replacements(config, row)
            projects[month_project_name_tuple] = project
            work_month.projects[project.name] = project

        work_item = work_item_with_replacements(config, row)
        project.work_items.append(work_item)

        position_names.add(work_item.position)
    
    project_names = sorted(list(set(project_name_replaced(config, key[1]) for key in projects.keys())))
    return list(work_months.values()), sorted(list(position_names)), project_names

def add_project_to_worksheet(ws, current_row, project, position_names, cell_formats):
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
        total_hours_formula = "=SUM({}:{})".format(xl_rowcol_to_cell(current_row - len(project.work_items), i), xl_rowcol_to_cell(current_row - 1, i))
        ws.write_formula(current_row, i, total_hours_formula, cell_formats["borders"], '')
    current_row += 1

    project.total_charges_row = current_row
    ws.write(current_row, 0, "Total Subtask ($):", cell_formats["bold"])

    return current_row

def get_all_total_hours_cells_for_position(position_column, projects):
    total_project_hour_cells = []
    current_row = 5

    for project in projects:
        current_row += len(project.work_items)
        total_project_hour_cells.append(xl_rowcol_to_cell(current_row, position_column))
        current_row += 5

    return total_project_hour_cells

def write_total_subtask_formula(ws, num_positions, total_subtask_row, charge_rates_row, cell_formats):
    total_subtask_formula = "="

    for i in range(1, num_positions + 1):
        total_subtask_formula += "{}*{}".format(xl_rowcol_to_cell(total_subtask_row - 1, i), xl_rowcol_to_cell(charge_rates_row, i))
        total_subtask_formula += " + "

    total_subtask_formula = total_subtask_formula[:-3]

    ws.write_formula(total_subtask_row, 1, total_subtask_formula, cell_formats["gray_bg"], '')

def adjust_column_widths_for_worksheet(ws):
    ws.autofit()
    for col_num in ws.col_info:
        width = ws.col_info[col_num][0]
        cell_format = ws.col_info[col_num][1]
        if width < MIN_COLUMN_WIDTH:
            width = MIN_COLUMN_WIDTH
        ws.set_column(col_num, col_num, width, cell_format)

def create_worksheet_for_month(workbook, position_names, work_month, charge_rates, cell_formats):
    ws = workbook.add_worksheet(work_month.month.strftime('%b %Y'))
    ws.set_tab_color("yellow")

    ws.merge_range(0, 0, 0, len(position_names) + 1, "Detailed Labour", cell_formats["bold_centered"])
    current_row = 2

    ws.merge_range(current_row, 0, current_row, len(position_names) + 1, "Category & Hours", cell_formats["bold_gray_bg_centered"])
    current_row += 1

    total_subtask_rows = []
    for project in work_month.projects.values():
        current_row = add_project_to_worksheet(ws, current_row, project, position_names, cell_formats)
        total_subtask_rows.append(current_row)
        current_row += 2
    
    ws.merge_range(current_row, 0, current_row, len(position_names), "Summary", cell_formats["bold_centered"])
    current_row += 1

    for i, position in enumerate(position_names):
        ws.write(current_row, i + 1, position, cell_formats["bold_gray_bg"])
    current_row += 1

    ws.write(current_row, 0, "Total Hours")
    for i in range(1, len(position_names) + 1):
        total_project_hours_cells = get_all_total_hours_cells_for_position(i, work_month.projects.values())
        ws.write_formula(current_row, i, "=SUM({})".format(",".join(total_project_hours_cells)), cell_formats["borders"], '')
    current_row += 1

    ws.write(current_row, 0, "Labour rate ($/hr)")
    for i, position in enumerate(position_names):
        try:
            rate = float(charge_rates[position.lower()])
        except KeyError:
            rate = 0
        ws.write_number(current_row, i + 1, rate, cell_formats["borders"])

    for row in total_subtask_rows:
        write_total_subtask_formula(ws, len(position_names), row, current_row, cell_formats)
    current_row += 1

    ws.write(current_row, 0, "Total Labour $")
    for i in range(1, len(position_names) + 1):
        total_labour_formula = "={}*{}".format(xl_rowcol_to_cell(current_row - 2, i), xl_rowcol_to_cell(current_row - 1, i))
        ws.write_formula(current_row, i, total_labour_formula, cell_formats["borders"], '')
    current_row += 2

    ws.write(current_row, 0, "Grand Total $", cell_formats["bold"])
    grand_total_formula = "=SUM({}:{})".format(xl_rowcol_to_cell(current_row - 2, 1), xl_rowcol_to_cell(current_row - 2, len(position_names)))
    ws.write_formula(current_row, 1, grand_total_formula, cell_formats["bold"], '')

    adjust_column_widths_for_worksheet(ws)

def create_summary_worksheet(workbook, work_months, project_names, num_positions, cell_formats):
    ws = workbook.add_worksheet("Summary")
    current_row = 1

    ws.merge_range(current_row, 1, current_row, len(work_months), "Total Labour Hours", cell_formats["bold_gray_bg_centered"])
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
            total_labour_time_for_project_for_month_formula = "=SUM('{}'!{}:{})".format(
                work_month.month.strftime('%b %Y'),
                xl_rowcol_to_cell(project.total_hours_row, 1),
                xl_rowcol_to_cell(project.total_hours_row, num_positions)
            )
            ws.write_formula(current_row, i + 1, total_labour_time_for_project_for_month_formula, cell_formats["borders"], '')
        total_labour_time_for_project_formula = "=SUM({}:{})".format(
            xl_rowcol_to_cell(current_row, 1),
            xl_rowcol_to_cell(current_row, len(work_months))
        )
        ws.write_formula(current_row, len(work_months) + 1, total_labour_time_for_project_formula, cell_formats["borders"], '')
        current_row += 1

    ws.write(current_row, 0, "Total:", cell_formats["bold_green_bg_borders"])
    for i in range(1, len(work_months) + 2):
        total_labour_time_for_month_formula = "=SUM({}:{})".format(
            xl_rowcol_to_cell(current_row - len(project_names), i),
            xl_rowcol_to_cell(current_row - 1, i)
        )
        ws.write_formula(current_row, i, total_labour_time_for_month_formula, cell_formats["bold_green_bg_borders"], '')

    current_row += 3

    ws.merge_range(current_row, 1, current_row, len(work_months), "Total Charges", cell_formats["bold_gray_bg_centered"])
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
            total_charges_for_project_for_month_formula = "'{}'!{}".format(
                work_month.month.strftime('%b %Y'),
                xl_rowcol_to_cell(project.total_charges_row, 1)
            )
            ws.write_formula(current_row, i + 1, total_charges_for_project_for_month_formula, cell_formats["borders"], '')
        total_charges_for_project_formula = "=SUM({}:{})".format(
            xl_rowcol_to_cell(current_row, 1),
            xl_rowcol_to_cell(current_row, len(work_months))
        )
        ws.write_formula(current_row, len(work_months) + 1, total_charges_for_project_formula, cell_formats["borders"], '')
        current_row += 1

    ws.write(current_row, 0, "Total:", cell_formats["bold_green_bg_borders"])
    for i in range(1, len(work_months) + 2):
        total_charges_for_month_formula = "=SUM({}:{})".format(
            xl_rowcol_to_cell(current_row - len(project_names), i),
            xl_rowcol_to_cell(current_row - 1, i)
        )
        ws.write_formula(current_row, i, total_charges_for_month_formula, cell_formats["bold_green_bg_borders"], '')

    adjust_column_widths_for_worksheet(ws)

def generate_spreadsheet(charge_rates, work_months, position_names, project_names, output_file):
    workbook  = Workbook(output_file)
    cell_formats = {
        "bold": workbook.add_format({'bold': True}),
        "bold_centered": workbook.add_format({'bold': True, 'align': 'center'}),
        "bold_gray_bg": workbook.add_format({'bold': True, 'bg_color': '#dddddd'}),
        "bold_gray_bg_centered": workbook.add_format({'bold': True, 'bg_color': '#dddddd', 'align': 'center'}),
        "gray_bg": workbook.add_format({'bg_color': '#dddddd'}),
        "bold_yellow_bg": workbook.add_format({'bold': True, 'bg_color': '#ffffd7'}),
        "bold_green_bg_borders": workbook.add_format({'bold': True, 'bg_color': '#dde8cb', 'border': 1}),
        "borders": workbook.add_format({'border': 1}),
        "bold_borders": workbook.add_format({'bold': True, 'border': 1})
    }

    for work_month in work_months:
        create_worksheet_for_month(workbook, position_names, work_month, charge_rates, cell_formats)

    create_summary_worksheet(workbook, work_months, project_names, len(position_names), cell_formats)

    workbook.close()

if __name__ == '__main__':
    args = parse_args()

    try:
        config = read_config(args.config_file)
    except:
        print("An error occurred while reading the yaml configuration file. It may be formatted incorrectly.", file=sys.stderr)
        raise

    try:
        work_months, position_names, project_names = read_input(args.input_spreadsheet, config)
    except:
        print("An error occurred while reading the input spreadsheet file.", file=sys.stderr)
        raise

    generate_spreadsheet(config.charge_rates, work_months, position_names, project_names, args.output_file)