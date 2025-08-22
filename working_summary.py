
#pip install openpyxl reportlab pillow pypdf2
import os
import csv
import argparse
import subprocess
import tempfile
import math
import re
from collections import defaultdict
from openpyxl import Workbook, load_workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter
from reportlab.lib import colors
from reportlab.lib.pagesizes import letter, landscape
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer, Image as PDFImage, PageBreak
from reportlab.platypus.flowables import KeepTogether
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from PIL import Image as PILImage

# Register fonts for better typography
try:
    pdfmetrics.registerFont(TTFont('DejaVuSans', 'DejaVuSans.ttf'))
    pdfmetrics.registerFont(TTFont('DejaVuSans-Bold', 'DejaVuSans-Bold.ttf'))
except:
    print("Note: DejaVu fonts not found, using default fonts")

def parse_filename(filename):
    filename = os.path.basename(filename).replace('.csv', '')
    parts = filename.split('_')
    if 'qor_pd' in filename.lower() and len(parts) >= 3:
        return '_'.join(parts[:-2]), 'qor', 'qor', ''
    if len(parts) < 4:
        raise ValueError(f"Filename {filename} doesn't have enough parts")
    block = '_'.join(parts[1:-3])
    if block.lower().endswith(('_early', '_late')):
        block = block.rsplit('_', 1)[0]
    return block, parts[-3].lower(), parts[0].lower(), parts[-2]

def average(metrics_list, precision=3):
    if not metrics_list:
        return ["MET", "", "", "", "", "", "", "", ""]
    result = []
    for i in range(9):
        avg = sum(m[i] for m in metrics_list) / len(metrics_list)
        if i in [2, 4, 6]:
            result.append(int(round(avg)))
        else:
            result.append(round(avg, precision))
    return result

def calculate_percentage_change(new_value, old_value):
    try:
        new, old = float(new_value), float(old_value)
        diff = round(new - old, 2)
        if old == 0:
            if new == 0:
                return 0.0, 0.0, None, True
            else:
                perc = 100.0 if new > 0 else -100.0
                return diff, round(perc, 2), new > 0, True
        perc = (new - old) / old * 100
        if diff == 0.0:
            return 0.0, 0.0, None, False
        return diff, round(perc, 1), diff > 0, False
    except (ValueError, TypeError):
        return None, None, None, False

def collect_timing_data(file_list):
    data = defaultdict(lambda: defaultdict(lambda: defaultdict(lambda: defaultdict(list))))
    valid_check_types = {'floorplan', 'place', 'cts', 'route'}
    valid_stages = {'late', 'early'}
    for file in file_list:
        try:
            block, stage, check_type, path_group = parse_filename(file)
            if check_type == 'qor' or stage not in valid_stages or check_type.lower() not in valid_check_types:
                continue
            with open(file, 'r', newline='') as f:
                reader = csv.DictReader(f)
                required_fields = {'slack', 'period', 'seqdelay', 'combodelay', 'inv_bufdelay', 'invcount', 'bufcount', 'combocount', 'seqcount', 'wirelength'}
                if not reader.fieldnames or not required_fields.issubset(reader.fieldnames):
                    continue
                for row in reader:
                    try:
                        data[block][stage][check_type][path_group].append((
                            float(row['slack']),
                            float(row['period']),
                            int(row['invcount']) + int(row['bufcount']),
                            float(row['inv_bufdelay']),
                            int(row['combocount']),
                            float(row['combodelay']),
                            int(row['seqcount']),
                            float(row['seqdelay']),
                            float(row['wirelength'])
                        ))
                    except (ValueError, KeyError):
                        continue
        except Exception:
            continue
    return data

def collect_qor_data(file_list):
    qor_data = defaultdict(lambda: defaultdict(dict))
    all_stages = ['floorplan', 'place', 'cts', 'route']
    metrics = {
        'count': ['macro_count', 'sequential_count', 'combinational_count', 'buffer_count', 'latch_count', 'icg_count', 'physical_count', 'total_insts_count'],
        'area': ['sequential_area', 'macro_area', 'combinational_area', 'buffer/inverter_area', 'physical_area', 'icgs_area', 'latch_area', 'total_area'],
        'power': ['internal_power', 'switching_power', 'leakage_power', 'total_power']
    }
    for file in file_list:
        try:
            block, _, check_type, _ = parse_filename(file)
            if check_type != 'qor':
                continue
            with open(file, 'r', newline='') as f:
                reader = csv.reader(f)
                next(reader, None)
                for row in reader:
                    if len(row) < 2:
                        continue
                    metric, value = row[0], row[1]
                    for stage in all_stages:
                        prefix = f"{stage}_"
                        if metric.lower().startswith(prefix.lower()):
                            metric_name = metric[len(prefix):]
                            if metric_name == 'power(Internal/switching/leakage/total)':
                                try:
                                    internal, switching, leakage, total = value.split('/')
                                    qor_data[block][stage]['internal_power'] = internal
                                    qor_data[block][stage]['switching_power'] = switching
                                    qor_data[block][stage]['leakage_power'] = leakage
                                    qor_data[block][stage]['total_power'] = total
                                except ValueError:
                                    continue
                            else:
                                qor_data[block][stage][metric_name] = value
        except Exception:
            continue
    return qor_data, metrics['area'], metrics['count'], metrics['power']

def collect_gifs(snapshots_dir):
    valid_stages = {'floorplan', 'place', 'cts', 'route'}
    gif_files = defaultdict(lambda: defaultdict(list))
    if not os.path.exists(snapshots_dir):
        print(f"Snapshots directory not found: {snapshots_dir}")
        return gif_files
    for root, dirs, files in os.walk(snapshots_dir):
        folder_name = os.path.basename(root).lower()
        if folder_name in valid_stages:
            for file in files:
                if file.lower().endswith(('.gif', '.png', '.jpg', '.jpeg')):
                    if 'congestion' in file.lower():
                        gif_files[folder_name]['congestion'].append(os.path.join(root, file))
                    elif 'density' in file.lower():
                        gif_files[folder_name]['density'].append(os.path.join(root, file))
    return gif_files

def append_row(ws, row):
    ws.append(row)
    for col_num, cell_value in enumerate(row, start=1):
        if '\n' in str(cell_value):
            cell = ws.cell(row=ws.max_row, column=col_num)
            cell.alignment = Alignment(wrapText=True)

def write_summary(timing_data, qor_data, area_metrics, count_metrics, power_metrics, output_file, snapshots_dir, run_dir):
    all_stages = ['floorplan', 'place', 'cts', 'route']
    timing_stages = ['late', 'early']
    timing_metrics = [
        'slack', 'period',
        'inv_bufcount', 'inv_bufdelay (% of period)',
        'combo_count', 'combodelay (% of period)',
        'seq_count', 'seqdelay (% of period)',
        'wirelength'
    ]
    path_groups = sorted(set(
        pg
        for block in timing_data
        for stage in timing_data[block]
        for ct in timing_data[block][stage]
        for pg in timing_data[block][stage][ct].keys()
    ) or ['In2Reg', 'Reg2ClkGate', 'Reg2Mem', 'Reg2Reg', 'Mem2Reg', 'Reg2Out', 'In2Out'])
    
    def write_metrics_section(ws, section, metrics, qor_stages, block, is_power=False):
        append_row(ws, [section])
        append_row(ws, ["", ""] + [s for s1 in qor_stages for s in [s1] + [""]*1])
        for metric_idx, metric in enumerate(metrics):
            row = ["", metric.replace('_', '/') if not is_power else metric]
            for stage in qor_stages:
                if not is_power:
                    value = qor_data[block][stage].get(metric, '')
                else:
                    value = qor_data[block][stage].get(metric, '')
                    value = value if value else ''
                row.extend([value, ""])
            append_row(ws, row)
        append_row(ws, [])
    
    def write_summary_section(ws, section, metrics, qor_stages, block, is_power=False):
        if len(qor_stages) < 2:
            return
        curr_stage, prev_stage = qor_stages[-1], qor_stages[-2]
        summary_lines = []
        max_perc, max_metrics, max_change_type, max_diff = -float('inf'), [], None, None
        for metric_idx, metric in enumerate(metrics):
            curr_val = qor_data[block][curr_stage].get(metric, '')
            prev_val = qor_data[block][prev_stage].get(metric, '')
            diff, perc, change_type, is_old_zero = calculate_percentage_change(curr_val, prev_val)
            metric_name = metric if is_power else metric.replace('_', '/')
            if diff is not None:
                if is_old_zero:
                    change_text = (f"{'increased' if change_type else 'decreased'} by {abs(diff)}"
                                   if diff != 0.0 or change_type is not None
                                   else "no change")
                else:
                    change_text = (f"{'increased' if change_type else 'decreased'} by {abs(diff)} ({abs(perc)}%)"
                                   if diff != 0.0 or change_type is not None
                                   else "no change")
            else:
                change_text = "N/A"
            summary_lines.append(f"  {metric_name}: {change_text}")
            if perc is not None and abs(perc) >= max_perc:
                if abs(perc) > max_perc:
                    max_metrics, max_perc, max_change_type, max_diff = [metric_name], abs(perc), change_type, abs(diff)
                else:
                    max_metrics.append(metric_name)
        if max_metrics:
            direction = "increased" if max_change_type else "decreased" if max_change_type is not None else ""
            summary_lines.append(f"  Highest change: {', '.join(max_metrics)} ({direction} by {max_diff} ({max_perc}%))")
        append_row(ws, [f"{section.capitalize()} Summary"])
        append_row(ws, ["\n".join(summary_lines)])
        append_row(ws, [])
    
    def write_timing_section(ws, stage, check_types, block):
        append_row(ws, ["timing", stage])
        append_row(ws, [""] * 2 + [item for ct in check_types for item in [ct] + [""] * 9])
        append_row(ws, ["", "Path Group"] + [m for _ in check_types for m in timing_metrics + [""]])
        stage_data = {
            ct: {
                pg: average(timing_data[block][stage][ct][pg]) if pg in timing_data[block][stage][ct] else ["MET", "", "", "", "", "", "", "", ""]
                for pg in path_groups
            }
            for ct in check_types
        }
        for pg in path_groups:
            row = ["", pg]
            for ct in check_types:
                metrics = stage_data[ct][pg]
                formatted_metrics = []
                for i, metric in enumerate(metrics):
                    if metrics[0] == "MET":
                        formatted_metrics.append("MET" if i == 0 else "")
                    elif i in [3, 5, 7]:
                        try:
                            period = float(metrics[1])
                            if period == 0:
                                formatted_metrics.append(f"{metric:.3f}")
                            else:
                                perc = round(float(metric) / period * 100, 2)
                                formatted_metrics.append(f"{metric:.3f} ({perc:.2f}%)")
                        except (ValueError, TypeError):
                            formatted_metrics.append(f"{metric:.3f}")
                    else:
                        formatted_metrics.append(str(metric))
                row.extend(formatted_metrics + [""])
            append_row(ws, row)
        append_row(ws, [])
    
    def write_timing_summary(ws, timing_stages, check_types, block):
        if len(check_types) < 2:
            return
        curr_ct, prev_ct = check_types[-1], check_types[-2]
        stage_data = {
            stage: {
                ct: {
                    pg: average(timing_data[block][stage][ct][pg]) if pg in timing_data[block][stage].get(ct, {}) else ["MET", "", "", "", "", "", "", "", ""]
                    for pg in path_groups
                }
                for ct in check_types
            }
            for stage in timing_stages
        }
        valid_pgs = {
            stage: [pg for pg in path_groups if stage_data[stage][curr_ct].get(pg, [""])[0] != "MET" and stage_data[stage][prev_ct].get(pg, [""])[0] != "MET"]
            for stage in timing_stages
        }
        append_row(ws, ["Timing Summary"])
        for stage in timing_stages:
            summary_lines = []
            max_perc, max_metrics, max_pgs, max_change_types, max_diffs = -float('inf'), [], [], [], []
            for pg in path_groups:
                summary_lines.append(f"   {pg}: ")
                curr_metrics = stage_data[stage].get(curr_ct, {}).get(pg, ["MET"])
                prev_metrics = stage_data[stage].get(prev_ct, {}).get(pg, ["MET"])
                is_curr_met = curr_metrics[0] == "MET"
                is_prev_met = prev_metrics[0] == "MET"
                if is_prev_met and not is_curr_met:
                    for j, metric in enumerate(timing_metrics):
                        value = curr_metrics[j]
                        if value == "MET":
                            formatted_value = "MET"
                        elif j in [3, 5, 7]:
                            try:
                                period = float(curr_metrics[1])
                                if period == 0:
                                    formatted_value = f"{value:.3f}"
                                else:
                                    perc = round(float(value) / period * 100, 2)
                                    formatted_value = f"{value:.3f} ({perc:.2f}%)"
                            except (ValueError, TypeError):
                                formatted_value = f"{value:.3f}"
                        else:
                            formatted_value = str(value)
                        summary_lines.append(f"    {metric}: {formatted_value}")
                elif is_curr_met:
                    summary_lines.append(f"    Current stage MET")
                elif is_prev_met and is_curr_met:
                    summary_lines.append(f"    Both stages MET")
                else:
                    for j, metric in enumerate(timing_metrics):
                        curr_val = curr_metrics[j]
                        prev_val = prev_metrics[j]
                        diff, perc, change_type, is_old_zero = calculate_percentage_change(curr_val, prev_val)
                        if diff is not None:
                            if is_old_zero:
                                change_text = (f"{'increased' if change_type else 'decreased'} by {abs(diff)}"
                                               if diff != 0.0 or change_type is not None
                                               else "no change")
                            else:
                                change_text = (f"{'increased' if change_type else 'decreased'} by {abs(diff)} ({abs(perc)}%)"
                                               if diff != 0.0 or change_type is not None
                                               else "no change")
                        else:
                            change_text = "N/A"
                        summary_lines.append(f"    {metric}: {change_text}")
                        if perc is not None and abs(perc) >= max_perc and pg in valid_pgs[stage]:
                            if abs(perc) > max_perc:
                                max_metrics, max_pgs, max_perc, max_change_types, max_diffs = [metric], [pg], abs(perc), [change_type], [abs(diff)]
                            else:
                                max_metrics.append(metric)
                                max_pgs.append(pg)
                                max_change_types.append(change_type)
                                max_diffs.append(abs(diff))
                if max_metrics:
                    direction = "increased" if max_change_types[0] else "decreased" if max_change_types[0] is not None else ""
                    summary_lines.append(f"Highest change: {', '.join(f'{pg1}({metric})' for pg1, metric in zip(max_pgs, max_metrics))} ({direction} by {max_diffs[0]} ({max_perc}%))")
                    summary_lines.append("")
            append_row(ws, [f"{stage} mode"])
            append_row(ws, ["\n".join(summary_lines)])
            append_row(ws, [])
    
    stage_order = {'floorplan': 0, 'place': 1, 'cts': 2, 'route': 3}
    all_qor_stages = sorted(
        set(stage for block in qor_data for stage in qor_data[block]),
        key=lambda x: stage_order.get(x.lower(), len(stage_order))
    )
    all_check_types = sorted(
        set(ct for block in timing_data for stage in timing_data[block] for ct in timing_data[block][stage]),
        key=lambda x: stage_order.get(x.lower(), len(stage_order))
    )
    
    wb = Workbook()
    data_ws = wb.active
    data_ws.title = "Data"
    images_ws = wb.create_sheet("Images")
    
    # Add title with run name
    run_name = os.path.basename(run_dir)
    data_ws['A1'] = f"Summary for Run: {run_name}"
    
    # Collect and add images
    gif_files = collect_gifs(snapshots_dir)
    row_offset = 1
    images_ws.column_dimensions['A'].width = 30
    
    for stage in sorted(gif_files.keys(), key=lambda x: stage_order.get(x.lower(), len(stage_order))):
        congestion_gifs = gif_files[stage].get('congestion', [])
        density_gifs = gif_files[stage].get('density', [])
        
        # Add congestion GIFs
        if congestion_gifs:
            images_ws[f'A{row_offset}'] = f"{stage.capitalize()} Congestion Maps"
            row_offset += 1
            for gif_path in sorted(congestion_gifs):
                if os.path.exists(gif_path):
                    try:
                        img = XLImage(gif_path)
                        img.width = 600
                        img.height = 400
                        images_ws.add_image(img, f'A{row_offset}')
                        row_offset += 20
                    except Exception as e:
                        images_ws[f'A{row_offset}'] = f"Error loading {os.path.basename(gif_path)}: {str(e)}"
                        row_offset += 2
                else:
                    images_ws[f'A{row_offset}'] = f"File not found: {gif_path}"
                    row_offset += 2
            row_offset += 2
        
        # Add density GIFs
        if density_gifs:
            images_ws[f'A{row_offset}'] = f"{stage.capitalize()} Density Maps"
            row_offset += 1
            for gif_path in sorted(density_gifs):
                if os.path.exists(gif_path):
                    try:
                        img = XLImage(gif_path)
                        img.width = 600
                        img.height = 400
                        images_ws.add_image(img, f'A{row_offset}')
                        row_offset += 20
                    except Exception as e:
                        images_ws[f'A{row_offset}'] = f"Error loading {os.path.basename(gif_path)}: {str(e)}"
                        row_offset += 2
                else:
                    images_ws[f'A{row_offset}'] = f"File not found: {gif_path}"
                    row_offset += 2
            row_offset += 2
    
    # Write data sections
    for block in sorted(set(timing_data) | set(qor_data)):
        append_row(data_ws, ["Block Name", block])
        if block in qor_data:
            qor_stages = sorted(
                [s for s in all_stages if qor_data[block][s]],
                key=lambda x: stage_order.get(x.lower(), len(stage_order))
            )
            if qor_stages:
                for section, metrics, is_power in [('count', count_metrics, False), ('area', area_metrics, False), ('power', power_metrics, True)]:
                    write_metrics_section(data_ws, section, metrics, qor_stages, block, is_power)
        for stage in timing_stages:
            check_types = sorted(
                [ct for ct in all_stages if ct in timing_data[block][stage]],
                key=lambda x: stage_order.get(x.lower(), len(stage_order))
            )
            if check_types:
                write_timing_section(data_ws, stage, check_types, block)
    
    # Write comparisons
    if len(all_qor_stages) > 1 or len(all_check_types) > 1:
        prev_ct = all_qor_stages[-2] if len(all_qor_stages) >= 2 else all_check_types[-2] if len(all_check_types) >= 2 else "Previous"
        curr_ct = all_qor_stages[-1] if len(all_qor_stages) >= 2 else all_check_types[-1] if len(all_check_types) >= 2 else "Current"
        append_row(data_ws, [f"{prev_ct} vs {curr_ct}"])
    
    for block in sorted(set(timing_data) | set(qor_data)):
        if block in qor_data:
            qor_stages = sorted(
                [s for s in all_stages if qor_data[block][s]],
                key=lambda x: stage_order.get(x.lower(), len(stage_order))
            )
            if qor_stages:
                for section, metrics, is_power in [('count', count_metrics, False), ('area', area_metrics, False), ('power', power_metrics, True)]:
                    write_summary_section(data_ws, section, metrics, qor_stages, block, is_power)
        check_types = sorted(
            set(ct for stage in timing_stages for ct in timing_data[block][stage]),
            key=lambda x: stage_order.get(x.lower(), len(stage_order))
        )
        if check_types:
            write_timing_summary(data_ws, timing_stages, check_types, block)
    
    # Auto-size columns for better readability with special handling for column A
    for column in data_ws.columns:
        max_length = 0
        column_letter = get_column_letter(column[0].column)
        for cell in column:
            try:
                if len(str(cell.value)) > max_length:
                    max_length = len(str(cell.value))
            except:
                pass

        # Special handling for column A - limit its width
        if column_letter == 'A':
            adjusted_width = min((max_length + 2) * 1.2, 25)  # Max width of 25 for column A
        else:
            adjusted_width = (max_length + 2) * 1.2

        data_ws.column_dimensions[column_letter].width = adjusted_width
    
    # Save workbook
    wb.save(output_file)
    
    # Generate PDF report
    pdf_path = "/mnt/projects/backend/xlpdf/pdf/" + os.path.basename(output_file).replace('.xlsx', '.pdf')
    generate_pdf_report(output_file, pdf_path, snapshots_dir, run_name)

def generate_pdf_report(excel_path, pdf_path, snapshots_dir, run_name):
    # Create PDF directory if needed
    os.makedirs(os.path.dirname(pdf_path), exist_ok=True)
    
    # Create PDF document
    doc = SimpleDocTemplate(
        pdf_path,
        pagesize=landscape(letter),
        rightMargin=20,
        leftMargin=20,
        topMargin=20,
        bottomMargin=20
    )
    
    # Create styles - use unique names for our custom styles
    styles = getSampleStyleSheet()
    styles.add(ParagraphStyle(
        name='ReportTitle',  # Unique name to avoid conflict
        parent=styles['Title'],
        fontName='Helvetica-Bold',
        fontSize=18,
        spaceAfter=20,
        alignment=1
    ))
    styles.add(ParagraphStyle(
        name='TableHeader',
        parent=styles['Normal'],
        fontName='Helvetica-Bold',
        fontSize=10,
        alignment=1
    ))
    styles.add(ParagraphStyle(
        name='SectionHeader',
        parent=styles['Heading2'],
        fontName='Helvetica-Bold',
        fontSize=14,
        spaceAfter=10,
        alignment=0
    ))
    styles.add(ParagraphStyle(
        name='SubsectionHeader',
        parent=styles['Heading3'],
        fontName='Helvetica-Bold',
        fontSize=12,
        spaceAfter=8,
        alignment=0
    ))
    # Add style for table cells
    styles.add(ParagraphStyle(
        name='TableCell',
        parent=styles['Normal'],
        fontSize=8,
        leading=9,
        alignment=1,   # centered
        wordWrap=True
    ))
    
    elements = []
    
    # Add title
    elements.append(Paragraph(f"Design Summary Report: {run_name}", styles['ReportTitle']))  # Use custom style
    
    # Load Excel workbook
    wb = load_workbook(excel_path, data_only=True)
    if 'Data' not in wb.sheetnames:
        print(f"Error: 'Data' sheet not found in {excel_path}")
        return
    data_ws = wb['Data']
    
    # Collect all data from Excel sheet
    excel_data = []
    for row in data_ws.iter_rows(values_only=True):
        excel_data.append(row)
    
    # Process data into sections
    current_section = None
    sections = {}
    section_data = []
    
    for row in excel_data:
        if row and row[0]:
            # Save previous section
            if current_section and section_data:
                sections[current_section] = section_data
                section_data = []
            
            # Start new section - improved detection
            if "Block Name" in row[0]:
                current_section = "Block Info"
            elif row[0] and row[0].strip().lower() == "count":
                current_section = "Count Data"
            elif row[0] and row[0].strip().lower() == "area":
                current_section = "Area Data"
            elif row[0] and row[0].strip().lower() == "power":
                current_section = "Power Data"
            elif "Count" in row[0] and "Summary" in row[0]:
                current_section = "Count Summary"
            elif "Area" in row[0] and "Summary" in row[0]:
                current_section = "Area Summary"
            elif "Power" in row[0] and "Summary" in row[0]:
                current_section = "Power Summary"
            elif "timing" in row[0].lower() and len(row) > 1 and row[1] and row[1].strip():
                current_section = f"Timing {row[1]} Mode"
            elif "Timing Summary" in row[0]:
                current_section = "Timing Comparison"
            elif " vs " in row[0]:
                current_section = "Stage Comparison"
        
        if current_section:
            section_data.append(row)
    
    # Add final section
    if current_section and section_data:
        sections[current_section] = section_data

    # Debug: Print all sections found
    print(f"Sections found in Excel: {list(sections.keys())}")

    # Add block information
    if "Block Info" in sections:
        block_info = sections["Block Info"]
        block_name = block_info[0][1] if len(block_info[0]) > 1 else "Unknown Block"
        elements.append(Paragraph(f"Block: {block_name}", styles['SectionHeader']))
        elements.append(Spacer(1, 12))
    
    # Helper function to create tables from data
    def create_table(data, max_col_width=80, max_rows_per_page=20):
        # First, find the maximum number of columns in any row
        max_cols = max(len(row) for row in data) if data else 0

        # Clean data - remove empty trailing columns and pad rows to max_cols
        cleaned_data = []
        for row_idx, row in enumerate(data):
            # Remove trailing None/empty values
            while row and row[-1] in (None, ""):
                row = row[:-1]
            # Pad row to max_cols if necessary
            if len(row) < max_cols:
                row = list(row) + [""] * (max_cols - len(row))

            # Process each cell to handle long text and newlines more aggressively
            processed_row = []
            for j, cell in enumerate(row):
                if cell is None:
                    processed_row.append("")
                else:
                    cell_str = str(cell)
                    # Special handling for headers (first row) - wrap long headers
                    if row_idx == 0 and len(cell_str) > 15:
                        # Split long headers at common breakpoints
                        if '(' in cell_str and ')' in cell_str:
                            # Split at parentheses for headers like "inv_bufdelay (% of period)"
                            parts = cell_str.split('(')
                            if len(parts) == 2:
                                cell_str = parts[0].strip() + '\n(' + parts[1]
                        elif '_' in cell_str:
                            # Split at underscores for long metric names
                            parts = cell_str.split('_', 1)
                            if len(parts) == 2 and len(parts[0]) > 8:
                                cell_str = parts[0] + '\n' + parts[1]
                        elif len(cell_str) > 20:
                            # Force wrap very long headers
                            mid = len(cell_str) // 2
                            space_pos = cell_str.find(' ', mid)
                            if space_pos != -1:
                                cell_str = cell_str[:space_pos] + '\n' + cell_str[space_pos+1:]
                    
                    # More aggressive truncation for PDF readability
                    if len(cell_str) > 100:
                        cell_str = cell_str[:100] + "..."
                    # Limit number of lines to prevent very tall cells
                    lines = cell_str.split('\n')
                    if len(lines) > 3:
                        cell_str = '\n'.join(lines[:3]) + '\n...'
                    # Replace multiple consecutive newlines and clean up
                    lines = [line.strip() for line in cell_str.split('\n') if line.strip()]
                    cell_str = '\n'.join(lines)
                    # Final length check
                    if len(cell_str) > 80:
                        cell_str = cell_str[:80] + "..."
                    processed_row.append(cell_str)

            cleaned_data.append(processed_row)

        if not cleaned_data:
            return None

        # Split data into chunks for pagination
        tables = []
        for i in range(0, len(cleaned_data), max_rows_per_page):
            chunk = cleaned_data[i:i+max_rows_per_page]

            try:
                # Create table for this chunk with conservative settings
                table = Table(chunk, repeatRows=1)

                # Apply simple, safe styles with header text wrapping
                style = TableStyle([
                    ('BACKGROUND', (0,0), (-1,0), colors.lightgrey),
                    ('TEXTCOLOR', (0,0), (-1,0), colors.black),
                    ('ALIGN', (0,0), (-1,-1), 'LEFT'),  # Left align for better fit
                    ('VALIGN', (0,0), (-1,-1), 'TOP'),   # Top alignment
                    ('FONTNAME', (0,0), (-1,0), 'Helvetica-Bold'),
                    ('FONTNAME', (0,1), (-1,-1), 'Helvetica'),
                    ('FONTSIZE', (0,0), (-1,0), 8),  # Smaller header font
                    ('FONTSIZE', (0,1), (-1,-1), 7),   # Smaller data font
                    ('BOTTOMPADDING', (0,0), (-1,-1), 2),
                    ('TOPPADDING', (0,0), (-1,-1), 2),
                    ('LEFTPADDING', (0,0), (-1,-1), 2),
                    ('RIGHTPADDING', (0,0), (-1,-1), 2),
                    ('BACKGROUND', (0,1), (-1,-1), colors.white),
                    ('GRID', (0,0), (-1,-1), 0.5, colors.grey),
                ])

                # Very conservative column widths
                available_width = 680  # Even more conservative
                if max_cols > 0:
                    # Simple equal distribution with limits based on max_col_width
                    col_width = min(available_width / max_cols, min(max_col_width, 60))
                    col_widths = [col_width] * max_cols
                    table._argW = col_widths

                table.setStyle(style)
                tables.append(table)

            except Exception as e:
                print(f"Warning: Could not create table chunk {i}: {str(e)}")
                # Create a simple text representation instead
                text_content = []
                for row in chunk[:5]:  # Show first 5 rows only
                    row_text = " | ".join([str(cell)[:20] + "..." if len(str(cell)) > 20 else str(cell) for cell in row[:5]])
                    text_content.append(row_text)

                if text_content:
                    text_para = Paragraph("<br/>".join(text_content), styles['Normal'])
                    tables.append(text_para)

        return tables if tables else None
    
    # Helper function to create metric-based tables (metrics as rows, stages as columns)
    def create_metric_table(section_data):
        if not section_data or len(section_data) < 2:
            return None

        # Process section data

        # Look for stage headers in the data
        stage_row = None
        stage_cols = []
        stages = []

        # Check each row for stage names
        for i, row in enumerate(section_data):
            if not row:
                continue

            # Look for stage names in any cell of this row
            found_stages = []
            found_cols = []
            for j, cell in enumerate(row):
                if cell and str(cell).strip().lower() in ['place', 'cts', 'route', 'floorplan']:
                    found_stages.append(str(cell).strip())
                    found_cols.append(j)

            if found_stages:
                stage_row = i
                stages = found_stages
                stage_cols = found_cols
                break

        if not stages:
            return create_table(section_data)

        # Create new table with metrics as rows and stages as columns
        new_table_data = []

        # Header row
        header = ["Metric"] + stages
        new_table_data.append(header)

        # Data rows - start from row after stage header
        data_start_row = stage_row + 1
        for i in range(data_start_row, len(section_data)):
            row = section_data[i]
            if not row or len(row) == 0:
                continue

            # Get metric name - look in column 1 first, then first non-empty cell
            metric_name = None
            if len(row) > 1 and row[1] and str(row[1]).strip():
                metric_name = str(row[1]).strip()
            else:
                for cell in row:
                    if cell and str(cell).strip():
                        metric_name = str(cell).strip()
                        break

            # Check if this looks like a metric (contains underscore or slash)
            if metric_name and ('/' in metric_name or '_' in metric_name or 'power' in metric_name.lower()):
                new_row = [metric_name]
                # Get values for each stage column
                for col_idx in stage_cols:
                    if col_idx < len(row) and row[col_idx] is not None:
                        value = str(row[col_idx]).strip()
                        new_row.append(value if value else "")
                    else:
                        new_row.append("")
                new_table_data.append(new_row)
        return create_table(new_table_data, max_col_width=90, max_rows_per_page=20)

    # Add Count Data (metrics as rows, stages as columns) - TABLE FORMAT
    if "Count Data" in sections:
        elements.append(Paragraph("Count", styles['SectionHeader']))
        tables = create_metric_table(sections["Count Data"])
        if tables:
            for table in tables:
                elements.append(table)
                elements.append(Spacer(1, 15))

    # Add Area Data (metrics as rows, stages as columns) - TABLE FORMAT
    if "Area Data" in sections:
        elements.append(Paragraph("Area", styles['SectionHeader']))
        tables = create_metric_table(sections["Area Data"])
        if tables:
            for table in tables:
                elements.append(table)
                elements.append(Spacer(1, 15))

    # Add Power Data (metrics as rows, stages as columns) - TABLE FORMAT
    if "Power Data" in sections:
        elements.append(Paragraph("Power", styles['SectionHeader']))
        tables = create_metric_table(sections["Power Data"])
        if tables:
            for table in tables:
                elements.append(table)
                elements.append(Spacer(1, 15))

    # Note: Count Summary, Area Summary, Power Summary are now part of Stage Comparison section
    
    # Add Timing Summaries - filter out invalid modes
    timing_sections = [key for key in sections if "Timing" in key and "Comparison" not in key and "None" not in key]
    for section in timing_sections:
        elements.append(PageBreak())
        elements.append(Paragraph(section, styles['SectionHeader']))
        
        # Split timing data by stage
        data = sections[section]
        if not data or len(data) < 3:
            continue
            
        # Extract stage names from header
        stage_names = []
        for cell in data[1][2:]:  # Skip first two columns
            if cell and cell not in stage_names and cell != "":
                stage_names.append(cell)
        
        # Create table for each stage
        for stage in stage_names:
            elements.append(Paragraph(f"{stage} Stage", styles['SubsectionHeader']))
            
            # Find columns for this stage
            stage_start_col = None
            for i, cell in enumerate(data[1]):
                if cell == stage:
                    stage_start_col = i
                    break
                    
            if stage_start_col is None:
                continue
                
            # Create table data for this stage
            stage_data = []
            # Headers
            headers = ["Path Group"] + [h for h in data[2][stage_start_col:stage_start_col+9] if h != ""]
            stage_data.append(headers)
            
            # Data rows
            for row in data[3:]:
                if len(row) < stage_start_col + 9:
                    continue
                path_group = row[1]
                stage_row = [path_group] + list(row[stage_start_col:stage_start_col+9])
                stage_data.append(stage_row)
            
            # Create table with conservative sizing
            tables = create_table(stage_data, max_col_width=70, max_rows_per_page=15)
            if tables:
                for table in tables:
                    elements.append(table)
                    elements.append(Spacer(1, 15))
    
    # Timing Comparison section removed as requested

    # Add Stage Comparison - TEXT FORMAT with ALL summaries including timing
    elements.append(PageBreak())
    elements.append(Paragraph("Stage Comparison", styles['SectionHeader']))

    # Helper function to add summary content - row by row, metric by metric
    def add_summary_content(section_name, display_name):
        if section_name in sections:
            elements.append(Paragraph(display_name, styles['SubsectionHeader']))

            for row in sections[section_name]:
                if row and any(cell for cell in row if cell):
                    # Combine all cells in the row into one text
                    full_text = ""
                    for cell in row:
                        if cell and str(cell).strip():
                            if full_text:
                                full_text += " "
                            full_text += str(cell).strip()

                    if full_text:
                        # Split by common delimiters to separate metrics
                        # Look for patterns like "metric: value" or "metric changed by"
                        import re

                        # Split on patterns that indicate new metrics
                        # This regex looks for word/word: or word_word: patterns
                        metric_pattern = r'([a-zA-Z_/]+(?:/[a-zA-Z_]+)*:\s*[^:]*?)(?=\s+[a-zA-Z_/]+(?:/[a-zA-Z_]+)*:|$)'
                        matches = re.findall(metric_pattern, full_text)

                        if matches:
                            # Found structured metrics
                            for match in matches:
                                if match.strip():
                                    elements.append(Paragraph(f"? {match.strip()}", styles['Normal']))
                        else:
                            # Fallback: try to split on common phrases
                            parts = re.split(r'(?=\b(?:macro|sequential|combinational|buffer|latch|icg|physical|total|internal_power|switching_power|leakage_power|Highest)\b)', full_text)
                            for part in parts:
                                if part.strip() and len(part.strip()) > 3:
                                    elements.append(Paragraph(f"? {part.strip()}", styles['Normal']))

            elements.append(Spacer(1, 12))

    # Add stage comparison headings first
    if "Stage Comparison" in sections:
        stage_data = sections["Stage Comparison"]
        if stage_data:
            for row in stage_data:
                if not row or not any(cell for cell in row if cell):
                    continue

                row_text = ""
                for cell in row:
                    if cell and str(cell).strip():
                        if row_text:
                            row_text += " "
                        row_text += str(cell).strip()

                if row_text and "vs" in row_text.lower():
                    elements.append(Paragraph(row_text, styles['SubsectionHeader']))
                    elements.append(Spacer(1, 8))

    # Add all summaries
    add_summary_content("Count Summary", "Count Summary")
    add_summary_content("Area Summary", "Area Summary")
    add_summary_content("Power Summary", "Power Summary")

    # Add detailed timing summaries - extract from Excel data with comprehensive search
    elements.append(Paragraph("Timing Summary", styles['SubsectionHeader']))

    # Search for timing data in ALL cells after "Timing Summary" - much more comprehensive approach
    timing_summary_found = False
    timing_data_cells = []
    
    # Find ALL potential timing data in Excel
    for i, row in enumerate(excel_data):
        if not row or not any(cell for cell in row if cell):
            continue
            
        # Check if this row contains "Timing Summary"
        row_text = " ".join([str(cell) for cell in row if cell])
        if "Timing Summary" in row_text and not timing_summary_found:
            timing_summary_found = True
            continue
            
        if timing_summary_found:
            # Stop when we hit a new major section
            if any(keyword in row_text.lower() for keyword in ["block name", "design visualization"]) and ":" not in row_text:
                break
                
            # Collect ALL non-empty cells that might contain timing data
            for cell in row:
                if cell and str(cell).strip():
                    cell_str = str(cell).strip()
                    # Look for cells containing timing keywords
                    if any(keyword in cell_str.lower() for keyword in ["late mode", "early mode", "in2out", "in2reg", "mem2reg", "reg2clkgate", "reg2mem", "reg2out", "reg2reg", "slack:", "period:", "current stage met"]):
                        timing_data_cells.append(cell_str)

    # Now process all the timing data we found
    if timing_data_cells:
        # Combine all timing data and process
        all_timing_text = "\n".join(timing_data_cells)
        
        # Split into individual lines for processing
        all_lines = []
        for cell_content in timing_data_cells:
            if '\n' in cell_content:
                all_lines.extend(cell_content.split('\n'))
            else:
                all_lines.append(cell_content)
        
        current_mode = None
        
        for line in all_lines:
            line = line.strip()
            if not line:
                continue
                
            # Check for mode headers
            if "late mode" in line.lower():
                current_mode = "Late"
                elements.append(Paragraph(f"{current_mode} Mode:", styles['Normal']))
                continue
            elif "early mode" in line.lower():
                current_mode = "Early"
                elements.append(Paragraph(f"{current_mode} Mode:", styles['Normal']))
                continue
            
            # Check for path group headers - be more flexible
            path_groups = ["In2Out", "In2Reg", "Mem2Reg", "Reg2ClkGate", "Reg2Mem", "Reg2Out", "Reg2Reg"]
            is_path_group = False
            for pg in path_groups:
                if line.strip().startswith(f"{pg}:") or line.strip().startswith(f"   {pg}:") or line.strip() == f"{pg}:":
                    elements.append(Paragraph(f"  {pg}:", styles['Normal']))
                    is_path_group = True
                    break
            
            if is_path_group:
                continue
            
            # Process all other timing content
            if line and current_mode:
                # Check for specific timing content
                if "Current stage MET" in line:
                    elements.append(Paragraph(f"    ? {line}", styles['Normal']))
                elif any(metric in line.lower() for metric in ["slack:", "period:", "inv_buf", "combo", "seq", "wirelength:", "highest change"]):
                    # Remove leading spaces and add bullet
                    clean_line = line.lstrip()
                    elements.append(Paragraph(f"    ? {clean_line}", styles['Normal']))
                elif ":" in line and any(word in line.lower() for word in ["increased", "decreased", "no change"]):
                    # Metric change lines
                    clean_line = line.lstrip()
                    elements.append(Paragraph(f"    ? {clean_line}", styles['Normal']))
                elif line.strip().startswith("Highest change"):
                    elements.append(Paragraph(f"    ? {line.strip()}", styles['Normal']))
                elif len(line.strip()) > 5:  # Any other substantial timing info
                    elements.append(Paragraph(f"    {line.strip()}", styles['Normal']))
    else:
        # Fallback - show what we actually found in Excel for debugging
        elements.append(Paragraph("Timing data search results:", styles['Normal']))
        elements.append(Paragraph(f"Found {len(timing_data_cells)} timing-related cells", styles['Normal']))
        if timing_data_cells:
            for i, cell in enumerate(timing_data_cells[:5]):  # Show first 5 cells
                elements.append(Paragraph(f"Cell {i+1}: {cell[:100]}...", styles['Normal']))
        else:
            elements.append(Paragraph("No timing data cells found - please check Excel file format", styles['Normal']))

    elements.append(Spacer(1, 12))

    elements.append(Spacer(1, 15))

    # Note: Following the exact Excel order - no additional sections needed
    # Order: Count, Area, Power, Timing Early, Timing Late, Stage Comparison, then Images
    
    # Add images section - stage by stage with proper ordering and layout
    elements.append(PageBreak())
    elements.append(Paragraph("Design Visualization", styles['SectionHeader']))
    elements.append(Spacer(1, 12))
    
    # Collect all images
    gif_files = collect_gifs(snapshots_dir)
    stage_order = {'floorplan': 0, 'place': 1, 'cts': 2, 'route': 3}
    
    # Process stages in specific order: floorplan, place, cts, route
    ordered_stages = ['floorplan', 'place', 'cts', 'route']
    
    for stage_idx, stage in enumerate(ordered_stages):
        # Only process if stage exists in gif_files or we want to show empty placeholders
        if stage in gif_files or True:  # Always process to show stage even if no images
            # Start new page for each stage EXCEPT the first one (since we already have the main header)
            if stage_idx > 0:
                elements.append(PageBreak())
            
            elements.append(Paragraph(f"{stage.capitalize()} Stage", styles['SubsectionHeader']))
            elements.append(Spacer(1, 12))
            
            # Get images for this stage
            congestion_list = gif_files.get(stage, {}).get('congestion', [])
            density_list = gif_files.get(stage, {}).get('density', [])
            
            # Get the maximum number of images to process
            max_images = max(len(congestion_list), len(density_list))
            
            if max_images == 0:
                # No images for this stage - show placeholder
                img_table_data = []
                img_row = [
                    Paragraph("No Congestion Map Available", styles['Normal']),
                    Paragraph("No Density Map Available", styles['Normal'])
                ]
                captions_row = [
                    Paragraph("Congestion Map<br/>N/A", styles['Normal']),
                    Paragraph("Density Map<br/>N/A", styles['Normal'])
                ]
                img_table_data.append(img_row)
                img_table_data.append(captions_row)
                
                col_width = (doc.width - 40) / 2
                img_table = Table(img_table_data, colWidths=[col_width, col_width])
                img_table.setStyle(TableStyle([
                    ('ALIGN', (0,0), (-1,-1), 'CENTER'),
                    ('VALIGN', (0,0), (-1,0), 'MIDDLE'),
                    ('VALIGN', (0,1), (-1,1), 'TOP'),
                    ('LEFTPADDING', (0,0), (-1,-1), 10),
                    ('RIGHTPADDING', (0,0), (-1,-1), 10),
                    ('TOPPADDING', (0,0), (-1,-1), 10),
                    ('BOTTOMPADDING', (0,0), (-1,-1), 10),
                    ('GRID', (0,0), (-1,-1), 0.5, colors.lightgrey),
                ]))
                elements.append(img_table)
            else:
                # Process all images for this stage
                for img_idx in range(max_images):
                    # If not the first image, add some space
                    if img_idx > 0:
                        elements.append(Spacer(1, 20))
                    
                    img_table_data = []
                    img_row = []
                    captions_row = []
                    
                    # Left column - Congestion map
                    if img_idx < len(congestion_list):
                        img_path = congestion_list[img_idx]
                        try:
                            img = PILImage.open(img_path)
                            width, height = img.size
                            aspect = width / height
                            new_height = 350
                            new_width = int(new_height * aspect)
                            img.thumbnail((new_width, new_height), PILImage.LANCZOS)
                            
                            with tempfile.NamedTemporaryFile(suffix='.png', delete=False) as tmp:
                                img.save(tmp.name, "PNG")
                                tmp_path = tmp.name
                            
                            pdf_img = PDFImage(tmp_path, width=new_width, height=new_height)
                            img_row.append(pdf_img)
                            captions_row.append(Paragraph(f"Congestion Map<br/>{os.path.basename(img_path)}", styles['Normal']))
                        except Exception as e:
                            img_row.append(Paragraph(f"Error loading congestion image:<br/>{str(e)}", styles['Normal']))
                            captions_row.append(Paragraph("Congestion Map<br/>Error", styles['Normal']))
                    else:
                        # Empty placeholder for congestion
                        img_row.append(Paragraph("No More Congestion Maps", styles['Normal']))
                        captions_row.append(Paragraph("Congestion Map<br/>N/A", styles['Normal']))
                    
                    # Right column - Density map
                    if img_idx < len(density_list):
                        img_path = density_list[img_idx]
                        try:
                            img = PILImage.open(img_path)
                            width, height = img.size
                            aspect = width / height
                            new_height = 350
                            new_width = int(new_height * aspect)
                            img.thumbnail((new_width, new_height), PILImage.LANCZOS)
                            
                            with tempfile.NamedTemporaryFile(suffix='.png', delete=False) as tmp:
                                img.save(tmp.name, "PNG")
                                tmp_path = tmp.name
                            
                            pdf_img = PDFImage(tmp_path, width=new_width, height=new_height)
                            img_row.append(pdf_img)
                            captions_row.append(Paragraph(f"Density Map<br/>{os.path.basename(img_path)}", styles['Normal']))
                        except Exception as e:
                            img_row.append(Paragraph(f"Error loading density image:<br/>{str(e)}", styles['Normal']))
                            captions_row.append(Paragraph("Density Map<br/>Error", styles['Normal']))
                    else:
                        # Empty placeholder for density
                        img_row.append(Paragraph("No More Density Maps", styles['Normal']))
                        captions_row.append(Paragraph("Density Map<br/>N/A", styles['Normal']))
                    
                    # Add rows to table - images first, then captions
                    img_table_data.append(img_row)
                    img_table_data.append(captions_row)
                    
                    # Create table with two equal columns
                    col_width = (doc.width - 40) / 2
                    img_table = Table(img_table_data, colWidths=[col_width, col_width])
                    img_table.setStyle(TableStyle([
                        ('ALIGN', (0,0), (-1,-1), 'CENTER'),
                        ('VALIGN', (0,0), (-1,0), 'MIDDLE'),
                        ('VALIGN', (0,1), (-1,1), 'TOP'),
                        ('LEFTPADDING', (0,0), (-1,-1), 10),
                        ('RIGHTPADDING', (0,0), (-1,-1), 10),
                        ('TOPPADDING', (0,0), (-1,-1), 10),
                        ('BOTTOMPADDING', (0,0), (-1,-1), 10),
                        ('GRID', (0,0), (-1,-1), 0.5, colors.lightgrey),
                    ]))
                    
                    elements.append(img_table)
            
            elements.append(Spacer(1, 20))  # Add space after each stage
    
    # Build PDF with error handling
    try:
        doc.build(elements)
        print(f"PDF report generated at: {pdf_path}")
    except Exception as e:
        print(f"Error generating PDF: {str(e)}")
        print("Attempting to generate PDF without images...")

        # Try again without images
        simplified_elements = []
        for element in elements:
            # Skip image tables but keep text and data tables
            if hasattr(element, '__class__') and 'Table' in str(element.__class__):
                # Check if this is an image table by looking for PDFImage
                try:
                    # If it's a data table, keep it
                    simplified_elements.append(element)
                except:
                    # If there's any issue, skip this element
                    pass
            elif hasattr(element, '__class__') and 'Paragraph' in str(element.__class__):
                # Keep paragraphs
                simplified_elements.append(element)
            elif hasattr(element, '__class__') and ('Spacer' in str(element.__class__) or 'PageBreak' in str(element.__class__)):
                # Keep spacers and page breaks
                simplified_elements.append(element)

        try:
            doc.build(simplified_elements)
            print(f"Simplified PDF report generated at: {pdf_path}")
            print("Note: Images were excluded due to processing errors - full data available in Excel file")
        except Exception as e2:
            print(f"Failed to generate PDF: {str(e2)}")
            print("PDF generation skipped - Excel file contains all data")

def main():
    parser = argparse.ArgumentParser(description="Process timing and QoR data from CSV files")
    parser.add_argument('input_dir', help="Input directory containing CSV files")
    parser.add_argument('output_file', help="Output summary Excel file (should end with .xlsx)")
    args = parser.parse_args()
    args.input_dir = os.path.normpath(args.input_dir)
    
    if not os.path.isdir(args.input_dir):
        print(f"Error: input directory {args.input_dir} does not exist.")
        return
    
    input_files = [os.path.join(args.input_dir, f) for f in os.listdir(args.input_dir) if f.endswith('.csv')]
    if not input_files:
        print(f"No CSV files found in {args.input_dir}.")
        return
    
    timing_data = collect_timing_data(input_files)
    qor_data, area_metrics, count_metrics, power_metrics = collect_qor_data(input_files)
    
    run_dir = os.path.dirname(os.path.dirname(args.input_dir))
    snapshots_dir = os.path.join(run_dir, 'snapshots')
    
    if not os.path.exists(snapshots_dir):
        print(f"Warning: Snapshots directory not found: {snapshots_dir}")
    
    write_summary(timing_data, qor_data, area_metrics, count_metrics, power_metrics, 
                 args.output_file, snapshots_dir, run_dir)
    
    print(f"Summary report generated at: {args.output_file}")

if __name__ == "__main__":
    main()