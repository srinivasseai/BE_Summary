# dependencies: pip install openpyxl Pillow

import os
import csv
import argparse
from collections import defaultdict
from openpyxl import Workbook
from openpyxl.drawing.image import Image
from openpyxl.styles import Alignment
from openpyxl.utils import get_column_letter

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
    gif_files = defaultdict(list)
    if not os.path.exists(snapshots_dir):
        print(f"Snapshots directory not found: {snapshots_dir}")
        return gif_files
    for root, dirs, files in os.walk(snapshots_dir):
        folder_name = os.path.basename(root).lower()
        if folder_name in valid_stages:
            for file in files:
                if file.lower().endswith(('.gif', '.png', '.jpg', '.jpeg')):
                    if 'congestion' in file.lower() or 'density' in file.lower():
                        stage = folder_name
                        gif_path = os.path.join(root, file)
                        gif_files[stage].append(gif_path)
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
        congestion_gifs = [f for f in gif_files[stage] if 'congestion' in os.path.basename(f).lower()]
        density_gifs = [f for f in gif_files[stage] if 'density' in os.path.basename(f).lower()]
        
        # Add congestion GIFs
        if congestion_gifs:
            images_ws[f'A{row_offset}'] = f"{stage.capitalize()} Congestion Maps"
            row_offset += 1
            for gif_path in sorted(congestion_gifs):
                if os.path.exists(gif_path):
                    try:
                        img = Image(gif_path)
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
                        img = Image(gif_path)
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
    
    # Auto-size columns for better readability
    for column in data_ws.columns:
        max_length = 0
        column_letter = get_column_letter(column[0].column)
        for cell in column:
            try:
                if len(str(cell.value)) > max_length:
                    max_length = len(cell.value)
            except:
                pass
        adjusted_width = (max_length + 2) * 1.2
        data_ws.column_dimensions[column_letter].width = adjusted_width
    
    # Save workbook
    wb.save(output_file)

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