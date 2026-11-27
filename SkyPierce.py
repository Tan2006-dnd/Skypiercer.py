import os
import re
from datetime import datetime
import requests
from openpyxl import Workbook

NOTES_DIR = r"C:\Users\L4NT\Desktop\Totem of Undying\NOTES"
OUTPUT_DIR = r"C:\Users\L4NT\Desktop\Totem of Undying\Excel"

WEBHOOK_URL = "https://discord.com/api/webhooks/1574313076944277580/zElexbjfVLNZAq4CwpX_wtZN4uXJo7zx3h1fgUAq7YzxzhSKjQyLrQDdfAEgoAsD54vR"


def send_discord_notification(message):
    payload = {
        "content": message
    }

    response = requests.post(
        WEBHOOK_URL,
        json=payload,
        timeout=10
    )

    response.raise_for_status()


def parse_notes(file_path):
    tables = {"General": []}
    current_section = "General"

    line_pattern = re.compile(r"^(.+?)\s*[-:]\s*\$?\s*(-?\d+(?:\.\d+)?)$")

    with open(file_path, "r", encoding="utf-8") as f:
        for raw_line in f:
            line = raw_line.strip()
            if not line:
                continue

            if line.startswith("[") and line.endswith("]") and len(line) > 2:
                current_section = line[1:-1].strip()
                if current_section not in tables:
                    tables[current_section] = []
                continue

            match = line_pattern.match(line)
            if match:
                name = match.group(1).strip()
                price = float(match.group(2))
                tables[current_section].append((name, price))
            else:
                if "-" not in line and ":" not in line:
                    current_section = line.rstrip(":")
                    if current_section not in tables:
                        tables[current_section] = []
                else:
                    print(f"Skipping unrecognized line: {line}")

    return {sec: items for sec, items in tables.items() if items}


def export_to_excel(tables, output_path, event_time):
    wb = Workbook()
    ws = wb.active
    ws.title = "Notes Summary"

    ws["A1"] = "Recorded Date & Time:"
    ws["B1"] = event_time

    current_row = 3
    grand_total_cells = []
    numeric_grand_total = 0.0

    for section, items in tables.items():
        sorted_items = sorted(items, key=lambda item: item[0].casefold())
        numeric_grand_total += sum(price for _, price in sorted_items)

        ws.cell(row=current_row, column=1, value=section)
        current_row += 1

        ws.cell(row=current_row, column=1, value="Name")
        ws.cell(row=current_row, column=2, value="Price")
        current_row += 1

        start_data_row = current_row
        for name, price in sorted_items:
            ws.cell(row=current_row, column=1, value=name)
            price_cell = ws.cell(row=current_row, column=2, value=price)
            price_cell.number_format = "$#,##0.00"
            current_row += 1

        end_data_row = current_row - 1

        ws.cell(row=current_row, column=1, value=f"{section} Total")
        total_val_cell = ws.cell(
            row=current_row,
            column=2,
            value=f"=SUM(B{start_data_row}:B{end_data_row})",
        )
        total_val_cell.number_format = "$#,##0.00"

        grand_total_cells.append(f"B{current_row}")
        current_row += 2

    if grand_total_cells:
        ws.cell(row=current_row, column=1, value="Overall Total")
        sum_expr = ",".join(grand_total_cells)
        overall_cell = ws.cell(row=current_row, column=2, value=f"=SUM({sum_expr})")
        overall_cell.number_format = "$#,##0.00"

    wb.save(output_path)
    return numeric_grand_total


os.makedirs(NOTES_DIR, exist_ok=True)
os.makedirs(OUTPUT_DIR, exist_ok=True)

converted_count = 0

for file in os.listdir(NOTES_DIR):
    source = os.path.join(NOTES_DIR, file)

    if not os.path.isfile(source):
        continue

    if not file.lower().endswith(".txt"):
        continue

    base_name = os.path.splitext(file)[0]
    output_file = os.path.join(OUTPUT_DIR, f"{base_name}.xlsx")
    event_time = datetime.now().strftime("%Y-%m-%d %I:%M:%S %p")

    try:
        tables = parse_notes(source)
        grand_total = export_to_excel(tables, output_file, event_time)
        converted_count += 1

        print(f"Exported '{output_file}' successfully at {event_time}.")

        message = (
            "NOTES EXPORTED SUCCESSFULLY\n"
            f"Source: {source}\n"
            f"Output: {output_file}\n"
            f"Sections: {len(tables)}\n"
            f"Overall Total: ${grand_total:,.2f}\n"
            f"Time: {event_time}\n"
            f"by: Ramos, Ian Benedict"
        )

        try:
            send_discord_notification(message)
            print(f"Discord notified: {file}")
        except requests.RequestException as error:
            print(f"Excel exported, but Discord notification failed for {file}: {error}")

    except OSError as error:
        message = (
            "NOTES EXPORT FAILED\n"
            f"File: {source}\n"
            f"To: {output_file}\n"
            f"Time: {event_time}\n"
            f"Error: {error}"
        )

        try:
            send_discord_notification(message)
        except requests.RequestException:
            pass

        print(f"Could not process {file}: {error}")

print(f"Automation complete! .txt files converted: {converted_count}")