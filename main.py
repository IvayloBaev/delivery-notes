"""
Delivery notes generator - turns one daily order table (restaurants x products)
into one delivery note per restaurant plus a TOTAL summary for the accounting software.

What it does, in order:
  1. Reads the delivery date from the file name                  -> read_delivery_date
  2. Reads the order table (restaurants x products)              -> read_orders
  3. Reads the product -> delivery note row mapping              -> read_mapping
     and the accounting groups
  4. Stops if any ordered product is missing from the mapping    -> check_missing_products
  5. Creates the folder for the day (Receipts/23.06.2026)        -> main
  6. Reads the last delivery note number                         -> read_last_number
  7. For each restaurant:
       - quantities per delivery note row (loaf cakes x2)        -> calculate
       - recipient name                                          -> create_recipient_name
       - fills in and saves the delivery note                    -> fill_sheet, create_receipt
       - saves the new number                                    -> save_last_number
  8. Adds up the totals by accounting group                      -> group_totals
  9. Saves TOTAL.xlsx                                            -> write_totals, format_totals
 10. Recalculates the formulas in all files with LibreOffice     -> recalculate_sums
 11. Writes a line to log.txt                                    -> write_log

Files it uses (all in the program folder):
  data/template.xlsx  - the empty delivery note; prices and formulas live here
  data/mapping.xlsx   - column A: product name (exactly as in the order table)
                        column B: row number on the delivery note (1 = Excel row 14)
                        column C: accounting group (optional, e.g. "Cakes premium")
  settings.txt        - folder where the delivery notes are saved
  last_number.txt     - number of the last delivery note issued
  log.txt             - history: when, which file, how many notes, which numbers

Common changes:
  - new product          -> new row in data/mapping.xlsx (name + row number)
  - new prices           -> data/template.xlsx, column E
  - template rows change -> check FIRST_PRODUCT_ROW and the formulas in H45-H47
"""

from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from datetime import date, datetime
from pathlib import Path
import subprocess
import shutil
import tempfile

# ── SETTINGS ──────────────────────────────────────────────────────────────────
# Paths are relative to the program folder (app.py switches to it on start).

FIRST_PRODUCT_ROW = 14          # Excel row of product no. 1 (product no. n is on row n + 13)
TEMPLATE_PATH = 'data/template.xlsx'
MAPPING_PATH = 'data/mapping.xlsx'
SETTINGS_PATH = 'settings.txt'
LAST_NUMBER_PATH = 'last_number.txt'
LOG_PATH = 'log.txt'
DOUBLE_COUNT_PREFIX = 'Loaf cake'   # products starting with this are counted x2 on the note

# Usual LibreOffice install locations. The first one that exists is used.
LIBREOFFICE_PATHS = [
    r'C:\Program Files\LibreOffice\program\soffice.exe',
    r'C:\Program Files (x86)\LibreOffice\program\soffice.exe',
]


# ── 1. DATE ───────────────────────────────────────────────────────────────────

def read_delivery_date(path):
    """Read the delivery date from a file name like '23.06. Orders.xlsx'.

    The year is not in the name, so the current year is used.
    An order for January made in December belongs to next year.
    """
    name = Path(path).name
    order_date = name[:5]           # '23.06'

    if '.' not in order_date:
        raise ValueError('The delivery date is missing from the file name! Example: 23.06. Orders.xlsx')

    day, month = order_date.split('.')
    if not day.isdigit() or not month.isdigit():
        raise ValueError('The delivery date is missing from the file name! Example: 23.06. Orders.xlsx')

    day, month, year = int(day), int(month), date.today().year

    if date.today().month == 12 and month == 1:
        year += 1

    return date(year, month, day)


# ── 2. READING THE ORDER TABLE ────────────────────────────────────────────────

def read_orders(path):
    """Read the order table and return {restaurant: {product: quantity}}.

    Layout: row 1 = restaurant names (from column B), column A = product names
    (from row 2), the rest = quantities.
    Skipped: empty columns, the TOTAL column, a 'NAME' header row,
    products with 0 and restaurants with no orders.
    """
    wb = load_workbook(path)
    ws = wb.active
    hotels = {}

    for col in range(2, ws.max_column + 1):
        hotel = ws.cell(row=1, column=col).value
        if hotel is None or hotel.strip() == '' or hotel.strip().upper() == 'TOTAL':
            continue

        hotel = hotel.strip()
        hotels[hotel] = {}

        for row in range(2, ws.max_row + 1):
            quantity = ws.cell(row=row, column=col).value
            product = ws.cell(row=row, column=1).value

            if product is not None and product.strip().upper() == 'NAME':
                continue

            # Quantities typed as text ('3', ' 3 ', '') are turned into numbers;
            # anything else ('3pcs') stops with a clear message
            if type(quantity) is str:
                quantity = quantity.strip()
                if quantity == '':
                    quantity = 0
                elif quantity.isdigit():
                    quantity = int(quantity)
                else:
                    raise ValueError(f"Invalid quantity '{quantity}' for '{product}' in '{hotel}'")

            if quantity is None:
                quantity = 0

            # Empty product name: an empty row is skipped,
            # but a name deleted by mistake (with quantities) stops the program
            if product is None or product.strip() == '':
                if quantity > 0:
                    raise ValueError(f'The product name on row {row} is empty, but it has ordered quantities')
                else:
                    continue

            product = product.strip()

            if quantity > 0:
                hotels[hotel][product] = quantity

        if hotels[hotel] == {}:
            del hotels[hotel]
    return hotels


# ── 3. MAPPING ────────────────────────────────────────────────────────────────

def read_mapping(path):
    """Read the mapping file and return {product: row number} and {row number: group}.

    Example: 'Sacher cake' -> 24 (row 24 on the note = Excel row 37),
             24 -> 'Cakes premium' (added up with the other premium cakes in TOTAL).
    Several products can share one row number (e.g. all loaf cakes are on row 9).
    """
    wb = load_workbook(path)
    ws = wb.active
    product_numbers = {}
    accounting_group = {}

    for row in range(2, ws.max_row + 1):        # row 1 is the header
        product = ws.cell(row=row, column=1).value

        if product is None or product.strip() == '':
            continue
        product = product.strip()

        receipt_number = ws.cell(row=row, column=2).value

        if type(receipt_number) is str:
            receipt_number = receipt_number.strip()
            if receipt_number == '':
                receipt_number = None
            elif receipt_number.isdigit():
                receipt_number = int(receipt_number)
            else:
                raise ValueError(
                    f'In "mapping" the product "{product}" on row {row} has an invalid number {receipt_number}.')

        if receipt_number is None:
            raise ValueError(f'In "mapping" the product "{product}" on row {row} has no delivery note row.')
        product_numbers[product] = receipt_number
        group = ws.cell(row=row, column=3).value

        # The group is optional - only for rows that are merged in the accounting software
        if group is not None and group.strip() != '':
            accounting_group[receipt_number] = group.strip()

    return product_numbers, accounting_group


# ── 4. CHECK FOR UNKNOWN PRODUCTS ─────────────────────────────────────────────

def check_missing_products(orders, mapping):
    """Return a sorted list of ordered products that are not in the mapping.

    Without this check a new product would silently be left off the delivery note.
    It runs before anything is saved, so no delivery note numbers are used up.
    """
    missing_products = set()

    for hotel, products in orders.items():
        for product_name in products:
            if product_name not in mapping:
                missing_products.add(product_name)

    return sorted(missing_products)


# ── 5. DELIVERY NOTE NUMBER ───────────────────────────────────────────────────

def read_last_number(path):
    """Return the last delivery note number. The next note gets this number + 1."""
    return int(Path(path).read_text(encoding="utf-8").strip())


# ── 6. ONE DELIVERY NOTE ──────────────────────────────────────────────────────

def calculate(products, mapping):
    """For ONE restaurant: add up the quantities per delivery note row. Returns {row: quantity}.

    Example: Loaf cake marble 2 + Loaf cake lemon 3, both on row 9 -> {9: 10}.
    Loaf cakes are counted x2: the table counts whole cakes, the note counts halves.
    """
    rows = {}
    for product, quantity in products.items():
        row_number = mapping[product]
        if product.startswith(DOUBLE_COUNT_PREFIX):
            quantity = quantity * 2
        if row_number not in rows:
            rows[row_number] = quantity
        else:
            rows[row_number] += quantity
    return rows


def create_recipient_name(hotel_name):
    """Turn 'Restaurant Sunny Bay Kitchen' into 'SUNNY BAY' (also used as the file name)."""
    return hotel_name.upper().replace('RESTAURANT', '').replace('KITCHEN', '').strip()


def fill_sheet(ws, rows, recipient, delivery_date, receipt_number):
    """Fill in the quantities, date, recipient and number on the given sheet.

    D14...D44 -> quantities (product no. n is on row n + 13)
    G1        -> delivery date (the other dates in the template use it)
    A3        -> recipient
    B61       -> quality certificate date
    E1        -> delivery note number
    Prices (E) and sums (H) are formulas in the template and are not touched.
    """
    for number, quantity in rows.items():
        current_product_row = number + FIRST_PRODUCT_ROW - 1
        ws[f'D{current_product_row}'] = quantity

    ws['G1'] = delivery_date
    ws['A3'] = f'RECIPIENT: {recipient}'
    ws['B61'] = f"Quality certificate date: {delivery_date.strftime('%d.%m.%Y')}"
    ws['E1'] = f'No.: {receipt_number}'


def create_receipt(rows, recipient, delivery_date, template, folder, receipt_number):
    """Open the template, fill it in and save it as a new file in the day's folder.

    The template is opened again for each restaurant, so every note starts empty
    and template.xlsx itself never changes.
    """
    wb = load_workbook(template)
    ws = wb.active

    fill_sheet(ws, rows, recipient, delivery_date, receipt_number)
    file_path = folder / (recipient + '.xlsx')

    wb.save(file_path)      # PermissionError if the file is open in Excel (shown by app.py)


def save_last_number(path, number):
    """Save the last used number.

    Called after EVERY delivery note, so if the program stops halfway,
    the numbers already used are not repeated.
    """
    number = str(number)
    Path(path).write_text(number, encoding="utf-8")


# ── 7. TOTAL FOR THE ACCOUNTING SOFTWARE ──────────────────────────────────────

def group_totals(totals_by_number, groups):
    """Add up the quantities per accounting line. Returns {group name or row number: quantity}.

    Example: cakes are on 4 delivery note rows (22, 23, 24, 25), but the accounting
    software has only 2 lines: 'Cakes premium' (22+24+25) and 'Cakes standard' (23).
    Rows without a group keep their number. Sorted in delivery note order.
    """
    totals_by_line = {}
    for number, amount in sorted(totals_by_number.items()):
        if number in groups:
            line_name = groups[number]
        else:
            line_name = number
        if line_name not in totals_by_line:
            totals_by_line[line_name] = amount
        else:
            totals_by_line[line_name] += amount
    return totals_by_line


def product_breakdown(total_per_product, mapping, groups):
    """Return {group name or row number: {product: quantity}} for the breakdown in TOTAL.

    Uses the SAME keys as group_totals, so write_totals can list each line's products.
    The products on a line add up to the line's number (loaf cakes x2, as on the note).
    """
    breakdown = {}

    for product, quantity in total_per_product.items():
        number = mapping[product]

        if product.startswith(DOUBLE_COUNT_PREFIX):
            quantity = quantity * 2

        if number in groups:
            line_name = groups[number]
        else:
            line_name = number

        if line_name not in breakdown:
            breakdown[line_name] = {}

        breakdown[line_name][product] = quantity

    return breakdown


def format_totals(ws):
    """Format the TOTAL sheet: fonts, widths, borders.

    Called LAST, when all rows are written (otherwise ws.max_row is wrong).
    The colour and bold of the main lines are set in write_totals.
    """
    ws['A1'].font = Font(bold=True, size=14)
    ws['A2'].font = Font(bold=True)
    ws['B2'].font = Font(bold=True)
    ws['C2'].font = Font(bold=True)
    ws.column_dimensions['B'].width = 52
    ws.column_dimensions['A'].width = 5
    ws.column_dimensions['C'].width = 15
    ws.merge_cells('A1:C1')
    ws['A2'].alignment = Alignment(horizontal='center')
    ws['C2'].alignment = Alignment(horizontal='center')
    ws['A1'].alignment = Alignment(horizontal='center')
    ws['B2'].alignment = Alignment(horizontal='center')
    thin = Side(style='thin')
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    ws['A2'].border = border
    ws['B2'].border = border
    ws['C2'].border = border
    ws['C1'].border = border
    ws['A1'].border = border
    ws['B1'].border = border
    # Column B is not centred, so the product indent stays
    for row in range(3, ws.max_row + 1):
        ws.cell(row=row, column=1).alignment = Alignment(horizontal='center')
        ws.cell(row=row, column=3).alignment = Alignment(horizontal='center')
        ws.cell(row=row, column=1).border = border
        ws.cell(row=row, column=2).border = border
        ws.cell(row=row, column=3).border = border


def write_totals(totals_by_line, template, folder, delivery_date, breakdown):
    """Write TOTAL.xlsx: title, items and quantities, then call format_totals.

    Row 1: 'Total for 23.06.2026'
    Row 2: # | Item | Quantity
    Then for each accounting line: a main line (pink, bold, numbered)
    and its products below it (no number, indented).
    """
    template_ws = load_workbook(template).active     # item names come from the template
    wb = Workbook()
    ws = wb.active
    ws.title = 'TOTAL'
    ws['A1'] = f"Total for {delivery_date.strftime('%d.%m.%Y')}"
    ws['A2'] = "#"
    ws['B2'] = "Item"
    ws['C2'] = "Quantity"

    row = 3         # current Excel row (grows on EVERY row)
    number = 1      # number in column A (grows only on main lines)
    fill = PatternFill(fill_type='solid', start_color='FBD9C5')
    for line_name, amount in totals_by_line.items():
        # Line name: the group (text) or the item name from the template (column B)
        if type(line_name) is str:
            ws.cell(row=row, column=2).value = line_name
        else:
            ws.cell(row=row, column=2).value = template_ws.cell(row=line_name + FIRST_PRODUCT_ROW - 1, column=2).value
        ws.cell(row=row, column=1).value = number
        ws.cell(row=row, column=3).value = amount

        # name='Calibri' is needed, otherwise LibreOffice shows another font
        for col in range(1, 4):
            ws.cell(row=row, column=col).fill = fill
            ws.cell(row=row, column=col).font = Font(name='Calibri', bold=True)
        number += 1
        row += 1

        for product, quantity in breakdown[line_name].items():
            ws.cell(row=row, column=2).value = product
            ws.cell(row=row, column=3).value = quantity
            ws.cell(row=row, column=2).alignment = Alignment(indent=2)
            row += 1

    format_totals(ws)
    wb.save(folder / 'TOTAL.xlsx')


# ── 8. RECALCULATING THE SUMS WITH LIBREOFFICE ────────────────────────────────
# openpyxl saves formulas (=D14*E14, =SUM(...)) but does not calculate them.
# Excel calculates them on open, but LibreOffice and file previews (Drive, phone) do not.
# So LibreOffice opens and saves every file in the background, which stores the results.

def find_libreoffice():
    """Return the path to soffice.exe, or None if LibreOffice is not installed."""
    for path in LIBREOFFICE_PATHS:
        if Path(path).exists():
            return path
    return None


def recalculate_sums(folder):
    """Re-save all files in the folder with LibreOffice so the formulas are calculated.

    Does nothing if LibreOffice is not installed (the delivery notes are still correct).
    """
    soffice = find_libreoffice()
    if soffice is None:
        return

    temp = folder / 'temp'
    files = list(folder.glob('*.xlsx'))

    # A separate LibreOffice profile, so it also works when LibreOffice is already open
    profile = Path(tempfile.gettempdir()) / 'delivery_notes_lo_profile'

    # LibreOffice cannot overwrite the file it reads, so it saves to a temp folder
    subprocess.run([soffice, '-env:UserInstallation=' + profile.as_uri(), '--headless', '--calc',
                    '--convert-to', 'xlsx', '--outdir', temp, *files])

    for file in temp.glob('*.xlsx'):
        file.replace(folder / file.name)

    shutil.rmtree(temp, ignore_errors=True)


# ── 9. LOG ────────────────────────────────────────────────────────────────────

def write_log(input_path, receipts_count, first_number, last_number):
    """Add one line to log.txt for every successful run.

    Example: 22.11.2026 11:45 | 23.06. Orders.xlsx | 12 delivery notes | No. 1001-1012
    """
    now = datetime.now().strftime('%d.%m.%Y %H:%M')
    file_name = Path(input_path).name
    line = f"{now} | {file_name} | {receipts_count} delivery notes | No. {first_number}–{last_number}\n"

    with open(LOG_PATH, 'a', encoding='utf-8') as file:
        file.write(line)


def calculate_totals(orders):
    """Return {product: total quantity} across all restaurants (for the TOTAL breakdown)."""
    total_per_product = {}

    for hotel, products in orders.items():
        for product_name, quantity in products.items():
            if product_name not in total_per_product:
                total_per_product[product_name] = quantity
            else:
                total_per_product[product_name] += quantity

    return total_per_product


# ── MAIN ──────────────────────────────────────────────────────────────────────

def main(input_path):
    """Process one order file (one day). Returns (number of delivery notes, day folder).

    Errors are not caught here - app.py shows them as messages in the window.
    """
    # steps 1-4: reading and checks (nothing is saved yet)
    delivery_date = read_delivery_date(input_path)
    orders = read_orders(input_path)
    mapping, groups = read_mapping(MAPPING_PATH)
    missing_products = check_missing_products(orders, mapping)

    if missing_products:
        raise ValueError(
            f'Products missing from the mapping file: {", ".join(missing_products)}. Add them to data/mapping.xlsx (with their delivery note row) and run again.')

    # step 5: the day's folder, e.g. Receipts/23.06.2026 (existing files are overwritten)
    receipts_root = Path(SETTINGS_PATH).read_text(encoding="utf-8").strip()
    folder_date_name = delivery_date.strftime('%d.%m.%Y')
    folder = Path(receipts_root) / folder_date_name
    folder.mkdir(parents=True, exist_ok=True)

    # step 6: the first note today gets the last number + 1
    receipt_number = read_last_number(LAST_NUMBER_PATH)
    first_number = receipt_number + 1

    # step 7: one delivery note per restaurant
    totals_by_number = {}               # {row: quantity} from all restaurants, for TOTAL
    for hotel, products in orders.items():
        receipt_number += 1
        rows = calculate(products, mapping)
        for number, quantity in rows.items():
            if number not in totals_by_number:
                totals_by_number[number] = quantity
            else:
                totals_by_number[number] += quantity
        recipient = create_recipient_name(hotel)
        create_receipt(rows, recipient, delivery_date, TEMPLATE_PATH, folder, receipt_number)
        save_last_number(LAST_NUMBER_PATH, receipt_number)

    # steps 8-9: TOTAL with the product breakdown
    totals_by_line = group_totals(totals_by_number, groups)
    breakdown = product_breakdown(calculate_totals(orders), mapping, groups)
    write_totals(totals_by_line, TEMPLATE_PATH, folder, delivery_date, breakdown)

    # step 10: must run AFTER all files are saved
    recalculate_sums(folder)

    # step 11: last, so the log only has successful runs
    write_log(input_path, len(orders), first_number, receipt_number)

    return len(orders), folder


# Test run from the IDE. Not executed when started from app.py or as .exe.
# Note: every run uses up new numbers from last_number.txt!
if __name__ == "__main__":
    try:
        main("input/23.06. Orders.xlsx")
    except ValueError as error:
        print('Error:', error)
    except PermissionError as error:
        print("Error: the file", error.filename, "is open. Close it and run again.")
    except FileNotFoundError as error:
        print("Error: file not found:", error.filename, "- check the name and the folder.")
