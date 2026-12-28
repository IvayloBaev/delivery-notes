# Delivery Notes – Excel Orders to Delivery Notes

A small Windows desktop app that turns one daily order table into a ready delivery note for every restaurant, plus a TOTAL summary for the accounting software.

It was built for a real pastry workshop that supplies a group of hotel restaurants. Before, the notes were typed by hand from the order table, which took most of a working day. Now it takes one click.

> All names, products, prices and company details in this repository are **fictional sample data**.

![Delivery note](images/delivery_note.png)

## What it does

1. Takes the daily order table (restaurants × products) — the delivery date comes from the file name, e.g. `23.06. Orders.xlsx`
2. Maps every product to its row on the delivery note (several products can share one row)
3. Applies the business rules, e.g. loaf cakes are counted ×2 (ordered whole, delivered in halves)
4. Creates one delivery note per restaurant from the Excel template, with date, recipient and a running number
5. Creates `TOTAL.xlsx`: quantities grouped the way they are entered in the accounting software, with a per-product breakdown
6. Recalculates all formulas with LibreOffice (if installed), so the sums show correctly in any viewer
7. Writes a line to `log.txt` for every run

![TOTAL summary](images/total.png)

## Safety checks

The program stops with a clear message instead of producing wrong documents when:

- the file name has no delivery date
- an ordered product is not in the mapping file (checked **before** any note is created or any number is used)
- a quantity is not a number (e.g. `3pcs`)
- a product name is empty but has ordered quantities
- an output file is still open in Excel

Restaurants with no orders that day get no delivery note.

## How to run

```
pip install -r requirements.txt
python app.py
```

Then **Choose file** → pick a table from `input/` → **Make delivery notes** → **Open folder**.

The notes are saved in `Receipts/<date>/`. Every run continues the numbering from `last_number.txt` (starts at 1000 in this sample).

Try `input/06.07. Orders - unknown products.xlsx` to see the check for products missing from the mapping.

## Project files

| File | What it is |
|---|---|
| `app.py` | The window (Tkinter) |
| `main.py` | All the logic: reading, delivery notes, TOTAL, log |
| `data/template.xlsx` | The empty delivery note with prices and formulas |
| `data/mapping.xlsx` | Product → delivery note row → accounting group |
| `settings.txt` | Output folder |
| `last_number.txt` | Last delivery note number used |
| `input/` | Sample order tables |

New product → new row in `data/mapping.xlsx`. New prices → column E in `data/template.xlsx`. No code changes needed.

## Build the .exe

```
pip install pyinstaller
py -m PyInstaller --onefile --windowed --icon=data/app_icon.ico --name DeliveryNotes app.py
```

Copy `dist/DeliveryNotes.exe` next to `data/`, `settings.txt` and `last_number.txt`.

## Built with

Python · openpyxl · Tkinter · PyInstaller · LibreOffice (headless, optional)
