import os
import re
import glob
import threading
import queue
import pdfplumber
import pytesseract
from dotenv import load_dotenv
from openpyxl import Workbook
from pyzbar.pyzbar import decode as decode_barcode

import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext, ttk

# ====== Windows high-DPI support ======
# tkinter doesn't declare itself "high-DPI aware" by default, so Windows treats
# the whole window as a low-resolution bitmap and stretches it to match the
# display's scaling factor (e.g. 125%/150%), which is what makes it look blurry.
# Telling Windows "I'll handle scaling myself" before the window is created
# makes it render at the display's real resolution instead - fonts and buttons
# come out crisp.
# Only applies on Windows; macOS/Linux skip this block (wrapped in try/except
# so it never breaks the app on other platforms).
if os.name == 'nt':
    try:
        import ctypes
        ctypes.windll.shcore.SetProcessDpiAwareness(1)  # PROCESS_SYSTEM_DPI_AWARE
    except Exception:
        try:
            import ctypes
            ctypes.windll.user32.SetProcessDPIAware()  # fallback for older Windows
        except Exception:
            pass

# ====== Optional defaults from .env ======
# Every field in the GUI can be changed on the fly - .env is only there to
# pre-fill defaults so you don't have to re-select them every time.
# If you want that, create a .env file next to this script with:
# TESSERACT_CMD / OUT_DIR / OUT_NAME
load_dotenv()

DEFAULT_TESSERACT_CMD = os.getenv('TESSERACT_CMD', '')
DEFAULT_OUT_DIR = os.getenv('OUT_DIR', '')
DEFAULT_OUT_NAME = os.getenv('OUT_NAME', 'tracking_result')
# ============================


GS1_ZIP_PREFIX = re.compile(r'^420\d{5}')


def extract_tracking_from_str(s: str):
    """
    Pull the most likely tracking number out of an arbitrary string.
    1) Strip whitespace/newlines between digits first - human-readable tracking
       numbers are often printed in groups of 4, e.g. "9200 1903 9354 9016
       0317 77". Running \\d+ findall directly on that would split it into a
       bunch of 4- and 2-digit fragments that never reach 15 digits, which
       made the OCR fallback fail every time.
    2) The raw payload from decode_barcode() sometimes carries a "420" + 5-digit
       destination ZIP GS1 prefix, e.g. "420543029200190393549016031999" -
       "42054302" = 420 + ZIP 54302, and "9200190393549016031999" after that is
       the actual tracking number. Just grabbing "the longest digit run" used
       to include that prefix too, adding 8 extra digits to the number. So we
       strip that prefix first, then filter by length.
    3) Some carriers use alphanumeric tracking numbers with a letter prefix,
       e.g. "GFUS01068417548874" - purely scanning for \\d+ runs would chop
       off the leading letters and leave a digit run that's too short to pass
       the length filter, silently dropping a real tracking number. So we also
       collect alphanumeric runs (letters+digits) as candidates; the GS1 ZIP
       stripping only applies to the pure-digit candidates since it's a
       digits-only convention.
    """
    s = re.sub(r'(?<=[A-Za-z0-9])\s+(?=[A-Za-z0-9])', '', s)
    nums = re.findall(r'\d+', s)
    alnum = re.findall(r'[A-Za-z0-9]+', s)
    candidates = []
    for n in nums:
        candidate = GS1_ZIP_PREFIX.sub('', n, count=1)
        if 15 <= len(candidate) <= 34:
            candidates.append(candidate)
    for a in alnum:
        # only consider ones that actually contain a letter - pure-digit runs
        # are already covered (and better handled) by the loop above
        if any(c.isalpha() for c in a) and 10 <= len(a) <= 34:
            candidates.append(a)
    if not candidates:
        return None
    return max(candidates, key=len)


def get_tracking_from_label_page(page, page_index=None, log=print):
    """A label page is an image with no text layer, so we render it to an
    image and decode the barcode to get the tracking number."""
    im = page.to_image(resolution=300)
    pil_img = im.original  # PIL.Image object

    # Plan A: decode the barcode directly (accurate and fast)
    results = decode_barcode(pil_img)
    for r in results:
        data = r.data.decode('utf-8', errors='ignore')
        t = extract_tracking_from_str(data)
        if t:
            return t

    # Plan B: if barcode decoding fails, OCR the printed digits below the barcode
    ocr_text = pytesseract.image_to_string(pil_img)
    m = re.search(r'TRACKING[^\n]*\n+([\d \n]{10,60})', ocr_text, re.IGNORECASE)
    if m:
        # [\d \n]{10,60} doesn't stop at a blank line, so on labels where the
        # tracking number is followed (after a blank line) by another field
        # that happens to start with a digit - e.g. a buyer nickname like
        # "4everkei" - it kept reading into that field and glued the leading
        # digit onto the end of the tracking number (22 real digits + a
        # stray "4" = 23, which still passed the 15-34 length filter, so it
        # silently produced a wrong-but-plausible-looking tracking number).
        # Cut the captured block at the first blank line so only the
        # tracking number's own lines are kept.
        block = re.split(r'\n\s*\n', m.group(1), maxsplit=1)[0]
        t = extract_tracking_from_str(block)
        if t:
            return t

    # Plan C: no "TRACKING" keyword found - fall back to the longest digit run
    # anywhere in the OCR text
    t = extract_tracking_from_str(ocr_text)
    if t:
        return t

    log(f"  [WARN] label page{'' if page_index is None else f' #{page_index}'}: "
        f"both barcode decoding and OCR failed to find a tracking number")
    return None



def get_recipient_from_label_page(page, page_index=None, log=print):
    """Extract recipient name/address from a USPS label image.

    This version deliberately OCRs only the recipient block (not the whole
    label) and tries several tight crops.  It then chooses the result that has
    a valid City/State/ZIP line plus a street line containing a number.  This
    avoids the 2-D barcode at the left and the tracking barcode below, which
    were the main sources of gibberish in the previous version.
    """
    US_STATES = {
        'AL','AK','AZ','AR','CA','CO','CT','DE','FL','GA','HI','ID','IL','IN','IA',
        'KS','KY','LA','ME','MD','MA','MI','MN','MS','MO','MT','NE','NV','NH','NJ',
        'NM','NY','NC','ND','OH','OK','OR','PA','RI','SC','SD','TN','TX','UT','VT',
        'VA','WA','WV','WI','WY','DC'
    }

    def clean_line(raw):
        line = re.sub(r'\s+', ' ', raw).strip()
        # OCR sometimes invents punctuation/box characters at the left edge.
        line = re.sub(r'^[^A-Za-z0-9#]+', '', line).strip()
        line = re.sub(r'[^A-Za-z0-9#&.\-\'/ ]+$', '', line).strip()
        return line

    def parse_candidate(text):
        lines = []
        for raw in text.splitlines():
            line = clean_line(raw)
            if not line:
                continue
            up = line.upper()
            if 'USPS TRACKING' in up or 'USPS SHIP' in up:
                break
            lines.append(line)

        if len(lines) < 3:
            return None

        # Find City State ZIP from the bottom.  Anchoring at the end lets us
        # tolerate a little OCR junk at the beginning of the city line.
        city_idx = None
        city = state = zipcode = None
        for idx in range(len(lines) - 1, -1, -1):
            m = re.search(r'([A-Za-z][A-Za-z .\'\-]+?)\s+([A-Za-z]{2})\s+(\d{5}(?:-\d{4})?)$', lines[idx])
            if not m:
                continue
            st = m.group(2).upper()
            if st not in US_STATES:
                continue
            city_idx = idx
            city = re.sub(r'^[^A-Za-z]+', '', m.group(1)).strip().upper()
            state = st
            zipcode = m.group(3)
            break

        if city_idx is None or city_idx < 2:
            return None

        before = lines[:city_idx]

        # Address should contain at least one digit. Find the first such line;
        # everything before it is treated as the recipient name. This also
        # handles labels where APT/UNIT appears on a separate address line.
        addr_start = None
        for idx, line in enumerate(before):
            if re.search(r'\d', line):
                addr_start = idx
                break
        if addr_start is None or addr_start == 0:
            return None

        name_lines = before[:addr_start]
        address_lines = before[addr_start:]

        # Normally there is one name line. If OCR split it, join it; remove any
        # accidental single-character fragment produced by a crop edge.
        name_lines = [x for x in name_lines if len(re.sub(r'[^A-Za-z]', '', x)) >= 2]
        if not name_lines:
            return None
        name = ' '.join(name_lines).upper()
        address = ', '.join(address_lines).upper()

        # Reject clearly broken OCR so another crop can be tried instead.
        alpha_name = len(re.sub(r'[^A-Z]', '', name))
        alpha_addr = len(re.sub(r'[^A-Z]', '', address))
        if alpha_name < 3 or alpha_addr < 2:
            return None

        score = 0
        score += 6                         # valid state/ZIP
        score += 4                         # numbered street/address found
        score += min(alpha_name, 20) / 10
        score += min(alpha_addr, 30) / 15
        if 1 <= len(name.split()) <= 6:
            score += 2
        if len(address) <= 80:
            score += 1
        return score, name, address, city, state, zipcode

    try:
        w, h = float(page.width), float(page.height)

        # Tight crops first: start to the right of the small 2-D barcode and
        # stop above the tracking divider. A few variants accommodate slightly
        # different label exports.
        crop_fracs = [
            (0.18, 0.475, 0.97, 0.655),
            (0.18, 0.495, 0.97, 0.655),
            (0.16, 0.475, 0.98, 0.660),
            (0.20, 0.475, 0.98, 0.660),
        ]

        # Try the best crop first and return immediately if it parses cleanly.
        # Only use the fallback crops when OCR fails, which keeps large batches fast.
        for left, top, right, bottom in crop_fracs:
            crop = page.crop((w * left, h * top, w * right, h * bottom))
            pil_img = crop.to_image(resolution=400).original
            text = pytesseract.image_to_string(
                pil_img,
                config='--oem 3 --psm 6 -c preserve_interword_spaces=1'
            )
            parsed = parse_candidate(text)
            if parsed:
                _, name, address, city, state, zipcode = parsed
                return name, address, city, state, zipcode

        log(f"  [WARN] label page{'' if page_index is None else f' #{page_index}'}: "
            f"could not confidently parse recipient name/address")
        return None, None, None, None, None

    except Exception as e:
        log(f"  [WARN] label page{'' if page_index is None else f' #{page_index}'}: "
            f"recipient OCR failed: {e}")
        return None, None, None, None, None

def parse_order_page(text):
    """Extract Order ID / Qty Total / line items / (if present) tracking
    number from an order-detail page's text."""
    m = re.search(r'Order ID:\s*(\d+)', text)
    if not m:
        return None
    oid = m.group(1)

    qm = re.search(r'Qty Total:\s*(\d+)', text)
    qty_total = int(qm.group(1)) if qm else 0

    # Some order-page templates print the tracking number as plain text, e.g.
    # "Tracking number:9200190393549015971999" - reading the text directly is
    # the most reliable source, so it's preferred when available.
    #
    # Important fix: when pdfplumber extracts text, a long digit string can get
    # auto-wrapped across a line break - e.g. "...9719" followed by a lone "9"
    # on the next line. The original \d{15,25} pattern doesn't match across
    # lines, so it would get cut off and drop the last digit.
    # This grabs a chunk across lines (re.DOTALL), stops before the next known
    # field name, then strips it down to alphanumeric only.
    #
    # Second fix: some orders ship via a carrier whose tracking numbers have a
    # letter prefix, e.g. "GFUS01068417548874". The old code stripped
    # everything but digits (re.sub(r'\D', '', chunk)), which chopped "GFUS"
    # off and left only 14 digits - one short of the 15-digit minimum, so the
    # order silently ended up with no tracking number at all. Now we strip
    # whitespace/newlines instead of non-digits, so letter prefixes survive,
    # and widen the length check to cover both the numeric-only case (15-25
    # digits) and the shorter alphanumeric case (10+ chars with a letter in
    # it, e.g. "GFUS" + 15 digits = 19 chars).
    tracking = None
    tm = re.search(r'Tracking\s*number:\s*(.{0,40})', text, re.DOTALL)
    if tm:
        chunk = tm.group(1)
        # Cut off at the next field/header so product details don't get
        # swept in as part of the number
        chunk = re.split(r'Product Name|Order ID|Buyer|Created Time|In transit by', chunk)[0]
        cleaned = re.sub(r'[^A-Za-z0-9]', '', chunk)
        if 15 <= len(cleaned) <= 25:
            tracking = cleaned
        elif 10 <= len(cleaned) <= 25 and any(c.isalpha() for c in cleaned):
            tracking = cleaned

    items = []
    for line in text.splitlines():
        pm = re.match(r'^(.*?)\s+(\S+)\s+(\S+)\s+\$([\d.]+)\s+(\d+)$', line.strip())
        if pm and 'Qty Total' not in line:
            items.append(pm.groups())

    return oid, sorted(items), qty_total, tracking


def parse_one_pdf(pdf_path, log=print):
    """Parse a single PDF and return the orders dict found in it."""
    orders = {}
    pending_tracking = None  # tracking decoded from the previous label page, not yet matched to an order
    pending_recipient_name = None
    pending_recipient_address = None
    pending_recipient_city = None
    pending_recipient_state = None
    pending_recipient_zipcode = None

    with pdfplumber.open(pdf_path) as pdf:
        for i, page in enumerate(pdf.pages):
            text = page.extract_text(layout=True) or ''
            is_order_page = 'Order ID:' in text

            if is_order_page:
                result = parse_order_page(text)
                if result:
                    oid, items, qty_total, tracking_from_text = result
                    # Prefer the tracking number embedded in the order page's
                    # text; if this is a blank template with no tracking, fall
                    # back to the number decoded from the previous label page
                    final_tracking = tracking_from_text or pending_tracking

                    if oid in orders:
                        # [Fix] Same Order ID seen again - this means the item
                        # list was long enough that the order details spilled
                        # onto multiple PDF pages, and each page's footer (the
                        # Buyer ID line) also prints "Order ID:", so the
                        # continuation page gets misclassified as another order
                        # page and re-parsed.
                        # The original code just did orders[oid] = {...},
                        # overwriting everything - continuation pages usually
                        # have no "Tracking number:" text and no "Qty Total:",
                        # so the tracking number found on the first page would
                        # get wiped out by the continuation page's empty value,
                        # making the order show up as "no tracking" at the end.
                        # This merges instead: concatenate the item lists, and
                        # only take a non-empty/non-zero value for tracking /
                        # qty_total - never overwrite a valid existing value
                        # with an empty one.
                        existing = orders[oid]
                        existing['items'] = sorted(existing['items'] + items)
                        if qty_total:
                            existing['qty_total'] = qty_total
                        if final_tracking:
                            existing['tracking'] = final_tracking
                        if pending_recipient_name:
                            existing['recipient_name'] = pending_recipient_name
                        if pending_recipient_address:
                            existing['recipient_address'] = pending_recipient_address
                        if pending_recipient_city:
                            existing['recipient_city'] = pending_recipient_city
                        if pending_recipient_state:
                            existing['recipient_state'] = pending_recipient_state
                        if pending_recipient_zipcode:
                            existing['recipient_zipcode'] = pending_recipient_zipcode
                    else:
                        orders[oid] = {
                            'items': items,
                            'tracking': final_tracking,
                            'qty_total': qty_total,
                            'recipient_name': pending_recipient_name,
                            'recipient_address': pending_recipient_address,
                            'recipient_city': pending_recipient_city,
                            'recipient_state': pending_recipient_state,
                            'recipient_zipcode': pending_recipient_zipcode,
                        }
                pending_tracking = None  # clear once matched, so it isn't reused for the next order
                pending_recipient_name = None
                pending_recipient_address = None
                pending_recipient_city = None
                pending_recipient_state = None
                pending_recipient_zipcode = None
            else:
                # Label page (no "Order ID:" text, usually just an image)
                tracking = get_tracking_from_label_page(page, page_index=i, log=log)
                if tracking:
                    pending_tracking = tracking
                recipient_name, recipient_address, recipient_city, recipient_state, recipient_zipcode = get_recipient_from_label_page(page, page_index=i, log=log)
                if recipient_name:
                    pending_recipient_name = recipient_name
                if recipient_address:
                    pending_recipient_address = recipient_address
                if recipient_city:
                    pending_recipient_city = recipient_city
                if recipient_state:
                    pending_recipient_state = recipient_state
                if recipient_zipcode:
                    pending_recipient_zipcode = recipient_zipcode
                # If the barcode can't be decoded, don't clear pending_tracking -
                # in case a label spans more than one page (rarely needed, but
                # cheap insurance)

    return orders


def parse_many(pdf_paths, log=print, progress=None):
    """Parse multiple PDFs in order and merge them into one orders dict.
    If the same Order ID shows up in more than one file (e.g. the same batch
    got exported twice by mistake), log a warning and keep the record from
    the later file rather than silently overwriting it, which could leave
    the data inconsistent.

    If given, progress(done, total) is called after each file finishes so
    the caller (the UI) can drive a percentage progress bar."""
    total = len(pdf_paths)
    all_orders = {}
    for i, path in enumerate(pdf_paths, start=1):
        log(f"Parsing: {path}")
        file_orders = parse_one_pdf(path, log=log)
        for oid, o in file_orders.items():
            if oid in all_orders:
                log(f"  Warning: Order ID {oid} appears in more than one file - "
                    f"using the record from {os.path.basename(path)} instead of the earlier one.")
            all_orders[oid] = o
        log(f"  -> found {len(file_orders)} orders in this file")
        if progress:
            progress(i, total)
    return all_orders


def write_txt(orders, out_path):
    total_books = sum(o['qty_total'] for o in orders.values())
    no_tracking = [oid for oid, o in orders.items() if not o['tracking']]

    with open(out_path, 'w', encoding='utf-8') as f:
        f.write(f"Total orders: {len(orders)}\n")
        f.write(f"Total books: {total_books}\n")
        f.write(f"Orders missing tracking: {len(no_tracking)}\n\n")

        f.write("===== Order details (with tracking / quantity) =====\n")
        for oid in sorted(orders):
            o = orders[oid]
            f.write(f"\nOrder ID: {oid}  Tracking: {o['tracking']}  Qty: {o['qty_total']}\n")
            f.write(f"  Recipient: {o.get('recipient_name') or ''} | {o.get('recipient_address') or ''} | {o.get('recipient_city') or ''} | {o.get('recipient_state') or ''} | {o.get('recipient_zipcode') or ''}\n")
            for name, sku, seller_sku, price, qty in o['items']:
                f.write(f"  {name} | {sku} | {seller_sku} | ${price} | {qty}\n")

    return total_books, no_tracking


def excel_text(value):
    """Write OCR text as literal Excel text, never as a formula."""
    if value is None:
        return ''
    s = str(value)
    if s.startswith(('=', '+', '-', '@')):
        return "'" + s
    return s


def export_xlsx(orders, xlsx_path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Tracking"

    ws['A1'] = 'Tracking'
    ws['B1'] = 'Qty'
    ws['C1'] = 'Recipient Name'
    ws['D1'] = 'Address'
    ws['E1'] = 'City'
    ws['F1'] = 'State'
    ws['G1'] = 'Zipcode'

    row = 2
    for oid in sorted(orders):
        o = orders[oid]
        if not o['tracking']:
            continue  # skip orders with no tracking; delete these two lines to keep them as blanks instead
        cell = ws.cell(row=row, column=1, value=str(o['tracking']))
        cell.number_format = '@'  # force text format so it doesn't turn into scientific notation
        ws.cell(row=row, column=2, value=o['qty_total'])
        ws.cell(row=row, column=3, value=excel_text(o.get('recipient_name')))
        ws.cell(row=row, column=4, value=excel_text(o.get('recipient_address')))
        ws.cell(row=row, column=5, value=excel_text(o.get('recipient_city')))
        ws.cell(row=row, column=6, value=excel_text(o.get('recipient_state')))
        zip_cell = ws.cell(row=row, column=7, value=excel_text(o.get('recipient_zipcode')))
        zip_cell.number_format = '@'
        row += 1

    ws.column_dimensions['A'].width = 24
    ws.column_dimensions['B'].width = 10
    ws.column_dimensions['C'].width = 28
    ws.column_dimensions['D'].width = 38
    ws.column_dimensions['E'].width = 24
    ws.column_dimensions['F'].width = 10
    ws.column_dimensions['G'].width = 14
    wb.save(xlsx_path)


# ====================== Everything below is the tkinter UI ======================
# The core parsing logic (the functions above) is untouched. The UI only:
#   1. Lets the user pick files / a folder via native OS dialogs
#   2. Lets the user pick an output folder + output filename
#   3. Runs parse_many() on a background thread so the UI doesn't freeze,
#      streaming the log into a text box in real time
#   4. Calls write_txt / export_xlsx once done - identical to the original
#      command-line version

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Tracking Number Extractor")
        self.geometry("900x760")
        self.minsize(640, 520)

        self.pdf_files = []          # full paths of the selected PDFs
        self.selected_folder = None  # set when picked via "Select a folder", else None
        self.out_dir = tk.StringVar(value=DEFAULT_OUT_DIR)
        self.out_name = tk.StringVar(value=DEFAULT_OUT_NAME)
        self.tesseract_cmd = tk.StringVar(value=DEFAULT_TESSERACT_CMD)

        self._log_queue = queue.Queue()
        self._progress_queue = queue.Queue()
        self._build_ui()
        self.after(100, self._poll_log_queue)
        self.after(100, self._poll_progress_queue)

    def _build_ui(self):
        pad = {'padx': 10, 'pady': 6}

        # --- Select PDFs ---
        frame1 = ttk.LabelFrame(self, text="1. Select the PDFs to process")
        frame1.pack(fill='x', **pad)

        btn_row = ttk.Frame(frame1)
        btn_row.pack(fill='x', padx=8, pady=6)
        ttk.Button(btn_row, text="Select files (multiple)", command=self.pick_files).pack(side='left', padx=(0, 8))
        ttk.Button(btn_row, text="Select a folder", command=self.pick_folder).pack(side='left', padx=(0, 8))
        ttk.Button(btn_row, text="Clear selection", command=self.clear_files).pack(side='left')

        self.file_count_label = ttk.Label(frame1, text="No files selected yet")
        self.file_count_label.pack(anchor='w', padx=8, pady=(0, 4))

        # Shows the full path of every selected PDF, so the user can verify
        # exactly which files (and which folder) were picked before running.
        list_row = ttk.Frame(frame1)
        list_row.pack(fill='both', expand=True, padx=8, pady=(0, 8))
        list_scroll = ttk.Scrollbar(list_row, orient='vertical')
        self.file_listbox = tk.Listbox(
            list_row, height=6, yscrollcommand=list_scroll.set, activestyle='none'
        )
        list_scroll.config(command=self.file_listbox.yview)
        self.file_listbox.pack(side='left', fill='both', expand=True)
        list_scroll.pack(side='left', fill='y')

        # --- Output settings ---
        frame2 = ttk.LabelFrame(self, text="2. Output settings")
        frame2.pack(fill='x', **pad)

        out_dir_row = ttk.Frame(frame2)
        out_dir_row.pack(fill='x', padx=8, pady=6)
        ttk.Label(out_dir_row, text="Output folder:", width=14).pack(side='left')
        ttk.Entry(out_dir_row, textvariable=self.out_dir).pack(side='left', fill='x', expand=True, padx=(0, 8))
        ttk.Button(out_dir_row, text="Browse…", command=self.pick_out_dir).pack(side='left')

        out_name_row = ttk.Frame(frame2)
        out_name_row.pack(fill='x', padx=8, pady=(0, 8))
        ttk.Label(out_name_row, text="File name:", width=14).pack(side='left')
        ttk.Entry(out_name_row, textvariable=self.out_name).pack(side='left', fill='x', expand=True)
        ttk.Label(out_name_row, text="(generates .txt and .xlsx)").pack(side='left', padx=(8, 0))

        # --- Tesseract path ---
        frame3 = ttk.LabelFrame(self, text="3. Tesseract path (optional - leave blank if it's already on PATH)")
        frame3.pack(fill='x', **pad)
        tess_row = ttk.Frame(frame3)
        tess_row.pack(fill='x', padx=8, pady=6)
        ttk.Entry(tess_row, textvariable=self.tesseract_cmd).pack(side='left', fill='x', expand=True, padx=(0, 8))
        ttk.Button(tess_row, text="Browse…", command=self.pick_tesseract).pack(side='left')

        # --- Run ---
        run_row = ttk.Frame(self)
        run_row.pack(fill='x', **pad)
        self.run_btn = ttk.Button(run_row, text="Start", command=self.start_processing)
        self.run_btn.pack(side='left')
        self.progress = ttk.Progressbar(run_row, mode='determinate', maximum=100, value=0)
        self.progress.pack(side='left', fill='x', expand=True, padx=(10, 8))
        self.progress_label = ttk.Label(run_row, text="0%", width=5, anchor='e')
        self.progress_label.pack(side='left')

        # --- Log ---
        frame4 = ttk.LabelFrame(self, text="Log / results")
        frame4.pack(fill='both', expand=True, **pad)
        self.log_box = scrolledtext.ScrolledText(frame4, height=14, state='disabled', wrap='word')
        self.log_box.pack(fill='both', expand=True, padx=8, pady=8)

    # ---------- Pickers ----------

    def pick_files(self):
        paths = filedialog.askopenfilenames(
            title="Select PDF files",
            filetypes=[("PDF files", "*.pdf")],
        )
        if paths:
            self.pdf_files = list(paths)
            self.selected_folder = None
            self._refresh_file_count()

    def pick_folder(self):
        folder = filedialog.askdirectory(title="Select a folder containing PDFs")
        if not folder:
            return
        found = sorted(glob.glob(os.path.join(folder, '*.pdf')))
        # Show the picked folder regardless of whether PDFs were found in it -
        # previously an empty result left the old "No files selected yet"
        # state on screen with no indication of which folder was even picked,
        # making it look like the pick silently did nothing.
        self.pdf_files = found
        self.selected_folder = folder
        self._refresh_file_count()
        if not found:
            messagebox.showwarning(
                "No PDFs found",
                f"No .pdf files found directly in:\n{folder}\n\n"
                f"(Only the top level is checked, not subfolders.)"
            )

    def clear_files(self):
        self.pdf_files = []
        self.selected_folder = None
        self._refresh_file_count()

    def _refresh_file_count(self):
        self.file_count_label.config(text=f"{len(self.pdf_files)} PDF file(s) selected")
        # Repopulate the listbox: a folder pick collapses to a single summary
        # line (the folder address) instead of listing every PDF inside it;
        # an individual-files pick still lists each file's full path.
        self.file_listbox.delete(0, 'end')
        if self.selected_folder:
            self.file_listbox.insert(
                'end', f"{self.selected_folder}  ({len(self.pdf_files)} PDF files)"
            )
        else:
            for p in self.pdf_files:
                self.file_listbox.insert('end', p)

    def pick_out_dir(self):
        folder = filedialog.askdirectory(title="Select output folder")
        if folder:
            self.out_dir.set(folder)

    def pick_tesseract(self):
        path = filedialog.askopenfilename(title="Select the tesseract executable")
        if path:
            self.tesseract_cmd.set(path)

    # ---------- Logging ----------

    def log(self, msg):
        # This gets called from the background thread. tkinter widgets can't
        # be touched directly from another thread, so messages go into a
        # queue and the main thread drains it on a timer via after().
        self._log_queue.put(msg)

    def _poll_log_queue(self):
        while not self._log_queue.empty():
            msg = self._log_queue.get_nowait()
            self.log_box.config(state='normal')
            self.log_box.insert('end', msg + "\n")
            self.log_box.see('end')
            self.log_box.config(state='disabled')
        self.after(100, self._poll_log_queue)

    def _report_progress(self, done, total):
        # Called from the background thread (via parse_many's progress
        # callback) - can't touch the ttk widgets directly from there, so
        # just like log(), push onto a queue and let the main thread's
        # after()-loop apply it.
        percent = int(done * 100 / total) if total else 0
        self._progress_queue.put(percent)

    def _poll_progress_queue(self):
        latest = None
        while not self._progress_queue.empty():
            latest = self._progress_queue.get_nowait()
        if latest is not None:
            self.progress['value'] = latest
            self.progress_label.config(text=f"{latest}%")
        self.after(100, self._poll_progress_queue)

    # ---------- Run ----------

    def start_processing(self):
        if not self.pdf_files:
            messagebox.showwarning("No files", "Please select the PDF files or a folder to process first.")
            return
        if not self.out_dir.get().strip():
            messagebox.showwarning("No output folder", "Please select an output folder first.")
            return

        self.run_btn.config(state='disabled')
        self.progress['value'] = 0
        self.progress_label.config(text="0%")
        self.log_box.config(state='normal')
        self.log_box.delete('1.0', 'end')
        self.log_box.config(state='disabled')

        t = threading.Thread(target=self._run_job, daemon=True)
        t.start()

    def _run_job(self):
        try:
            if self.tesseract_cmd.get().strip():
                pytesseract.pytesseract.tesseract_cmd = self.tesseract_cmd.get().strip()

            out_dir = self.out_dir.get().strip()
            out_name = re.sub(r'[\\/:*?"<>|]', "_", self.out_name.get().strip() or "tracking_result")
            os.makedirs(out_dir, exist_ok=True)
            txt_path = os.path.join(out_dir, f"{out_name}.txt")
            xlsx_path = os.path.join(out_dir, f"{out_name}.xlsx")

            orders = parse_many(self.pdf_files, log=self.log, progress=self._report_progress)
            total_books, no_tracking = write_txt(orders, txt_path)
            export_xlsx(orders, xlsx_path)

            self.log("")
            self.log(f"Processed {len(self.pdf_files)} PDF file(s)")
            self.log(f"Wrote {txt_path} - {len(orders)} orders, {total_books} books")
            self.log(f"Wrote {xlsx_path}")
            self.log(f"{len(no_tracking)} order(s) still have no tracking number")

            self.after(0, lambda: messagebox.showinfo(
                "Done",
                f"Total orders: {len(orders)}\nTotal books: {total_books}\nMissing tracking: {len(no_tracking)}\n\n"
                f"Saved to:\n{txt_path}\n{xlsx_path}"
            ))
        except Exception as e:
            self.log(f"[ERROR] {e}")
            self.after(0, lambda: messagebox.showerror("Processing failed", str(e)))
        finally:
            self.after(0, self._job_finished)

    def _job_finished(self):
        self.run_btn.config(state='normal')


if __name__ == '__main__':
    app = App()
    app.mainloop()