import os
import re
import glob
import pdfplumber
import pytesseract
from dotenv import load_dotenv
from openpyxl import Workbook
from pyzbar.pyzbar import decode as decode_barcode

# ====== 从 .env 读取本地路径配置 ======
# 把下面这些变量填到脚本同目录下的 .env 文件里，不要写死在代码里。
#
# 输入 PDF 支持两种填法，二选一：
#   IN_DIR   —— 一个文件夹路径，脚本会自动处理该文件夹下所有 .pdf 文件
#   IN_PATHS —— 多个 PDF 路径，用英文分号 ; 隔开
# 两个都填的话优先用 IN_DIR。
#
# 需要的变量：TESSERACT_CMD, (IN_DIR 或 IN_PATHS), OUT_PATH, XLSX_PATH
load_dotenv()

TESSERACT_CMD = os.getenv('TESSERACT_CMD')
IN_DIR = os.getenv('IN_DIR')
IN_PATHS = os.getenv('IN_PATHS')
OUT_PATH = os.getenv('OUT_PATH')
XLSX_PATH = os.getenv('XLSX_PATH')

missing = [k for k, v in {
    'TESSERACT_CMD': TESSERACT_CMD,
    'OUT_PATH': OUT_PATH,
    'XLSX_PATH': XLSX_PATH,
}.items() if not v]
if missing:
    raise RuntimeError(
        f"缺少 .env 配置项：{', '.join(missing)}。"
        f"请在脚本同目录下创建 .env 文件并填写这些变量。"
    )

if IN_DIR:
    pdf_files = sorted(glob.glob(os.path.join(IN_DIR, '*.pdf')))
elif IN_PATHS:
    pdf_files = [p.strip() for p in IN_PATHS.split(';') if p.strip()]
else:
    raise RuntimeError(
        "请在 .env 里填写 IN_DIR（PDF 所在文件夹）或 IN_PATHS（多个 PDF 路径，用 ; 分隔）之一。"
    )

if not pdf_files:
    raise RuntimeError("没有找到任何待处理的 PDF，请检查 IN_DIR / IN_PATHS 配置是否正确。")

pytesseract.pytesseract.tesseract_cmd = TESSERACT_CMD
# ============================


GS1_ZIP_PREFIX = re.compile(r'^420\d{5}')


def extract_tracking_from_str(s: str):
    """
    从任意字符串里提取最可能的 tracking number。
    1) 先把数字之间的空白/换行去掉——人眼可读的 tracking 号常按 4 位一组打印，
       比如 "9200 1903 9354 9016 0317 77"，原来直接用 \\d+ findall 会被这些
       空格拆成一堆 4 位、2 位的短数字，永远凑不够 15 位，导致 OCR 兜底
       永远失败。
    2) decode_barcode() 直接扫码拿到的原始数据有时会带 "420" + 5 位目的地
       邮编 这个 GS1 前缀，比如 "420543029200190393549016031999"，
       "42054302" = 420 + 邮编 54302，后面 "9200190393549016031999" 才是
       真正的 tracking number。原来直接取"最长的一串数字"会把前缀也当成
       tracking 的一部分，导致号码多出 8 位。这里先把这种前缀剥掉，再按
       长度筛选。
    """
    s = re.sub(r'(?<=\d)\s+(?=\d)', '', s)
    nums = re.findall(r'\d+', s)
    candidates = []
    for n in nums:
        candidate = GS1_ZIP_PREFIX.sub('', n, count=1)
        if 15 <= len(candidate) <= 34:
            candidates.append(candidate)
    if not candidates:
        return None
    return max(candidates, key=len)


def get_tracking_from_label_page(page, page_index=None):
    """标签页是图片，没有文字层，需要渲染成图片再解码条码拿 tracking number"""
    # 分辨率从 200 提到 300，条码更清晰，decode_barcode 直接解码成功率更高，
    # 减少对下面 OCR 兜底的依赖。
    im = page.to_image(resolution=300)
    pil_img = im.original  # PIL.Image 对象

    # 方案一：直接解码条码（准确、快）
    results = decode_barcode(pil_img)
    for r in results:
        data = r.data.decode('utf-8', errors='ignore')
        t = extract_tracking_from_str(data)
        if t:
            return t

    # 方案二：条码解码失败时，OCR 识别条码下方印刷的数字兜底
    ocr_text = pytesseract.image_to_string(pil_img)
    m = re.search(r'TRACKING[^\n]*\n+([\d \n]{10,60})', ocr_text, re.IGNORECASE)
    if m:
        t = extract_tracking_from_str(m.group(1))
        if t:
            return t

    # 方案三：如果没有 "TRACKING" 关键字定位，退而求其次在全文里找长数字串
    t = extract_tracking_from_str(ocr_text)
    if t:
        return t

    print(f"  [WARN] 标签页{'' if page_index is None else f' #{page_index}'} 条码解码和 OCR 都没找到 tracking number")
    return None


def parse_order_page(text):
    """从订单详情页文字里提取 Order ID / Qty Total / 商品明细 / (如果有的话)Tracking"""
    m = re.search(r'Order ID:\s*(\d+)', text)
    if not m:
        return None
    oid = m.group(1)

    qm = re.search(r'Qty Total:\s*(\d+)', text)
    qty_total = int(qm.group(1)) if qm else 0

    # 有的订单页模板里 tracking number 直接就是文字，比如
    # "Tracking number:9200190393549015971999"，这种直接读文字最准，优先用。
    #
    # 关键修复：pdfplumber 提取文字时，长数字串可能被自动换行拆成两截，
    # 比如 "...9719" 后面跟着单独一行的 "9"。原来的 \d{15,25} 不跨行匹配，
    # 遇到换行会直接截断，导致丢最后一位。
    # 这里改成先跨行（re.DOTALL）抓一段字符，在遇到下一个已知字段名之前
    # 停止，再统一清洗成纯数字。
    tracking = None
    tm = re.search(r'Tracking\s*number:\s*(.{0,40})', text, re.DOTALL)
    if tm:
        chunk = tm.group(1)
        # 遇到下一个字段/表头就切断，避免把商品明细也当成数字来源
        chunk = re.split(r'Product Name|Order ID|Buyer|Created Time|In transit by', chunk)[0]
        digits = re.sub(r'\D', '', chunk)
        if 15 <= len(digits) <= 25:
            tracking = digits

    items = []
    for line in text.splitlines():
        pm = re.match(r'^(.*?)\s+(\S+)\s+(\S+)\s+\$([\d.]+)\s+(\d+)$', line.strip())
        if pm and 'Qty Total' not in line:
            items.append(pm.groups())

    return oid, sorted(items), qty_total, tracking


def parse_one_pdf(pdf_path):
    """解析单个 PDF，返回该文件里的 orders 字典"""
    orders = {}
    pending_tracking = None  # 上一张标签页解码出来的 tracking，还没配对订单页

    with pdfplumber.open(pdf_path) as pdf:
        for i, page in enumerate(pdf.pages):
            text = page.extract_text(layout=True) or ''
            is_order_page = 'Order ID:' in text

            if is_order_page:
                result = parse_order_page(text)
                if result:
                    oid, items, qty_total, tracking_from_text = result
                    # 优先用订单页文字里自带的 tracking；
                    # 如果这页是空白模板没有 tracking，就用前一张标签页图片解出来的号码兜底
                    final_tracking = tracking_from_text or pending_tracking

                    if oid in orders:
                        # 【修复】同一个 Order ID 已经出现过 —— 说明商品行太多，
                        # 这个订单的详情被拆成了好几页 PDF，而每一页的页脚
                        # （Buyer ID 那一行）也印着 "Order ID:"，所以续页会
                        # 被再次判定为订单页，重新解析一次。
                        # 原来的写法是 orders[oid] = {...} 整体覆盖，续页上
                        # 通常没有 "Tracking number:" 字样、也没有 "Qty Total:"，
                        # 于是第一页解出来的 tracking 会被续页的空值冲掉，
                        # 导致这单最终显示"无 tracking"。
                        # 这里改成合并：商品行拼接，tracking / qty_total
                        # 谁非空(非零)就采用谁，不用空值覆盖已有的有效值。
                        existing = orders[oid]
                        existing['items'] = sorted(existing['items'] + items)
                        if qty_total:
                            existing['qty_total'] = qty_total
                        if final_tracking:
                            existing['tracking'] = final_tracking
                    else:
                        orders[oid] = {
                            'items': items,
                            'tracking': final_tracking,
                            'qty_total': qty_total,
                        }
                pending_tracking = None  # 配对完就清空，避免误用到下一单
            else:
                # 标签页（没有 "Order ID:" 文字，通常就是纯图片）
                tracking = get_tracking_from_label_page(page, page_index=i)
                if tracking:
                    pending_tracking = tracking
                # 如果这页解不出条码，也不清空 pending_tracking，
                # 防止有的标签跨了不止一页导致漏配（一般用不上，双保险）

    return orders


def parse_many(pdf_paths):
    """依次解析多个 PDF，合并成一份 orders 字典。
    如果不同文件里出现相同 Order ID（比如同一批订单不小心导出重复了），
    会打印警告并保留后面文件里的那份，不会静默覆盖导致数据对不上。"""
    all_orders = {}
    for path in pdf_paths:
        print(f"正在解析：{path}")
        file_orders = parse_one_pdf(path)
        for oid, o in file_orders.items():
            if oid in all_orders:
                print(f"  警告：Order ID {oid} 在多个文件中重复出现，"
                      f"已用来自 {os.path.basename(path)} 的记录覆盖之前的。")
            all_orders[oid] = o
        print(f"  -> 该文件解析到 {len(file_orders)} 个订单")
    return all_orders


def write_txt(orders, out_path):
    total_books = sum(o['qty_total'] for o in orders.values())
    no_tracking = [oid for oid, o in orders.items() if not o['tracking']]

    with open(out_path, 'w', encoding='utf-8') as f:
        f.write(f"订单总数：{len(orders)}\n")
        f.write(f"总本数：{total_books}\n")
        f.write(f"无 Tracking 的订单数：{len(no_tracking)}\n\n")

        f.write("===== 订单明细（含 Tracking / 本数）=====\n")
        for oid in sorted(orders):
            o = orders[oid]
            f.write(f"\nOrder ID: {oid}  Tracking: {o['tracking']}  本数: {o['qty_total']}\n")
            for name, sku, seller_sku, price, qty in o['items']:
                f.write(f"  {name} | {sku} | {seller_sku} | ${price} | {qty}\n")

    return total_books, no_tracking


def export_xlsx(orders, xlsx_path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Tracking"

    ws['A1'] = 'Tracking'
    ws['B1'] = '本数'

    row = 2
    for oid in sorted(orders):
        o = orders[oid]
        if not o['tracking']:
            continue  # 没有 tracking 的订单跳过；如果想保留空白，把这两行删掉
        cell = ws.cell(row=row, column=1, value=str(o['tracking']))
        cell.number_format = '@'  # 强制文本格式，避免变成科学计数法
        ws.cell(row=row, column=2, value=o['qty_total'])
        row += 1

    ws.column_dimensions['A'].width = 22
    wb.save(xlsx_path)


if __name__ == '__main__':
    orders = parse_many(pdf_files)
    total_books, no_tracking = write_txt(orders, OUT_PATH)
    export_xlsx(orders, XLSX_PATH)

    print(f"\n共处理 {len(pdf_files)} 个 PDF 文件")
    print(f"已生成 {OUT_PATH}，共 {len(orders)} 个订单，{total_books} 本书")
    print(f"已生成 {XLSX_PATH}")
    print(f"其中 {len(no_tracking)} 个订单仍未匹配到 tracking number")