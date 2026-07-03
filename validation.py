"""
Core stock validation logic.
Takes raw file bytes for each marketplace / warehouse file and produces
a single formatted Excel workbook comparing "Expected Stock" (from Graas
StockValidation reports) against the live stock held on each marketplace.
"""
import io
import zipfile

import numpy as np
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.utils.dataframe import dataframe_to_rows

# ---------------------------------------------------------------------------
# Styling constants
# ---------------------------------------------------------------------------
NAVY = 'FF1F3864'
WHITE_FONT = Font(color='FFFFFFFF', bold=True, name='Arial', size=11)
BODY_FONT = Font(name='Arial', size=10)
BORDER = Border(*(Side(style='thin', color='FFBFBFBF'),) * 4)
ALT_FILL = PatternFill('solid', fgColor='FFF2F7FB')
GREEN_FILL = PatternFill('solid', fgColor='FFC6EFCE')
GREEN_FONT = Font(color='FF375623', name='Arial', size=10)
RED_FILL = PatternFill('solid', fgColor='FFFFC7CE')
RED_FONT = Font(color='FF9C0006', name='Arial', size=10)
ORANGE_FILL = PatternFill('solid', fgColor='FFFFEB9C')
ORANGE_FONT = Font(color='FF7D4800', name='Arial', size=10)
GREY_FILL = PatternFill('solid', fgColor='FFD9D9D9')
GREY_FONT = Font(color='FF595959', name='Arial', size=10)


# ---------------------------------------------------------------------------
# Small helpers
# ---------------------------------------------------------------------------
def clean_key(series: pd.Series) -> pd.Series:
    return series.astype(str).str.strip()


def get_remark(expected, mp_stock, not_found_label):
    if pd.isna(mp_stock):
        return 'Mismatch', not_found_label
    exp, mp = int(expected), int(mp_stock)
    if exp == 0 and mp > 0:
        return 'Mismatch', 'UPDATE 0'
    if exp > 0 and mp == 0:
        return 'Mismatch', 'UPDATE STOCK'
    if exp != mp:
        return 'Mismatch', 'Stock Mismatch'
    return 'Match', 'TRUE'


def fix_shopee_xlsx(file_bytes: bytes) -> bytes:
    """Shopee's mass-update export ships with an invalid activePane value
    that openpyxl refuses to parse. Patch it in-memory."""
    src = io.BytesIO(file_bytes)
    dst = io.BytesIO()
    with zipfile.ZipFile(src, 'r') as zin, zipfile.ZipFile(dst, 'w', zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename.endswith('.xml') or item.filename.endswith('.rels'):
                text = data.decode('utf-8')
                for old, new in [('bottom_left', 'bottomLeft'), ('top_left', 'topLeft'),
                                  ('bottom_right', 'bottomRight'), ('top_right', 'topRight')]:
                    text = text.replace(f'activePane="{old}"', f'activePane="{new}"')
                    text = text.replace(f'pane="{old}"', f'pane="{new}"')
                data = text.encode('utf-8')
            zout.writestr(item, data)
    return dst.getvalue()


def process_marketplace(sv_bytes: bytes, lookup: dict, not_found_label: str, has_live_file: bool):
    """Read a Graas StockValidation CSV and compare against a live-stock lookup dict."""
    df = pd.read_csv(io.BytesIO(sv_bytes))
    df.rename(columns={'Difference': 'Original Difference'}, inplace=True)
    df['Seller SKU'] = clean_key(df['Seller SKU'])
    df['Expected Stock'] = pd.to_numeric(df['Expected Stock'], errors='coerce').fillna(0).astype(int)

    if has_live_file:
        df['Marketplace Stock'] = df['Seller SKU'].map(lookup)
        results = df.apply(lambda r: get_remark(r['Expected Stock'], r['Marketplace Stock'], not_found_label), axis=1)
        df['Status_Result'] = [r[0] for r in results]
        df['Remark'] = [r[1] for r in results]
        df['Difference'] = df['Marketplace Stock'] - df['Expected Stock']
    else:
        df['Marketplace Stock'] = np.nan
        df['Status_Result'] = 'N/A'
        df['Remark'] = 'NO LIVE FILE'
        df['Difference'] = np.nan
    return df


# ---------------------------------------------------------------------------
# Per-marketplace live-stock lookups
# ---------------------------------------------------------------------------
def build_lazada_lookup(price_bytes: bytes) -> dict:
    df = pd.read_excel(io.BytesIO(price_bytes), sheet_name='template', header=0, skiprows=[1, 2, 3])
    df['SellerSKU'] = clean_key(df['SellerSKU'])
    df['Quantity'] = pd.to_numeric(df['Quantity'], errors='coerce').fillna(0).astype(int)
    return df.groupby('SellerSKU')['Quantity'].sum().to_dict()


def build_shopee_lookup(mass_bytes: bytes) -> dict:
    fixed = fix_shopee_xlsx(mass_bytes)
    df = pd.read_excel(io.BytesIO(fixed), header=2, skiprows=[3, 4, 5])
    df = df.dropna(subset=['SKU'])
    df['SKU'] = clean_key(df['SKU'])
    df['Stock'] = pd.to_numeric(df['Stock'], errors='coerce').fillna(0).astype(int)
    return df.groupby('SKU')['Stock'].sum().to_dict()


def build_shopify_lookup(inv_bytes: bytes) -> dict:
    df = pd.read_csv(io.BytesIO(inv_bytes))
    df['SKU'] = clean_key(df['SKU'])
    df['On hand (current)'] = pd.to_numeric(df['On hand (current)'], errors='coerce').fillna(0).astype(int)
    return df.groupby('SKU')['On hand (current)'].sum().to_dict()


def build_tiktok_lookup(batchedit_bytes: bytes) -> dict:
    df = pd.read_excel(io.BytesIO(batchedit_bytes), header=2, skiprows=[3, 4])
    df.columns = ['Product ID', 'Category', 'Product Name', 'SKU ID',
                  'Variation Option', 'Price', 'Quantity', 'Seller SKU']
    df['Seller SKU'] = clean_key(df['Seller SKU'])
    df['Quantity'] = pd.to_numeric(df['Quantity'], errors='coerce').fillna(0).astype(int)
    return df.groupby('Seller SKU')['Quantity'].sum().to_dict()


def build_warehouse_frame(mp_bytes: bytes | None, dtc_bytes: bytes | None, marketplace_frames: dict) -> pd.DataFrame | None:
    """Combine the MP + DTC pivot-style warehouse inventory reports, keyed by
    Product ID / JDE code, and cross-reference against total expected stock
    across all uploaded marketplaces."""
    if mp_bytes is None and dtc_bytes is None:
        return None

    frames = []
    if mp_bytes is not None:
        mp_df = _read_warehouse_pivot(mp_bytes)
        mp_df = mp_df.rename(columns={'Total': 'MP Warehouse Stock'})
        frames.append(mp_df[['Product ID', 'Product Name', 'JDE', 'MP Warehouse Stock']])
    if dtc_bytes is not None:
        dtc_df = _read_warehouse_pivot(dtc_bytes)
        dtc_df = dtc_df.rename(columns={'Total': 'DTC Warehouse Stock'})
        frames.append(dtc_df[['Product ID', 'Product Name', 'JDE', 'DTC Warehouse Stock']])

    wh = frames[0]
    for f in frames[1:]:
        wh = pd.merge(wh, f, on=['Product ID', 'Product Name', 'JDE'], how='outer')

    for col in ('MP Warehouse Stock', 'DTC Warehouse Stock'):
        if col not in wh.columns:
            wh[col] = 0
        wh[col] = wh[col].fillna(0).astype(int)

    wh['Total Warehouse Stock'] = wh['MP Warehouse Stock'] + wh['DTC Warehouse Stock']

    exp_frames = []
    for name, df in marketplace_frames.items():
        tmp = df[['Seller SKU', 'Expected Stock']].copy()
        exp_frames.append(tmp)
    if exp_frames:
        exp_all = pd.concat(exp_frames, ignore_index=True)
        exp_sum = (exp_all.groupby('Seller SKU', as_index=False)['Expected Stock'].sum()
                   .rename(columns={'Expected Stock': 'Total Expected Stock (All Marketplaces)'}))
        wh = pd.merge(wh, exp_sum, left_on='Product ID', right_on='Seller SKU', how='left')
        wh.drop(columns=['Seller SKU'], inplace=True)
        wh['Warehouse vs Expected Diff'] = wh['Total Warehouse Stock'] - wh['Total Expected Stock (All Marketplaces)']

    return wh


def _read_warehouse_pivot(file_bytes: bytes) -> pd.DataFrame:
    """MP / DTC inventory reports are exported as a pivot table: two blank
    rows, a 'Sum of Qty Available' label, then the real header row."""
    bio = io.BytesIO(file_bytes)
    xl = pd.ExcelFile(bio)
    # first sheet holds the pre-aggregated pivot (Product ID, Product Name, JDE, Total)
    sheet = xl.sheet_names[0]
    df = pd.read_excel(xl, sheet_name=sheet, header=3)
    df['Product ID'] = clean_key(df['Product ID'])
    return df


# ---------------------------------------------------------------------------
# Workbook writer
# ---------------------------------------------------------------------------
def _style_header(ws, ncols):
    for c in range(1, ncols + 1):
        cell = ws.cell(row=1, column=c)
        cell.fill = PatternFill('solid', fgColor=NAVY)
        cell.font = WHITE_FONT
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    ws.row_dimensions[1].height = 36
    ws.freeze_panes = 'A2'


def _autofit(ws, df):
    for i, col in enumerate(df.columns, 1):
        maxlen = max([len(str(col))] + [len(str(v)) for v in df[col].astype(str).values[:2000]])
        ws.column_dimensions[get_column_letter(i)].width = min(maxlen + 3, 40)


def _write_df(ws, df):
    for r_idx, row in enumerate(dataframe_to_rows(df, index=False, header=True), 1):
        for c_idx, val in enumerate(row, 1):
            cell = ws.cell(row=r_idx, column=c_idx, value=val)
            if r_idx > 1:
                cell.font = BODY_FONT
                cell.border = BORDER
                if r_idx % 2 == 0:
                    cell.fill = ALT_FILL
    _style_header(ws, len(df.columns))
    _autofit(ws, df)
    ws.auto_filter.ref = ws.dimensions


def _color_remark_col(ws, df, colname):
    if colname not in df.columns:
        return
    col_idx = list(df.columns).index(colname) + 1
    for r in range(2, len(df) + 2):
        val = str(ws.cell(row=r, column=col_idx).value)
        cell = ws.cell(row=r, column=col_idx)
        if val == 'TRUE':
            cell.fill, cell.font = GREEN_FILL, GREEN_FONT
        elif val == 'Stock Mismatch':
            cell.fill, cell.font = RED_FILL, RED_FONT
        elif val in ('UPDATE 0', 'UPDATE STOCK'):
            cell.fill, cell.font = ORANGE_FILL, ORANGE_FONT
        elif val.startswith('NOT IN') or val == 'NO LIVE FILE':
            cell.fill, cell.font = GREY_FILL, GREY_FONT


def _kpi_block(ws, start_row, title, df, not_found_label, has_live):
    ws.cell(row=start_row, column=1, value=title).font = Font(bold=True, size=12, color='FFFFFFFF', name='Arial')
    ws.cell(row=start_row, column=1).fill = PatternFill('solid', fgColor=NAVY)
    ws.cell(row=start_row, column=2).fill = PatternFill('solid', fgColor=NAVY)
    total = len(df)
    if not has_live:
        ws.cell(row=start_row + 1, column=1, value='Total SKUs').font = BODY_FONT
        ws.cell(row=start_row + 1, column=2, value=total).font = BODY_FONT
        ws.cell(row=start_row + 2, column=1, value='Status').font = BODY_FONT
        c = ws.cell(row=start_row + 2, column=2, value='No live marketplace stock file uploaded')
        c.font = GREY_FONT
        return start_row + 4

    matched = int((df['Remark'] == 'TRUE').sum())
    stock_mismatch = int((df['Remark'] == 'Stock Mismatch').sum())
    upd0 = int((df['Remark'] == 'UPDATE 0').sum())
    updstock = int((df['Remark'] == 'UPDATE STOCK').sum())
    not_found = int((df['Remark'] == not_found_label).sum())
    issues = total - matched
    accuracy = round(matched / total * 100, 1) if total else 0
    rows = [
        ('Total SKUs', total, None),
        ('Matched', matched, GREEN_FONT),
        ('Stock Mismatch', stock_mismatch, RED_FONT),
        ('UPDATE 0', upd0, ORANGE_FONT),
        ('UPDATE STOCK', updstock, ORANGE_FONT),
        (not_found_label, not_found, GREY_FONT),
        ('Total Issues', issues, RED_FONT),
        ('Accuracy %', f'{accuracy}%', None),
    ]
    r = start_row + 1
    for label, val, font in rows:
        ws.cell(row=r, column=1, value=label).font = BODY_FONT
        vcell = ws.cell(row=r, column=2, value=val)
        vcell.font = font if font else Font(bold=True, name='Arial', size=10)
        r += 1
    return r + 1


def build_workbook(marketplace_results: dict, warehouse_df: pd.DataFrame | None) -> bytes:
    """
    marketplace_results: dict of name -> (df, not_found_label, has_live_file)
      e.g. {'Lazada': (df, 'NOT IN LAZADA', True), ...}
    Only marketplaces actually present (uploaded) should be included.
    """
    wb = Workbook()
    wb.remove(wb.active)

    # Summary sheet
    ws_sum = wb.create_sheet('Summary')
    ws_sum.column_dimensions['A'].width = 22
    ws_sum.column_dimensions['B'].width = 45
    row = 1
    for name, (df, not_found_label, has_live) in marketplace_results.items():
        row = _kpi_block(ws_sum, row, name.upper(), df, not_found_label, has_live)

    if warehouse_df is not None:
        ws_sum.cell(row=row, column=1, value='WAREHOUSE (MP + DTC) OVERVIEW').font = Font(
            bold=True, size=12, color='FFFFFFFF', name='Arial')
        ws_sum.cell(row=row, column=1).fill = PatternFill('solid', fgColor=NAVY)
        ws_sum.cell(row=row, column=2).fill = PatternFill('solid', fgColor=NAVY)
        row += 1
        ws_sum.cell(row=row, column=1, value='SKUs in warehouse data').font = BODY_FONT
        ws_sum.cell(row=row, column=2, value=len(warehouse_df)).font = Font(bold=True, name='Arial', size=10)
        row += 1
        if 'MP Warehouse Stock' in warehouse_df.columns:
            ws_sum.cell(row=row, column=1, value='Total MP Warehouse Stock').font = BODY_FONT
            ws_sum.cell(row=row, column=2, value=int(warehouse_df['MP Warehouse Stock'].sum())).font = Font(bold=True, name='Arial', size=10)
            row += 1
        if 'DTC Warehouse Stock' in warehouse_df.columns:
            ws_sum.cell(row=row, column=1, value='Total DTC Warehouse Stock').font = BODY_FONT
            ws_sum.cell(row=row, column=2, value=int(warehouse_df['DTC Warehouse Stock'].sum())).font = Font(bold=True, name='Arial', size=10)
            row += 1

    # Per-marketplace tabs
    for name, (df, not_found_label, has_live) in marketplace_results.items():
        ws = wb.create_sheet(f'{name}_StockVal')
        _write_df(ws, df)
        _color_remark_col(ws, df, 'Remark')
        _color_remark_col(ws, df, 'Status_Result')

        if has_live:
            mismatches = df[df['Remark'] != 'TRUE']
            if not mismatches.empty:
                mws = wb.create_sheet(f'{name}_Mismatches')
                _write_df(mws, mismatches)
                _color_remark_col(mws, mismatches, 'Remark')
                _color_remark_col(mws, mismatches, 'Status_Result')

    if warehouse_df is not None:
        ws_wh = wb.create_sheet('Warehouse_MP_vs_DTC')
        _write_df(ws_wh, warehouse_df)

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def summarize(marketplace_results: dict, warehouse_df: pd.DataFrame | None) -> dict:
    """Small JSON-friendly summary for the frontend to render immediately."""
    out = {'marketplaces': [], 'warehouse': None}
    for name, (df, not_found_label, has_live) in marketplace_results.items():
        total = len(df)
        entry = {'name': name, 'total': total, 'has_live_file': has_live}
        if has_live:
            entry.update({
                'matched': int((df['Remark'] == 'TRUE').sum()),
                'stock_mismatch': int((df['Remark'] == 'Stock Mismatch').sum()),
                'update_0': int((df['Remark'] == 'UPDATE 0').sum()),
                'update_stock': int((df['Remark'] == 'UPDATE STOCK').sum()),
                'not_found': int((df['Remark'] == not_found_label).sum()),
                'accuracy_pct': round(int((df['Remark'] == 'TRUE').sum()) / total * 100, 1) if total else 0,
            })
        out['marketplaces'].append(entry)
    if warehouse_df is not None:
        out['warehouse'] = {
            'sku_count': len(warehouse_df),
            'total_mp_stock': int(warehouse_df.get('MP Warehouse Stock', pd.Series(dtype=int)).sum()),
            'total_dtc_stock': int(warehouse_df.get('DTC Warehouse Stock', pd.Series(dtype=int)).sum()),
        }
    return out
