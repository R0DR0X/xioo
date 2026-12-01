"""Helpers for locating sheets in the inventory workbook."""


def find_sheet(sheetnames, target):
    """Return the sheet name matching target, ignoring case and surrounding spaces.

    Returns None when no sheet matches.
    """
    wanted = target.strip().lower()
    for name in sheetnames:
        if name.strip().lower() == wanted:
            return name
    return None


INVENTORY_MARKER = 'RENTABILIDAD DEL INVENTARIO'


def _find_resumen_sheet(wb):
    """Pick the inventory RESUMEN sheet.

    Workbooks may hold other 'Resumen ...' sheets (e.g. a financial
    'Resumen 2026' placed first), so prefer the first 'resumen' sheet that
    contains the inventory section marker; fall back to the first 'resumen'
    sheet for older files without the marker.
    """
    candidates = [n for n in wb.sheetnames if 'resumen' in n.strip().lower()]
    for name in candidates:
        for row in wb[name].iter_rows(values_only=True):
            if any(isinstance(v, str) and INVENTORY_MARKER in v.upper() for v in row):
                return name
    return candidates[0] if candidates else None


def parse_resumen_inventario(wb):
    """Extract Stock Libre breakdown for Planta and China from the RESUMEN sheet.

    Reads Column C (Producto) and Column D (TM en Stock Libre).
    Returns a dict with 'planta', 'china', 'total' DataFrames and scalar totals,
    or None if no RESUMEN sheet is found.
    """
    import pandas as pd

    resumen_sheet = _find_resumen_sheet(wb)
    if not resumen_sheet:
        return None

    ws = wb[resumen_sheet]
    planta_rows = []
    china_rows = []
    total_rows = []

    current_section = None

    for r in range(1, ws.max_row + 1):
        c_val = ws.cell(r, 3).value  # Column C: Producto
        d_val = ws.cell(r, 4).value  # Column D: TM en Stock Libre

        # Check for section headers across first few columns
        row_text = ' '.join(str(ws.cell(r, c).value or '') for c in range(1, 12)).upper()
        if 'RENTABILIDAD DEL INVENTARIO' in row_text:
            current_section = 'PLANTA'
            continue
        elif 'YANTAI' in row_text or 'CHINA' in row_text or 'ALMACÉN DE' in row_text or 'ALMACEN DE' in row_text:
            current_section = 'CHINA'
            continue
        elif 'INVENTARIO TOTAL VALORIZADO' in row_text:
            current_section = 'TOTAL'
            continue

        c_str = str(c_val).strip() if c_val is not None else ''
        if not c_str or c_str.upper() in ('PRODUCTO', 'PERU FROST') or 'AVANCE COMERCIAL' in c_str.upper():
            continue
        if c_str.upper() == 'TOTAL':
            if current_section == 'PLANTA':
                current_section = None
            elif current_section == 'CHINA':
                current_section = None
            elif current_section == 'TOTAL':
                break
            continue

        tm_val = pd.to_numeric(d_val, errors='coerce')
        tm_val = 0.0 if pd.isna(tm_val) else float(tm_val)

        item = {'PRODUCTO': c_str, 'STOCK_LIBRE_TM': tm_val}
        if current_section == 'PLANTA':
            planta_rows.append(item)
        elif current_section == 'CHINA':
            china_rows.append(item)
        elif current_section == 'TOTAL':
            total_rows.append(item)

    df_planta = pd.DataFrame(planta_rows)
    df_china = pd.DataFrame(china_rows)
    df_total = pd.DataFrame(total_rows)

    tot_planta = float(df_planta['STOCK_LIBRE_TM'].sum()) if not df_planta.empty else 0.0
    tot_china = float(df_china['STOCK_LIBRE_TM'].sum()) if not df_china.empty else 0.0
    tot_total = float(df_total['STOCK_LIBRE_TM'].sum()) if not df_total.empty else (tot_planta + tot_china)

    df_p = df_planta.rename(columns={'STOCK_LIBRE_TM': 'STOCK_PLANTA_TM'}) if not df_planta.empty else pd.DataFrame(columns=['PRODUCTO', 'STOCK_PLANTA_TM'])
    df_c = df_china.rename(columns={'STOCK_LIBRE_TM': 'STOCK_CHINA_TM'}) if not df_china.empty else pd.DataFrame(columns=['PRODUCTO', 'STOCK_CHINA_TM'])
    df_unified = pd.merge(df_p, df_c, on='PRODUCTO', how='outer').fillna(0.0)
    if 'STOCK_PLANTA_TM' not in df_unified.columns:
        df_unified['STOCK_PLANTA_TM'] = 0.0
    if 'STOCK_CHINA_TM' not in df_unified.columns:
        df_unified['STOCK_CHINA_TM'] = 0.0
    df_unified['STOCK_TOTAL_TM'] = df_unified['STOCK_PLANTA_TM'] + df_unified['STOCK_CHINA_TM']
    df_unified = df_unified.sort_values('STOCK_TOTAL_TM', ascending=False).reset_index(drop=True)

    return {
        'planta': df_planta,
        'china': df_china,
        'total': df_total,
        'unified': df_unified,
        'tot_planta': tot_planta,
        'tot_china': tot_china,
        'tot_total': tot_total,
    }


