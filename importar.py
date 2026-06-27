import sqlite3
import msoffcrypto
import openpyxl
import io
import os
from datetime import datetime

EXCEL_PATH = os.path.expanduser('~/Downloads/Contabilidad 2026.xlsm')
DB_PATH = os.path.join(os.path.dirname(__file__), 'contabilidad.db')
PASSWORD = 'bocampeon'

def decrypt_workbook(path, password):
    with open(path, 'rb') as f:
        file = msoffcrypto.OfficeFile(f)
        file.load_key(password=password)
        buf = io.BytesIO()
        file.decrypt(buf)
        buf.seek(0)
    return openpyxl.load_workbook(buf, data_only=True, keep_vba=True)

def fmt_date(v):
    if isinstance(v, datetime):
        return v.strftime('%Y-%m-%d')
    return None

def num(v):
    if v is None:
        return 0
    try:
        return float(v)
    except (ValueError, TypeError):
        return 0

def main():
    if os.path.exists(EXCEL_PATH):
        print(f"Leyendo {EXCEL_PATH}...")
        wb = decrypt_workbook(EXCEL_PATH, PASSWORD)
    else:
        decrypted = os.path.join(os.path.dirname(__file__), '..', 'contabilidad_decrypted.xlsm')
        print(f"Leyendo {decrypted}...")
        wb = openpyxl.load_workbook(decrypted, data_only=True, keep_vba=True)

    if os.path.exists(DB_PATH):
        os.remove(DB_PATH)
    db = sqlite3.connect(DB_PATH)
    c = db.cursor()

    c.executescript('''
        CREATE TABLE posicion (
            clave TEXT PRIMARY KEY,
            valor REAL,
            texto TEXT
        );
        CREATE TABLE ventas (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            mes INTEGER, fecha TEXT, tarjeta REAL, qr REAL, transferencia REAL, efectivo REAL, total REAL, acumulado REAL
        );
        CREATE TABLE caja (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            fecha TEXT, concepto TEXT, debe REAL, haber REAL, saldo REAL
        );
        CREATE TABLE banco (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            fecha TEXT, concepto TEXT, impuesto REAL, debe REAL, haber REAL, saldo REAL
        );
        CREATE TABLE gastos_efvo (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            fecha TEXT, concepto TEXT, importe REAL
        );
        CREATE TABLE gastos_banco (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            fecha TEXT, concepto TEXT, importe REAL
        );
        CREATE TABLE gastos (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            mes INTEGER, fecha TEXT, concepto TEXT, importe REAL, acumulado REAL
        );
        CREATE TABLE tarjetas (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            mes INTEGER, fecha_vta TEXT, tipo TEXT, cupon INTEGER, lote INTEGER, cuotas INTEGER,
            importe REAL, acreditado INTEGER, fecha_acr TEXT
        );
        CREATE TABLE liquidaciones (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            fecha_acr TEXT, tipo TEXT, cupon INTEGER, liquidacion INTEGER, cuotas INTEGER,
            arancel REAL, importe REAL, dto_financiero REAL, iva_aranc REAL,
            iva_financ REAL, iva_ret1 REAL, iva_ret3 REAL, ib REAL,
            tot_tarjeta REAL, tot_liquid REAL
        );
        CREATE TABLE qr (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            cuenta INTEGER, mes INTEGER, fecha TEXT, importe REAL, descuento REAL, valor_acreditado REAL
        );
        CREATE TABLE mercado_pago (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            cuenta INTEGER, mes INTEGER, fecha TEXT, a_caja REAL, a_banco REAL
        );
        CREATE TABLE transferencias (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            mes INTEGER, fecha TEXT, credito REAL, debito REAL
        );
        CREATE TABLE depositos_efvo (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            fecha TEXT, importe REAL
        );
        CREATE TABLE ahorro (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            mes INTEGER, fecha TEXT, concepto TEXT, haber REAL, saldo REAL
        );
        CREATE TABLE retiro (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            mes INTEGER, fecha TEXT, concepto TEXT, haber REAL, saldo REAL
        );
        CREATE TABLE compras (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            mes INTEGER, fecha TEXT, proveedor TEXT, importe REAL
        );
        CREATE TABLE pagos_prov (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            mes INTEGER, fecha TEXT, proveedor TEXT, importe REAL
        );
        CREATE TABLE impagas (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            fecha TEXT, proveedor TEXT, importe REAL
        );
        CREATE TABLE cheques_librados (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            cubierto INTEGER, fecha TEXT, numero TEXT, importe REAL, fecha_cheq TEXT, destino TEXT, fecha_dpto TEXT
        );
        CREATE TABLE cheques_x_cubrir (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            fecha TEXT, numero TEXT, importe REAL, fecha_cheq TEXT, destino TEXT
        );
        CREATE TABLE sircreb (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            num_mes INTEGER, mes TEXT, sircreb REAL, percepciones REAL, diferencia REAL
        );
        CREATE TABLE resumen_mensual (
            mes INTEGER, clave TEXT, valor REAL, porcentaje REAL,
            PRIMARY KEY (mes, clave)
        );
        CREATE TABLE resumen_diario (
            fecha TEXT, clave TEXT, valor REAL, porcentaje REAL,
            PRIMARY KEY (fecha, clave)
        );
        CREATE TABLE resumen_periodo (
            clave TEXT PRIMARY KEY, valor REAL, porcentaje REAL
        );
        CREATE TABLE ventas_diarias (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            dia INTEGER, mes INTEGER, fecha TEXT, monto REAL, label TEXT
        );
    ''')

    # Posición Consolidada
    ws = wb['Posición Consolidada']
    rows = list(ws.iter_rows(values_only=True))
    pos_data = {
        'saldo_caja': num(rows[1][1]),
        'saldo_caja_retenido': num(rows[1][2]),
        'saldo_caja_disponible': num(rows[1][3]),
        'saldo_banco': num(rows[5][1]),
        'total_gastos': num(rows[11][1]),
        'saldo_ahorro': num(rows[15][1]),
        'total_compras_mes': num(rows[6][8]),
        'total_pagos_mes': num(rows[8][8]),
        'cheques_librados_mes': num(rows[10][8]),
        'reservado': num(rows[12][6]),
        'total_deuda_baires': num(rows[15][5]),
        'tarjetas_acreditar': num(rows[1][8]) if rows[1][8] and isinstance(rows[1][8], str) else 0,
        'sircreb_mes': num(rows[13][10]),
        'sobrante_faltante_banco': 0,
    }
    venta_total_str = str(rows[0][5]) if rows[0][5] else ''
    if ':' in venta_total_str:
        try:
            pos_data['venta_total'] = float(venta_total_str.split('$')[1].strip().replace('.', '').replace(',', '.'))
        except:
            pos_data['venta_total'] = 0
    else:
        pos_data['venta_total'] = 0

    for txt_field in ['Efectivo:', 'Tarjeta:', 'MP:', 'Transf.:', 'Saldo MP :']:
        for row in rows[:10]:
            for cell in row:
                if cell and isinstance(cell, str) and txt_field in cell:
                    try:
                        val_str = cell.split(':')[1].strip().replace('$', '').strip().replace('.', '').replace(',', '.')
                        key = txt_field.lower().replace(':', '').replace('.', '').replace(' ', '_').strip()
                        pos_data[key] = float(val_str)
                    except:
                        pass

    sobr_str = str(rows[4][8]) if rows[4][8] and isinstance(rows[4][8], str) else ''
    if ':' in sobr_str:
        try:
            pos_data['sobrante_faltante_banco'] = float(sobr_str.split('$')[1].strip().replace('.', '').replace(',', '.'))
        except:
            pass

    tarj_str = str(rows[1][8]) if rows[1][8] and isinstance(rows[1][8], str) else ''
    if ':' in tarj_str:
        try:
            pos_data['tarjetas_acreditar'] = float(tarj_str.split(':')[1].strip().replace('$', '').strip().replace('.', '').replace(',', '.'))
        except:
            pass

    saldo_mp_str = ''
    for row in rows[:6]:
        for cell in row:
            if cell and isinstance(cell, str) and 'Saldo MP :' in cell:
                saldo_mp_str = cell
    if ':' in saldo_mp_str:
        try:
            pos_data['saldo_mp'] = float(saldo_mp_str.split(':')[1].strip().replace('$', '').strip().replace('.', '').replace(',', '.'))
        except:
            pos_data['saldo_mp'] = 0

    saldo_mp2_str = ''
    for row in rows[:6]:
        for cell in row:
            if cell and isinstance(cell, str) and 'Saldo MP 2' in cell:
                saldo_mp2_str = cell
    if ':' in saldo_mp2_str:
        try:
            pos_data['saldo_mp2'] = float(saldo_mp2_str.split(':')[1].strip().replace('$', '').strip().replace('.', '').replace(',', '.'))
        except:
            pos_data['saldo_mp2'] = 0

    for k, v in pos_data.items():
        c.execute("INSERT OR REPLACE INTO posicion (clave, valor) VALUES (?,?)", (k, v))

    # Ventas
    ws = wb['Ventas']
    for row in ws.iter_rows(min_row=3, values_only=True):
        if row[1] is None:
            continue
        mes = row[0] if row[0] else 0
        c.execute("INSERT INTO ventas (mes, fecha, tarjeta, qr, transferencia, efectivo, total, acumulado) VALUES (?,?,?,?,?,?,?,?)",
                  (num(mes), fmt_date(row[1]), num(row[2]), num(row[3]), num(row[4]), num(row[5]), num(row[6]), num(row[8])))

    # Caja
    ws = wb['Caja']
    for row in ws.iter_rows(min_row=3, values_only=True):
        if row[1] is None:
            continue
        c.execute("INSERT INTO caja (fecha, concepto, debe, haber, saldo) VALUES (?,?,?,?,?)",
                  (fmt_date(row[1]), str(row[2] or ''), num(row[3]), num(row[4]), num(row[5])))

    # Banco
    ws = wb['Banco']
    for row in ws.iter_rows(min_row=3, values_only=True):
        if row[1] is None:
            continue
        c.execute("INSERT INTO banco (fecha, concepto, impuesto, debe, haber, saldo) VALUES (?,?,?,?,?,?)",
                  (fmt_date(row[1]), str(row[2] or ''), num(row[3]), num(row[4]), num(row[5]), num(row[6])))

    # Gastos Efectivo
    ws = wb['Gastos Efvo.']
    for row in ws.iter_rows(min_row=3, values_only=True):
        if row[1] is None:
            continue
        c.execute("INSERT INTO gastos_efvo (fecha, concepto, importe) VALUES (?,?,?)",
                  (fmt_date(row[1]), str(row[2] or ''), num(row[3])))

    # Gastos Banco
    ws = wb['Gastos Banco']
    for row in ws.iter_rows(min_row=3, values_only=True):
        if row[1] is None:
            continue
        c.execute("INSERT INTO gastos_banco (fecha, concepto, importe) VALUES (?,?,?)",
                  (fmt_date(row[1]), str(row[2] or ''), num(row[3])))

    # Gastos Totales
    ws = wb['Gastos']
    for row in ws.iter_rows(min_row=3, values_only=True):
        if row[1] is None:
            continue
        c.execute("INSERT INTO gastos (mes, fecha, concepto, importe, acumulado) VALUES (?,?,?,?,?)",
                  (num(row[0]), fmt_date(row[1]), str(row[2] or ''), num(row[3]), num(row[5])))

    # Tarjetas
    ws = wb['Tarj.']
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[1] is None:
            continue
        acr = 1 if row[9] == 'x' else 0
        c.execute("INSERT INTO tarjetas (mes, fecha_vta, tipo, cupon, lote, cuotas, importe, acreditado, fecha_acr) VALUES (?,?,?,?,?,?,?,?,?)",
                  (num(row[0]), fmt_date(row[1]), str(row[2] or ''), num(row[3]), num(row[4]), num(row[6]), num(row[8]), acr, fmt_date(row[11])))

    # Liquidaciones
    ws = wb['Liq.']
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[1] is None:
            continue
        c.execute("""INSERT INTO liquidaciones (fecha_acr, tipo, cupon, liquidacion, cuotas,
                     arancel, importe, dto_financiero, iva_aranc, iva_financ, iva_ret1, iva_ret3, ib,
                     tot_tarjeta, tot_liquid) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
                  (fmt_date(row[1]), str(row[2] or ''), num(row[3]), num(row[4]), num(row[7]),
                   num(row[8]), num(row[9]), num(row[11]), num(row[12]), num(row[13]), num(row[14]),
                   num(row[15]), num(row[16]), num(row[20]), num(row[21])))

    # QR
    for sheet_name, cuenta in [('QR', 1), ('QR (2)', 2)]:
        ws = wb[sheet_name]
        for row in ws.iter_rows(min_row=2, values_only=True):
            if row[1] is None:
                continue
            c.execute("INSERT INTO qr (cuenta, mes, fecha, importe, descuento, valor_acreditado) VALUES (?,?,?,?,?,?)",
                      (cuenta, num(row[0]), fmt_date(row[1]), num(row[2]), num(row[3]), num(row[4])))

    # Mercado Pago
    ws = wb['MP']
    for row in ws.iter_rows(min_row=5, values_only=True):
        if row[2] is None and row[10] is None:
            continue
        if row[2] is not None:
            c.execute("INSERT INTO mercado_pago (cuenta, mes, fecha, a_caja, a_banco) VALUES (?,?,?,?,?)",
                      (1, num(row[1]), fmt_date(row[2]), num(row[3]), num(row[4])))
        if row[10] is not None:
            c.execute("INSERT INTO mercado_pago (cuenta, mes, fecha, a_caja, a_banco) VALUES (?,?,?,?,?)",
                      (2, num(row[9]), fmt_date(row[10]), num(row[11]), num(row[12])))

    # Transferencias
    ws = wb['Transf.']
    for row in ws.iter_rows(min_row=5, values_only=True):
        if row[2] is None:
            continue
        c.execute("INSERT INTO transferencias (mes, fecha, credito, debito) VALUES (?,?,?,?)",
                  (num(row[1]), fmt_date(row[2]), num(row[3]), num(row[4])))

    # Depósitos Efectivo
    ws = wb['Dpto. Efvo.']
    for row in ws.iter_rows(min_row=5, values_only=True):
        if row[2] is None:
            continue
        c.execute("INSERT INTO depositos_efvo (fecha, importe) VALUES (?,?)",
                  (fmt_date(row[2]), num(row[3])))

    # Ahorro
    ws = wb['Ahorro']
    for row in ws.iter_rows(min_row=3, values_only=True):
        if row[1] is None:
            continue
        c.execute("INSERT INTO ahorro (mes, fecha, concepto, haber, saldo) VALUES (?,?,?,?,?)",
                  (num(row[0]), fmt_date(row[1]), str(row[2] or ''), num(row[4]), num(row[5])))

    # Retiro
    ws = wb['Retiro']
    for row in ws.iter_rows(min_row=3, values_only=True):
        if row[1] is None:
            continue
        c.execute("INSERT INTO retiro (mes, fecha, concepto, haber, saldo) VALUES (?,?,?,?,?)",
                  (num(row[0]), fmt_date(row[1]), str(row[2] or ''), num(row[4]), num(row[5])))

    # Compras
    ws = wb['Compras']
    for row in ws.iter_rows(min_row=3, values_only=True):
        if row[1] is None:
            continue
        c.execute("INSERT INTO compras (mes, fecha, proveedor, importe) VALUES (?,?,?,?)",
                  (num(row[0]), fmt_date(row[1]), str(row[2] or ''), num(row[3])))

    # Pagos
    ws = wb['Pagos']
    for row in ws.iter_rows(min_row=3, values_only=True):
        if row[1] is None:
            continue
        c.execute("INSERT INTO pagos_prov (mes, fecha, proveedor, importe) VALUES (?,?,?,?)",
                  (num(row[0]), fmt_date(row[1]), str(row[2] or ''), num(row[3])))

    # Impagas
    ws = wb['Impagas']
    for row in ws.iter_rows(min_row=3, values_only=True):
        if row[1] is None:
            continue
        c.execute("INSERT INTO impagas (fecha, proveedor, importe) VALUES (?,?,?)",
                  (fmt_date(row[1]), str(row[2] or ''), num(row[3])))

    # Cheques Librados
    ws = wb['Cheques Librados']
    for row in ws.iter_rows(min_row=3, values_only=True):
        if row[2] is None:
            continue
        cubierto = 1 if row[1] == 'x' else 0
        c.execute("INSERT INTO cheques_librados (cubierto, fecha, numero, importe, fecha_cheq, destino, fecha_dpto) VALUES (?,?,?,?,?,?,?)",
                  (cubierto, fmt_date(row[2]), str(row[3] or ''), num(row[4]), fmt_date(row[5]), str(row[6] or ''), fmt_date(row[8])))

    # Cheques x Cubrir
    ws = wb['Cheques x Cubrir']
    for row in ws.iter_rows(min_row=3, values_only=True):
        if row[4] is None:
            continue
        c.execute("INSERT INTO cheques_x_cubrir (fecha, numero, importe, fecha_cheq, destino) VALUES (?,?,?,?,?)",
                  (fmt_date(row[4]), str(row[5] or ''), num(row[6]), fmt_date(row[7]), str(row[8] or '')))

    # SIRCREB
    ws = wb['SIRCREB']
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[1] is None:
            continue
        c.execute("INSERT INTO sircreb (num_mes, mes, sircreb, percepciones, diferencia) VALUES (?,?,?,?,?)",
                  (num(row[1]), str(row[2] or ''), num(row[3]), num(row[4]), num(row[5])))

    # Resumen Mensual
    ws = wb['Mensual']
    rows_m = list(ws.iter_rows(values_only=True))
    mes_num = num(rows_m[1][5]) if len(rows_m) > 1 else 6
    items = [
        ('total_ventas', rows_m[2][4], None),
        ('venta_efectivo', rows_m[3][3], rows_m[3][4]),
        ('venta_tarjeta', rows_m[4][3], rows_m[4][4]),
        ('venta_mp', rows_m[5][3], rows_m[5][4]),
        ('venta_transferencia', rows_m[6][3], rows_m[6][4]),
        ('total_gastos', rows_m[7][4], None),
        ('gastos', rows_m[8][3], None),
        ('cheques_cubiertos_g', rows_m[9][3], None),
        ('impuesto_cheque', rows_m[10][3], None),
        ('cheques_librados', rows_m[11][3], None),
        ('total_pagos', rows_m[12][4], None),
        ('pagos_efectivo', rows_m[13][3], None),
        ('cheques_cubiertos_p', rows_m[14][3], None),
        ('saldo_ahorro', rows_m[15][4], None),
        ('ahorro_entradas', rows_m[16][3], None),
        ('ahorro_salidas', rows_m[17][3], None),
        ('saldo_banco', rows_m[18][4], None),
        ('banco_entradas', rows_m[19][3], None),
        ('banco_salidas', rows_m[20][3], None),
        ('saldo_caja', rows_m[21][4], None),
        ('caja_entradas', rows_m[22][3], None),
        ('caja_salidas', rows_m[23][3], None),
        ('dif_tarjetas', rows_m[24][4], None),
        ('tarj_a_acreditar', rows_m[25][3], None),
        ('tarj_acreditados', rows_m[26][3], None),
        ('dif_mp', rows_m[27][4], None),
        ('mp_entradas', rows_m[28][3], None),
        ('mp_salidas', rows_m[29][3], None),
        ('total_compras', rows_m[30][4], None),
    ]
    promedio = num(rows_m[2][10])
    dias = 0
    dias_str = str(rows_m[2][11]) if rows_m[2][11] else ''
    if ':' in dias_str:
        try:
            dias = int(dias_str.split(':')[1].strip())
        except:
            pass
    c.execute("INSERT OR REPLACE INTO posicion (clave, valor) VALUES (?,?)", ('promedio_diario', promedio))
    c.execute("INSERT OR REPLACE INTO posicion (clave, valor) VALUES (?,?)", ('dias_venta', dias))
    c.execute("INSERT OR REPLACE INTO posicion (clave, valor) VALUES (?,?)", ('mes_actual', mes_num))

    for key, val, pct in items:
        c.execute("INSERT OR REPLACE INTO resumen_mensual (mes, clave, valor, porcentaje) VALUES (?,?,?,?)",
                  (int(mes_num), key, num(val), num(pct)))

    # Ventas diarias (rows 38+)
    for row in rows_m[36:]:
        if row[0] is None:
            continue
        dia = int(num(row[0]))
        mes_v = int(num(row[1]))
        fecha = fmt_date(row[2])
        monto = num(row[3])
        label = str(row[4] or '')
        if fecha:
            c.execute("INSERT INTO ventas_diarias (dia, mes, fecha, monto, label) VALUES (?,?,?,?,?)",
                      (dia, mes_v, fecha, monto, label))

    # Resumen Períodos
    ws = wb['Períodos']
    rows_p = list(ws.iter_rows(values_only=True))
    items_p = [
        ('total_ventas', rows_p[2][4], None),
        ('venta_efectivo', rows_p[3][3], rows_p[3][4]),
        ('venta_tarjeta', rows_p[4][3], rows_p[4][4]),
        ('venta_mp', rows_p[5][3], rows_p[5][4]),
        ('venta_transferencia', rows_p[6][3], rows_p[6][4]),
        ('total_gastos', rows_p[7][4], None),
        ('gastos', rows_p[8][3], None),
        ('cheques_cubiertos_g', rows_p[9][3], None),
        ('impuesto_cheque', rows_p[10][3], None),
        ('cheques_librados', rows_p[11][3], None),
        ('total_pagos', rows_p[12][4], None),
        ('pagos_efectivo', rows_p[13][3], None),
        ('cheques_cubiertos_p', rows_p[14][3], None),
        ('saldo_ahorro', rows_p[15][4], None),
        ('ahorro_entradas', rows_p[16][3], None),
        ('ahorro_salidas', rows_p[17][3], None),
        ('saldo_banco', rows_p[18][4], None),
        ('banco_entradas', rows_p[19][3], None),
        ('banco_salidas', rows_p[20][3], None),
        ('saldo_caja', rows_p[21][4], None),
        ('caja_entradas', rows_p[22][3], None),
        ('caja_salidas', rows_p[23][3], None),
        ('dif_tarjetas', rows_p[24][4], None),
        ('tarj_a_acreditar', rows_p[25][3], None),
        ('tarj_acreditados', rows_p[26][3], None),
        ('dif_mp', rows_p[27][4], None),
        ('mp_entradas', rows_p[28][3], None),
        ('mp_salidas', rows_p[29][3], None),
        ('total_compras', rows_p[30][4], None),
    ]
    for key, val, pct in items_p:
        c.execute("INSERT OR REPLACE INTO resumen_periodo (clave, valor, porcentaje) VALUES (?,?,?)",
                  (key, num(val), num(pct)))

    dias_p_str = str(rows_p[3][8]) if rows_p[3][8] else ''
    try:
        dias_p = int(''.join(c for c in dias_p_str.split(' ')[0] if c.isdigit()) or '0')
    except:
        dias_p = 0
    promedio_p = num(rows_p[4][11])
    c.execute("INSERT OR REPLACE INTO posicion (clave, valor) VALUES (?,?)", ('dias_venta_periodo', dias_p))
    c.execute("INSERT OR REPLACE INTO posicion (clave, valor) VALUES (?,?)", ('promedio_diario_periodo', promedio_p))

    # Resumen Diario
    ws = wb['Diario']
    rows_d = list(ws.iter_rows(values_only=True))
    dia_num = num(rows_d[1][5])
    mes_d = num(rows_d[1][6])
    fecha_d = fmt_date(rows_d[1][7]) if isinstance(rows_d[1][7], datetime) else None
    if fecha_d is None and rows_d[1][5]:
        fecha_d = fmt_date(rows_d[4][5])

    items_d = [
        ('total_ventas', rows_d[2][3], None),
        ('venta_efectivo', rows_d[3][2], rows_d[3][3]),
        ('venta_tarjeta', rows_d[4][2], rows_d[4][3]),
        ('venta_mp', rows_d[5][2], rows_d[5][3]),
        ('venta_transferencia', rows_d[6][2], rows_d[6][3]),
        ('total_gastos', rows_d[7][3], None),
        ('gastos', rows_d[8][2], None),
        ('cheques_cubiertos_g', rows_d[9][2], None),
        ('impuesto_cheque', rows_d[10][2], None),
        ('total_pagos', rows_d[11][3], None),
        ('pagos_efectivo', rows_d[12][2], None),
        ('cheques_cubiertos_p', rows_d[13][2], None),
        ('saldo_ahorro', rows_d[14][3], None),
        ('ahorro_entradas', rows_d[15][2], None),
        ('ahorro_salidas', rows_d[16][2], None),
        ('saldo_banco', rows_d[17][3], None),
        ('banco_entradas', rows_d[18][2], None),
        ('banco_salidas', rows_d[19][2], None),
        ('saldo_caja', rows_d[20][3], None),
        ('caja_entradas', rows_d[21][2], None),
        ('caja_salidas', rows_d[22][2], None),
        ('dif_tarjetas', rows_d[23][3], None),
        ('tarj_a_acreditar', rows_d[24][2], None),
        ('tarj_acreditados', rows_d[25][2], None),
        ('dif_mp', rows_d[26][3], None),
        ('mp_entradas', rows_d[27][2], None),
        ('mp_salidas', rows_d[28][2], None),
        ('total_compras', rows_d[29][3], None),
    ]
    f_diario = fecha_d or '2026-04-21'
    for key, val, pct in items_d:
        c.execute("INSERT OR REPLACE INTO resumen_diario (fecha, clave, valor, porcentaje) VALUES (?,?,?,?)",
                  (f_diario, key, num(val), num(pct)))

    db.commit()
    db.close()
    print(f"Base de datos creada: {DB_PATH}")

if __name__ == '__main__':
    main()
