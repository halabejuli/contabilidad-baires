from flask import Flask, render_template, request, jsonify, session, redirect, url_for
from functools import wraps
from db import get_db
import hashlib

app = Flask(__name__)
app.secret_key = hashlib.sha256(b'contabilidad-baires-2026-secret').hexdigest()

PASSWORD_HASH = hashlib.sha256(b'bocampeon').hexdigest()

def login_required(f):
    @wraps(f)
    def wrapped(*args, **kwargs):
        if not session.get('authenticated'):
            return redirect(url_for('login'))
        return f(*args, **kwargs)
    return wrapped

@app.route('/login', methods=['GET', 'POST'])
def login():
    error = None
    if request.method == 'POST':
        pwd = request.form.get('password', '')
        if hashlib.sha256(pwd.encode()).hexdigest() == PASSWORD_HASH:
            session['authenticated'] = True
            return redirect(url_for('index'))
        error = 'Contraseña incorrecta'
    return render_template('login.html', error=error)

MESES = ['', 'Enero', 'Febrero', 'Marzo', 'Abril', 'Mayo', 'Junio',
         'Julio', 'Agosto', 'Septiembre', 'Octubre', 'Noviembre', 'Diciembre']

def pos_val(db, clave):
    r = db.execute("SELECT valor FROM posicion WHERE clave=?", (clave,)).fetchone()
    return r['valor'] if r else 0

def fmt_pesos(v):
    if v is None:
        v = 0
    neg = v < 0
    v = abs(v)
    entero = int(v)
    dec = round((v - entero) * 100)
    s = f"{entero:,}".replace(",", ".")
    if dec:
        s += f",{dec:02d}"
    return f"-{s}" if neg else s

@app.template_filter('pesos')
def pesos_filter(v):
    return fmt_pesos(v)

@app.template_filter('fecha')
def fecha_filter(v):
    if not v:
        return ''
    parts = v.split('-')
    if len(parts) == 3:
        return f"{parts[2]}/{parts[1]}/{parts[0]}"
    return v

@app.route('/')
@login_required
def index():
    db = get_db()
    pos = {}
    for r in db.execute("SELECT clave, valor FROM posicion").fetchall():
        pos[r['clave']] = r['valor']
    return render_template('index.html', pos=pos, meses=MESES)

@app.route('/mensual')
@login_required
def mensual():
    db = get_db()
    mes = request.args.get('mes', None)
    if mes is None:
        mes = int(pos_val(db, 'mes_actual') or 6)
    else:
        mes = int(mes)
    rows = db.execute("SELECT clave, valor, porcentaje FROM resumen_mensual WHERE mes=?", (mes,)).fetchall()
    data = {r['clave']: {'valor': r['valor'], 'pct': r['porcentaje']} for r in rows}
    dias = db.execute("SELECT * FROM ventas_diarias WHERE mes=? ORDER BY dia", (mes,)).fetchall()
    pos = {}
    for r in db.execute("SELECT clave, valor FROM posicion").fetchall():
        pos[r['clave']] = r['valor']
    return render_template('mensual.html', data=data, dias=dias, mes=mes, meses=MESES, pos=pos)

@app.route('/diario')
@login_required
def diario():
    db = get_db()
    rows = db.execute("SELECT fecha, clave, valor, porcentaje FROM resumen_diario").fetchall()
    data = {r['clave']: {'valor': r['valor'], 'pct': r['porcentaje']} for r in rows}
    fecha = rows[0]['fecha'] if rows else ''
    return render_template('diario.html', data=data, fecha=fecha)

@app.route('/periodos')
@login_required
def periodos():
    db = get_db()
    rows = db.execute("SELECT clave, valor, porcentaje FROM resumen_periodo").fetchall()
    data = {r['clave']: {'valor': r['valor'], 'pct': r['porcentaje']} for r in rows}
    pos = {}
    for r in db.execute("SELECT clave, valor FROM posicion").fetchall():
        pos[r['clave']] = r['valor']
    return render_template('periodos.html', data=data, pos=pos)

def tabla_page(template, query, count_query, per_page=50, extra_ctx=None):
    db = get_db()
    mes = request.args.get('mes', '')
    page = int(request.args.get('page', 1))
    params = []
    where = ''
    if mes:
        where = ' WHERE mes=?'
        params = [int(mes)]
    total = db.execute(count_query + where, params).fetchone()[0]
    pages = max(1, (total + per_page - 1) // per_page)
    page = min(page, pages)
    offset = (page - 1) * per_page
    rows = db.execute(query + where + f' LIMIT {per_page} OFFSET {offset}', params).fetchall()
    ctx = dict(rows=rows, page=page, pages=pages, total=total, mes=mes, meses=MESES)
    if extra_ctx:
        ctx.update(extra_ctx)
    return render_template(template, **ctx)

def tabla_page_fecha(template, query, count_query, per_page=50):
    db = get_db()
    mes = request.args.get('mes', '')
    page = int(request.args.get('page', 1))
    params = []
    where = ''
    if mes:
        where = f" WHERE substr(fecha,6,2)=?"
        params = [f"{int(mes):02d}"]
    total = db.execute(count_query + where, params).fetchone()[0]
    pages = max(1, (total + per_page - 1) // per_page)
    page = min(page, pages)
    offset = (page - 1) * per_page
    rows = db.execute(query + where + f' LIMIT {per_page} OFFSET {offset}', params).fetchall()
    return render_template(template, rows=rows, page=page, pages=pages, total=total, mes=mes, meses=MESES)

@app.route('/caja')
@login_required
def caja():
    return tabla_page_fecha('caja.html',
        'SELECT * FROM caja ORDER BY fecha DESC, id DESC',
        'SELECT COUNT(*) FROM caja')

@app.route('/banco')
@login_required
def banco():
    return tabla_page_fecha('banco.html',
        'SELECT * FROM banco ORDER BY fecha DESC, id DESC',
        'SELECT COUNT(*) FROM banco')

@app.route('/ventas')
@login_required
def ventas():
    return tabla_page('ventas.html',
        'SELECT * FROM ventas ORDER BY fecha DESC',
        'SELECT COUNT(*) FROM ventas')

@app.route('/tarjetas')
@login_required
def tarjetas():
    return tabla_page('tarjetas.html',
        'SELECT * FROM tarjetas ORDER BY fecha_vta DESC, id DESC',
        'SELECT COUNT(*) FROM tarjetas')

@app.route('/liquidaciones')
@login_required
def liquidaciones():
    return tabla_page_fecha('liquidaciones.html',
        'SELECT * FROM liquidaciones ORDER BY fecha_acr DESC, id DESC',
        'SELECT COUNT(*) FROM liquidaciones')

@app.route('/qr')
@login_required
def qr():
    db = get_db()
    cuenta = int(request.args.get('cuenta', 1))
    mes = request.args.get('mes', '')
    page = int(request.args.get('page', 1))
    per_page = 50
    params = [cuenta]
    where = ' WHERE cuenta=?'
    if mes:
        where += ' AND mes=?'
        params.append(int(mes))
    total = db.execute('SELECT COUNT(*) FROM qr' + where, params).fetchone()[0]
    pages = max(1, (total + per_page - 1) // per_page)
    page = min(page, pages)
    offset = (page - 1) * per_page
    rows = db.execute('SELECT * FROM qr' + where + f' ORDER BY fecha DESC, id DESC LIMIT {per_page} OFFSET {offset}', params).fetchall()
    return render_template('qr.html', rows=rows, page=page, pages=pages, total=total, mes=mes, cuenta=cuenta, meses=MESES)

@app.route('/mp')
@login_required
def mp():
    db = get_db()
    cuenta = int(request.args.get('cuenta', 1))
    mes = request.args.get('mes', '')
    page = int(request.args.get('page', 1))
    per_page = 50
    params = [cuenta]
    where = ' WHERE cuenta=?'
    if mes:
        where += ' AND mes=?'
        params.append(int(mes))
    total = db.execute('SELECT COUNT(*) FROM mercado_pago' + where, params).fetchone()[0]
    pages = max(1, (total + per_page - 1) // per_page)
    page = min(page, pages)
    offset = (page - 1) * per_page
    rows = db.execute('SELECT * FROM mercado_pago' + where + f' ORDER BY fecha DESC, id DESC LIMIT {per_page} OFFSET {offset}', params).fetchall()
    return render_template('mp.html', rows=rows, page=page, pages=pages, total=total, mes=mes, cuenta=cuenta, meses=MESES)

@app.route('/transferencias')
@login_required
def transferencias():
    return tabla_page('transferencias.html',
        'SELECT * FROM transferencias ORDER BY fecha DESC, id DESC',
        'SELECT COUNT(*) FROM transferencias')

@app.route('/depositos')
@login_required
def depositos():
    return tabla_page_fecha('depositos.html',
        'SELECT * FROM depositos_efvo ORDER BY fecha DESC',
        'SELECT COUNT(*) FROM depositos_efvo')

@app.route('/gastos-efvo')
@login_required
def gastos_efvo():
    return tabla_page_fecha('gastos_efvo.html',
        'SELECT * FROM gastos_efvo ORDER BY fecha DESC, id DESC',
        'SELECT COUNT(*) FROM gastos_efvo')

@app.route('/gastos-banco')
@login_required
def gastos_banco():
    return tabla_page_fecha('gastos_banco.html',
        'SELECT * FROM gastos_banco ORDER BY fecha DESC, id DESC',
        'SELECT COUNT(*) FROM gastos_banco')

@app.route('/gastos')
@login_required
def gastos():
    return tabla_page('gastos.html',
        'SELECT * FROM gastos ORDER BY fecha DESC, id DESC',
        'SELECT COUNT(*) FROM gastos')

@app.route('/ahorro')
@login_required
def ahorro():
    return tabla_page('ahorro.html',
        'SELECT * FROM ahorro ORDER BY fecha DESC, id DESC',
        'SELECT COUNT(*) FROM ahorro')

@app.route('/retiros')
@login_required
def retiros():
    return tabla_page('retiros.html',
        'SELECT * FROM retiro ORDER BY fecha DESC, id DESC',
        'SELECT COUNT(*) FROM retiro')

@app.route('/compras')
@login_required
def compras():
    return tabla_page('compras.html',
        'SELECT * FROM compras ORDER BY fecha DESC, id DESC',
        'SELECT COUNT(*) FROM compras')

@app.route('/pagos')
@login_required
def pagos():
    return tabla_page('pagos.html',
        'SELECT * FROM pagos_prov ORDER BY fecha DESC, id DESC',
        'SELECT COUNT(*) FROM pagos_prov')

@app.route('/impagas')
@login_required
def impagas():
    return tabla_page_fecha('impagas.html',
        'SELECT * FROM impagas ORDER BY fecha DESC, id DESC',
        'SELECT COUNT(*) FROM impagas')

@app.route('/cheques')
@login_required
def cheques():
    db = get_db()
    rows = db.execute('SELECT * FROM cheques_librados ORDER BY fecha DESC').fetchall()
    return render_template('cheques.html', rows=rows)

@app.route('/cheques-cubrir')
@login_required
def cheques_cubrir():
    db = get_db()
    rows = db.execute('SELECT * FROM cheques_x_cubrir ORDER BY fecha_cheq').fetchall()
    return render_template('cheques_cubrir.html', rows=rows)

@app.route('/sircreb')
@login_required
def sircreb():
    db = get_db()
    rows = db.execute('SELECT * FROM sircreb ORDER BY num_mes').fetchall()
    return render_template('sircreb.html', rows=rows)

if __name__ == '__main__':
    app.run(debug=True, port=5002)
