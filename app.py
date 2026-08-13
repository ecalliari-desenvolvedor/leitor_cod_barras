from flask import Flask, render_template, request, redirect, url_for, session, flash, Response
from werkzeug.security import generate_password_hash, check_password_hash
from werkzeug.utils import secure_filename
import sqlite3
import os
import pandas as pd
from datetime import datetime
import csv
import io

app = Flask(__name__)
app.secret_key = 'sua_chave_secreta_aqui_mude_isso'

DB_PATH = 'estoque.db'
UPLOAD_FOLDER = 'uploads'
ALLOWED_EXTENSIONS = {'xlsx', 'xls'}

os.makedirs(UPLOAD_FOLDER, exist_ok=True)

# ============================================================
# BANCO DE DADOS
# ============================================================

def get_db():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn

def init_db():
    conn = get_db()
    c = conn.cursor()
    
    c.execute('''
        CREATE TABLE IF NOT EXISTS usuarios (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            username TEXT UNIQUE NOT NULL,
            password TEXT NOT NULL,
            nome TEXT NOT NULL
        )
    ''')
    
    c.execute('''
        CREATE TABLE IF NOT EXISTS produtos (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            referencia TEXT,
            descricao TEXT NOT NULL,
            marca TEXT,
            info TEXT,
            lancamento TEXT,
            embalagem TEXT,
            ean TEXT UNIQUE NOT NULL,
            ncm TEXT,
            preco REAL,
            ipi REAL,
            st REAL,
            preco_final REAL
        )
    ''')
    
    c.execute('''
        CREATE TABLE IF NOT EXISTS leituras (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            usuario_id INTEGER NOT NULL,
            produto_id INTEGER,
            codigo_barras TEXT NOT NULL,
            quantidade INTEGER NOT NULL,
            unidade TEXT NOT NULL DEFAULT 'UN',
            data_hora TEXT NOT NULL,
            FOREIGN KEY (usuario_id) REFERENCES usuarios (id),
            FOREIGN KEY (produto_id) REFERENCES produtos (id)
        )
    ''')
    
    senha_hash = generate_password_hash('123456')
    c.execute('''
        INSERT OR IGNORE INTO usuarios (id, username, password, nome)
        VALUES (1, 'cliente1', ?, 'Cliente Teste')
    ''', (senha_hash,))
    
    conn.commit()
    conn.close()

# ============================================================
# HELPERS
# ============================================================

def allowed_file(filename):
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS

def buscar_produto_por_ean(ean):
    conn = get_db()
    produto = conn.execute(
        'SELECT * FROM produtos WHERE ean = ?', (ean.strip(),)
    ).fetchone()
    conn.close()
    return produto

# ============================================================
# ROTAS
# ============================================================

@app.route('/')
def index():
    if 'user_id' in session:
        return redirect(url_for('leitura'))
    return redirect(url_for('login'))

@app.route('/login', methods=['GET', 'POST'])
def login():
    if request.method == 'POST':
        username = request.form['username']
        password = request.form['password']
        
        conn = get_db()
        user = conn.execute(
            'SELECT * FROM usuarios WHERE username = ?', (username,)
        ).fetchone()
        conn.close()
        
        if user and check_password_hash(user['password'], password):
            session['user_id'] = user['id']
            session['user_name'] = user['nome']
            return redirect(url_for('leitura'))
        else:
            flash('Usuário ou senha inválidos!', 'danger')
    
    return render_template('login.html')

@app.route('/logout')
def logout():
    session.clear()
    return redirect(url_for('login'))

# ------------------------------------------------------------
# UPLOAD DE PLANILHA
# ------------------------------------------------------------

@app.route('/upload', methods=['GET', 'POST'])
def upload():
    if 'user_id' not in session:
        return redirect(url_for('login'))
    
    if request.method == 'POST':
        if 'arquivo' not in request.files:
            flash('Nenhum arquivo selecionado!', 'warning')
            return redirect(request.url)
        
        file = request.files['arquivo']
        if file.filename == '':
            flash('Nenhum arquivo selecionado!', 'warning')
            return redirect(request.url)
        
        if file and allowed_file(file.filename):
            filename = secure_filename(file.filename)
            filepath = os.path.join(UPLOAD_FOLDER, filename)
            file.save(filepath)
            
            try:
                df = pd.read_excel(filepath, dtype=str)
                df.columns = [c.strip().lower().replace('.', '').replace(' ', '_') for c in df.columns]
                
                mapeamento = {
                    'ref': 'referencia', 'referencia': 'referencia', 'ref.': 'referencia',
                    'cod': 'referencia', 'cod.': 'referencia', 'código': 'referencia', 'codigo': 'referencia',
                    'descrição': 'descricao', 'descricao': 'descricao',
                    'marca': 'marca',
                    'info': 'info', 'info.': 'info',
                    'lanç': 'lancamento', 'lanc': 'lancamento', 'lancamento': 'lancamento',
                    'emb': 'embalagem', 'embalagem': 'embalagem',
                    'ean': 'ean', 'código_de_barras': 'ean',
                    'ncm': 'ncm',
                    'preço': 'preco', 'preco': 'preco',
                    'ipi_(%)': 'ipi', 'ipi': 'ipi', 'ipi%': 'ipi',
                    's.t._(%)': 'st', 'st_(%)': 'st', 'st': 'st', 'st%': 'st',
                    'preço_final': 'preco_final', 'preco_final': 'preco_final',
                }
                
                df_renomeado = df.rename(columns=mapeamento)
                
                if 'ean' not in df_renomeado.columns:
                    flash('Coluna EAN/Código de Barras não encontrada!', 'danger')
                    return redirect(request.url)
                
                for campo in ['referencia', 'descricao', 'marca', 'info', 'lancamento', 'embalagem', 'ncm']:
                    if campo not in df_renomeado.columns:
                        df_renomeado[campo] = ''
                
                for campo in ['preco', 'ipi', 'st', 'preco_final']:
                    if campo not in df_renomeado.columns:
                        df_renomeado[campo] = 0.0
                
                for campo in ['preco', 'ipi', 'st', 'preco_final']:
                    df_renomeado[campo] = pd.to_numeric(
                        df_renomeado[campo].astype(str).str.replace(',', '.'), errors='coerce'
                    ).fillna(0)
                
                conn = get_db()
                c = conn.cursor()
                inseridos = 0
                atualizados = 0
                
                for _, row in df_renomeado.iterrows():
                    ean = str(row.get('ean', '')).strip().replace('.0', '')
                    if not ean or ean == 'nan':
                        continue
                    
                    descricao = str(row.get('descricao', '')).strip()
                    if not descricao:
                        continue
                    
                    dados = {
                        'referencia': str(row.get('referencia', '')).strip().replace('.0', ''),
                        'descricao': descricao,
                        'marca': str(row.get('marca', '')).strip(),
                        'info': str(row.get('info', '')).strip(),
                        'lancamento': str(row.get('lancamento', '')).strip(),
                        'embalagem': str(row.get('embalagem', '')).strip(),
                        'ean': ean,
                        'ncm': str(row.get('ncm', '')).strip().replace('.0', ''),
                        'preco': float(row.get('preco', 0)),
                        'ipi': float(row.get('ipi', 0)),
                        'st': float(row.get('st', 0)),
                        'preco_final': float(row.get('preco_final', 0)),
                    }
                    
                    existe = c.execute('SELECT id FROM produtos WHERE ean = ?', (ean,)).fetchone()
                    
                    if existe:
                        c.execute('''
                            UPDATE produtos SET
                                referencia=?, descricao=?, marca=?, info=?,
                                lancamento=?, embalagem=?, ncm=?, preco=?,
                                ipi=?, st=?, preco_final=?
                            WHERE ean=?
                        ''', (dados['referencia'], dados['descricao'], dados['marca'],
                              dados['info'], dados['lancamento'], dados['embalagem'],
                              dados['ncm'], dados['preco'], dados['ipi'], dados['st'],
                              dados['preco_final'], ean))
                        atualizados += 1
                    else:
                        c.execute('''
                            INSERT INTO produtos 
                            (referencia, descricao, marca, info, lancamento, embalagem, 
                             ean, ncm, preco, ipi, st, preco_final)
                            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                        ''', (dados['referencia'], dados['descricao'], dados['marca'],
                              dados['info'], dados['lancamento'], dados['embalagem'],
                              ean, dados['ncm'], dados['preco'], dados['ipi'], 
                              dados['st'], dados['preco_final']))
                        inseridos += 1
                
                conn.commit()
                conn.close()
                
                flash(f'✅ {inseridos} produtos novos, {atualizados} atualizados.', 'success')
                return redirect(url_for('leitura'))
                
            except Exception as e:
                flash(f'Erro ao processar planilha: {str(e)}', 'danger')
                return redirect(request.url)
        else:
            flash('Formato inválido. Use .xlsx ou .xls', 'warning')
    
    conn = get_db()
    total_produtos = conn.execute('SELECT COUNT(*) as total FROM produtos').fetchone()['total']
    conn.close()
    
    return render_template('upload.html', total_produtos=total_produtos)

# ------------------------------------------------------------
# LEITURA DE ESTOQUE — COM UNIDADE E SOMA AUTOMÁTICA
# ------------------------------------------------------------

@app.route('/leitura', methods=['GET', 'POST'])
def leitura():
    if 'user_id' not in session:
        return redirect(url_for('login'))
    
    if request.method == 'POST':
        codigo = request.form.get('codigo_barras', '').strip()
        quantidade_str = request.form.get('quantidade', '1').strip()
        unidade = request.form.get('unidade', 'UN').strip().upper()
        
        if not codigo:
            flash('Código de barras não pode estar vazio!', 'warning')
            return redirect(url_for('leitura'))
        
        try:
            qtd = int(quantidade_str)
            if qtd <= 0:
                qtd = 1
        except:
            qtd = 1
        
        if not unidade:
            unidade = 'UN'
        
        produto = buscar_produto_por_ean(codigo)
        produto_id = produto['id'] if produto else None
        
        conn = get_db()
        c = conn.cursor()
        
        # Verifica se já existe leitura deste EAN + UNIDADE para este usuário
        existente = c.execute('''
            SELECT id, quantidade FROM leituras 
            WHERE usuario_id = ? AND codigo_barras = ? AND unidade = ?
            ORDER BY data_hora DESC LIMIT 1
        ''', (session['user_id'], codigo, unidade)).fetchone()
        
        if existente:
            nova_qtd = existente['quantidade'] + qtd
            c.execute('''
                UPDATE leituras 
                SET quantidade = ?, data_hora = ?
                WHERE id = ?
            ''', (nova_qtd, datetime.now().isoformat(), existente['id']))
            
            if produto:
                flash(f'➕ {produto["descricao"][:35]}... ({unidade}) — Total: {nova_qtd}', 'success')
            else:
                flash(f'➕ Código {codigo} ({unidade}) — Total: {nova_qtd}', 'success')
        else:
            c.execute('''
                INSERT INTO leituras (usuario_id, produto_id, codigo_barras, quantidade, unidade, data_hora)
                VALUES (?, ?, ?, ?, ?, ?)
            ''', (session['user_id'], produto_id, codigo, qtd, unidade, datetime.now().isoformat()))
            
            if produto:
                flash(f'✅ {produto["descricao"][:35]}... ({unidade}) — Qtd: {qtd}', 'success')
            else:
                flash(f'⚠️ Código {codigo} ({unidade}) — Qtd: {qtd} (não cadastrado)', 'warning')
        
        conn.commit()
        conn.close()
        return redirect(url_for('leitura'))
    
    # Mostra leituras AGRUPADAS por produto + unidade
    conn = get_db()
    leituras = conn.execute('''
        SELECT 
            l.codigo_barras,
            COALESCE(MAX(p.referencia), '—') as referencia,
            COALESCE(MAX(p.descricao), '— Não cadastrado —') as descricao,
            COALESCE(MAX(p.marca), '') as marca,
            l.unidade,
            SUM(l.quantidade) as quantidade_total,
            MAX(l.data_hora) as ultima_leitura
        FROM leituras l
        LEFT JOIN produtos p ON l.produto_id = p.id
        WHERE l.usuario_id = ?
        GROUP BY l.codigo_barras, l.unidade
        ORDER BY ultima_leitura DESC
    ''', (session['user_id'],)).fetchall()
    conn.close()
    
    return render_template('leitura.html', leituras=leituras, user_name=session['user_name'])

# ------------------------------------------------------------
# BUSCA AJAX
# ------------------------------------------------------------

@app.route('/buscar_produto/<ean>')
def buscar_produto_ajax(ean):
    produto = buscar_produto_por_ean(ean)
    if produto:
        conn = get_db()
        acumulado = conn.execute('''
            SELECT unidade, SUM(quantidade) as total FROM leituras 
            WHERE usuario_id = ? AND codigo_barras = ?
            GROUP BY unidade
        ''', (session.get('user_id', 0), ean)).fetchall()
        conn.close()
        
        unidades = {row['unidade']: row['total'] for row in acumulado}
        
        return {
            'encontrado': True,
            'referencia': produto['referencia'],
            'descricao': produto['descricao'],
            'marca': produto['marca'],
            'preco': produto['preco'],
            'preco_final': produto['preco_final'],
            'unidades_acumuladas': unidades
        }
    return {'encontrado': False}

# ------------------------------------------------------------
# CADASTRO RÁPIDO DE PRODUTO
# ------------------------------------------------------------

@app.route('/cadastrar_produto_rapido', methods=['POST'])
def cadastrar_produto_rapido():
    if 'user_id' not in session:
        return redirect(url_for('login'))
    
    ean = request.form.get('ean', '').strip()
    referencia = request.form.get('referencia', '').strip()
    descricao = request.form.get('descricao', '').strip()
    marca = request.form.get('marca', '').strip()
    preco_final = request.form.get('preco_final', '0').strip().replace(',', '.')
    
    if not ean or not descricao:
        flash('EAN e Descrição são obrigatórios!', 'danger')
        return redirect(url_for('leitura'))
    
    try:
        preco = float(preco_final) if preco_final else 0.0
    except:
        preco = 0.0
    
    conn = get_db()
    c = conn.cursor()
    existe = c.execute('SELECT id FROM produtos WHERE ean = ?', (ean,)).fetchone()
    
    if existe:
        flash('Este EAN já está cadastrado!', 'warning')
    else:
        c.execute('''
            INSERT INTO produtos (referencia, descricao, marca, ean, preco_final)
            VALUES (?, ?, ?, ?, ?)
        ''', (referencia, descricao, marca, ean, preco))
        conn.commit()
        flash(f'✅ Produto "{descricao}" cadastrado com sucesso!', 'success')
    
    conn.close()
    return redirect(url_for('leitura'))

# ------------------------------------------------------------
# RELATÓRIO
# ------------------------------------------------------------

@app.route('/relatorio')
def relatorio():
    if 'user_id' not in session:
        return redirect(url_for('login'))
    
    conn = get_db()
    resumo = conn.execute('''
        SELECT 
            COALESCE(MAX(p.referencia), '—') as referencia,
            COALESCE(MAX(p.descricao), 'Não cadastrado') as descricao,
            COALESCE(MAX(p.marca), '') as marca,
            COALESCE(MAX(p.preco_final), 0) as preco_final,
            l.unidade,
            SUM(l.quantidade) as total_qtd,
            COUNT(*) as total_registros,
            MAX(l.data_hora) as ultima_leitura
        FROM leituras l
        LEFT JOIN produtos p ON l.produto_id = p.id
        WHERE l.usuario_id = ? 
        GROUP BY l.codigo_barras, l.unidade
        ORDER BY ultima_leitura DESC
    ''', (session['user_id'],)).fetchall()
    
    total_geral = conn.execute('''
        SELECT SUM(quantidade) FROM leituras WHERE usuario_id = ?
    ''', (session['user_id'],)).fetchone()[0] or 0
    
    conn.close()
    
    return render_template('relatorio.html', resumo=resumo, 
                           total_geral=total_geral, user_name=session['user_name'])

@app.route('/exportar_csv')
def exportar_csv():
    if 'user_id' not in session:
        return redirect(url_for('login'))
    
    conn = get_db()
    dados = conn.execute('''
        SELECT 
            COALESCE(MAX(p.referencia), '—') as referencia,
            COALESCE(MAX(p.descricao), 'Não cadastrado') as descricao,
            COALESCE(MAX(p.marca), '') as marca,
            COALESCE(MAX(p.preco_final), 0) as preco_final,
            l.unidade,
            SUM(l.quantidade) as total_qtd,
            COUNT(*) as total_registros,
            MAX(l.data_hora) as ultima_leitura
        FROM leituras l
        LEFT JOIN produtos p ON l.produto_id = p.id
        WHERE l.usuario_id = ? 
        GROUP BY l.codigo_barras, l.unidade
    ''', (session['user_id'],)).fetchall()
    conn.close()
    
    output = io.StringIO()
    writer = csv.writer(output)
    writer.writerow(['Codigo', 'Descricao', 'Marca', 'Unidade', 'Preco_Final', 'Qtd_Total', 'Total_Registros', 'Ultima_Leitura'])
    for row in dados:
        writer.writerow([row['referencia'], row['descricao'], row['marca'], row['unidade'],
                         row['preco_final'], row['total_qtd'], row['total_registros'],
                         row['ultima_leitura'][:16]])
    
    return Response(
        output.getvalue(),
        mimetype='text/csv',
        headers={'Content-Disposition': 'attachment; filename=relatorio_estoque.csv'}
    )

@app.route('/limpar')
def limpar():
    if 'user_id' not in session:
        return redirect(url_for('login'))
    
    conn = get_db()
    conn.execute('DELETE FROM leituras WHERE usuario_id = ?', (session['user_id'],))
    conn.commit()
    conn.close()
    
    flash('Todos os registros foram apagados!', 'info')
    return redirect(url_for('leitura'))

if __name__ == '__main__':
    init_db()
    app.run(host='0.0.0.0', port=5000, debug=True)