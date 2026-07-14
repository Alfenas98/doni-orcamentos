#!/usr/bin/env python3
"""Gerador de Orçamentos - Doni Radiadores LTDA-ME"""

import tkinter as tk
from tkinter import ttk, messagebox
import sqlite3
import os
from datetime import datetime, timedelta
import re
from pathlib import Path
import sys

try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    XLSX_OK = True
except ImportError:
    XLSX_OK = False

try:
    from PIL import Image, ImageTk
    PIL_OK = True
except ImportError:
    PIL_OK = False

# Quando empacotado pelo PyInstaller, salva dados em Documentos do usuário
if getattr(sys, 'frozen', False):
    BASE_DIR = Path.home() / "Documents" / "DoniOrcamentos"
else:
    BASE_DIR = Path(__file__).parent / "DoniOrcamentos"
DATA_DIR    = BASE_DIR / "data"
CLIENTS_DIR = DATA_DIR / "clientes"
DB_PATH     = DATA_DIR / "orcamentos.db"
BACKUP_DIR  = DATA_DIR / "backups"
MAX_BACKUPS = 10

# Diretório de assets (funciona em dev e empacotado pelo PyInstaller)
# PyInstaller 6.x coloca datas em sys._MEIPASS (_internal/) em onedir e onefile
if getattr(sys, 'frozen', False):
    _ASSET_DIR = Path(sys._MEIPASS)
else:
    _ASSET_DIR = Path(__file__).parent

# ── helpers ──────────────────────────────────────────────────────────────────

def ensure_dirs():
    for d in (BASE_DIR, DATA_DIR, CLIENTS_DIR):
        d.mkdir(exist_ok=True)

def backup_db():
    try:
        BACKUP_DIR.mkdir(exist_ok=True)
        import shutil
        ts   = datetime.now().strftime('%Y%m%d_%H%M%S')
        dest = BACKUP_DIR / f"orcamentos_{ts}.db"
        if DB_PATH.exists():
            shutil.copy2(str(DB_PATH), str(dest))
        # Manter somente MAX_BACKUPS arquivos
        bkps = sorted(BACKUP_DIR.glob("orcamentos_*.db"))
        for old in bkps[:-MAX_BACKUPS]:
            try: old.unlink()
            except: pass
        return str(dest)
    except Exception:
        return None

def get_db():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys = ON")
    return conn

def init_db():
    with get_db() as c:
        c.executescript("""
        CREATE TABLE IF NOT EXISTS clientes (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            nome TEXT NOT NULL UNIQUE,
            contato TEXT, telefone TEXT, endereco TEXT, cnpj TEXT, cpf TEXT, email TEXT
        );
        CREATE TABLE IF NOT EXISTS orcamentos (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            cliente_id INTEGER NOT NULL,
            numero INTEGER NOT NULL,
            data TEXT NOT NULL,
            os_numero TEXT,
            prazo_pagto TEXT DEFAULT '30 DIAS',
            prazo_entrega TEXT DEFAULT '10 DIAS',
            frete TEXT DEFAULT 'SEM FRETE',
            garantia TEXT DEFAULT '90 DIAS',
            total_pecas REAL DEFAULT 0,
            total_servicos REAL DEFAULT 0,
            total_geral REAL DEFAULT 0,
            total_texto TEXT,
            status TEXT DEFAULT 'Pendente',
            xlsx_path TEXT,
            FOREIGN KEY (cliente_id) REFERENCES clientes(id),
            UNIQUE (cliente_id, numero)
        );
        CREATE TABLE IF NOT EXISTS orcamento_pecas (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            orcamento_id INTEGER NOT NULL,
            frota TEXT, codigo TEXT, descricao TEXT NOT NULL,
            unidade TEXT, ncm TEXT,
            quantidade REAL DEFAULT 1, valor_unitario REAL DEFAULT 0,
            FOREIGN KEY (orcamento_id) REFERENCES orcamentos(id)
        );
        CREATE TABLE IF NOT EXISTS orcamento_servicos (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            orcamento_id INTEGER NOT NULL,
            descricao TEXT NOT NULL,
            unidade TEXT DEFAULT 'SV',
            quantidade REAL DEFAULT 1, valor_unitario REAL DEFAULT 0,
            FOREIGN KEY (orcamento_id) REFERENCES orcamentos(id)
        );
        """)
        try:
            c.execute("ALTER TABLE orcamentos ADD COLUMN garantia TEXT DEFAULT '90 DIAS'")
        except Exception:
            pass
        try:
            c.execute("ALTER TABLE clientes ADD COLUMN cnpj_cpf TEXT")
        except Exception:
            pass
        try:
            c.execute("ALTER TABLE clientes ADD COLUMN email TEXT")
        except Exception:
            pass
        try:
            c.execute("ALTER TABLE clientes ADD COLUMN cnpj TEXT")
        except Exception:
            pass
        try:
            c.execute("ALTER TABLE clientes ADD COLUMN cpf TEXT")
        except Exception:
            pass
        # migra dado combinado para coluna separada cnpj (sem perder)
        try:
            c.execute("""UPDATE clientes SET cnpj=cnpj_cpf
                         WHERE (cnpj IS NULL OR cnpj='')
                           AND cnpj_cpf IS NOT NULL AND cnpj_cpf!=''""")
        except Exception:
            pass
        try:
            c.execute("ALTER TABLE orcamentos ADD COLUMN observacao TEXT DEFAULT ''")
        except Exception:
            pass
        # Feature: baixa de pagamentos
        c.executescript("""
        CREATE TABLE IF NOT EXISTS pagamentos (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            orcamento_id INTEGER NOT NULL,
            data_pagamento TEXT NOT NULL,
            forma_pagamento TEXT NOT NULL,
            valor REAL NOT NULL,
            obs TEXT DEFAULT '',
            FOREIGN KEY (orcamento_id) REFERENCES orcamentos(id)
        );
        """)
        try:
            c.execute("ALTER TABLE orcamentos ADD COLUMN valor_recebido REAL DEFAULT 0")
        except Exception:
            pass

def next_numero(cliente_id):
    with get_db() as c:
        r = c.execute("SELECT MAX(numero) FROM orcamentos WHERE cliente_id=?",
                      (cliente_id,)).fetchone()
    return (r[0] or 0) + 1

def fmt_brl(v):
    try:
        return f"R$ {float(v):,.2f}".replace(',', 'X').replace('.', ',').replace('X', '.')
    except Exception:
        return "R$ 0,00"

def _brl_parse(s):
    """Converte string de moeda BR (R$ 1.000,50) para float."""
    s = str(s).replace('R$', '').replace('\xa0', '').replace(' ', '').strip()
    if ',' in s and '.' in s:      # 1.000,50 → 1000.50
        s = s.replace('.', '').replace(',', '.')
    elif ',' in s:                  # 1000,50 → 1000.50
        s = s.replace(',', '.')
    try:
        return float(s or '0')
    except ValueError:
        return 0.0

def _fmt_brl_sv(sv):
    """Formata StringVar como moeda BR ao sair do campo (FocusOut)."""
    s = sv.get().strip()
    if not s:
        return                # campo vazio: não força "R$ 0,00"
    val = _brl_parse(s)
    sv.set(f"R$ {val:,.2f}".replace(',', 'X').replace('.', ',').replace('X', '.'))

def _raw_brl_sv(sv):
    """Remove a formatação R$ ao entrar no campo (FocusIn) pra facilitar edição."""
    val = _brl_parse(sv.get())
    sv.set('' if val == 0 else f"{val:.2f}".replace('.', ',').rstrip('0').rstrip(','))

# ── número por extenso (PT-BR) ───────────────────────────────────────────────

_UN  = ['','UM','DOIS','TRES','QUATRO','CINCO','SEIS','SETE','OITO','NOVE',
        'DEZ','ONZE','DOZE','TREZE','QUATORZE','QUINZE','DEZESSEIS',
        'DEZESSETE','DEZOITO','DEZENOVE']
_DZ  = ['','','VINTE','TRINTA','QUARENTA','CINQUENTA',
        'SESSENTA','SETENTA','OITENTA','NOVENTA']
_CE  = ['','CENTO','DUZENTOS','TREZENTOS','QUATROCENTOS','QUINHENTOS',
        'SEISCENTOS','SETECENTOS','OITOCENTOS','NOVECENTOS']

def _g(n):
    if n == 0:   return ''
    if n == 100: return 'CEM'
    p = []
    if n // 100:       p.append(_CE[n // 100])
    rem = n % 100
    if rem < 20:
        if rem: p.append(_UN[rem])
    else:
        p.append(_DZ[rem // 10])
        if rem % 10: p.append(_UN[rem % 10])
    return ' E '.join(p)

def extenso(val):
    val   = round(float(val or 0), 2)
    cents = round((val - int(val)) * 100)
    intv  = int(val)
    parts = []
    bi = intv // 1_000_000_000
    mi = (intv % 1_000_000_000) // 1_000_000
    mil = (intv % 1_000_000) // 1_000
    un  = intv % 1_000
    if bi:  parts.append(f"{_g(bi)} BILHAO{'ES' if bi > 1 else ''}")
    if mi:  parts.append(f"{_g(mi)} MILHAO{'ES' if mi > 1 else ''}")
    if mil: parts.append(f"{_g(mil)} MIL")
    if un:  parts.append(_g(un))
    reais = ' E '.join(p for p in parts if p) or 'ZERO'
    txt = f"{reais} REAL{'S' if intv != 1 else ''}"
    if cents:
        txt += f" E {_g(cents)} CENTAVO{'S' if cents != 1 else ''}"
    return txt

# ── geração Excel ─────────────────────────────────────────────────────────────

def gerar_excel(orc_id):
    if not XLSX_OK:
        messagebox.showerror("Erro", "openpyxl nao instalado.\nExecute: pip install openpyxl")
        return None

    with get_db() as c:
        orc  = c.execute("""SELECT o.*,cl.nome as cnome,cl.telefone as ctel,
                                   cl.cnpj as ccnpj,cl.cpf as ccpf,cl.email as cemail
                            FROM orcamentos o JOIN clientes cl ON cl.id=o.cliente_id
                            WHERE o.id=?""", (orc_id,)).fetchone()
        if not orc: return None
        pecas   = c.execute("SELECT * FROM orcamento_pecas   WHERE orcamento_id=?", (orc_id,)).fetchall()
        servicos= c.execute("SELECT * FROM orcamento_servicos WHERE orcamento_id=?", (orc_id,)).fetchall()

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = f"Orcamento {orc['numero']}"

    for col,w in [('A',3),('B',3),('C',3),('D',16.5),('E',15.5),('F',48),
                  ('G',10),('H',13),('I',12),('J',14),('K',13.5)]:
        ws.column_dimensions[col].width = w

    BLK  = PatternFill("solid", fgColor="000000")
    wbf  = Font(name='Arial', bold=True, size=9,  color='FFFFFF')
    bf10 = Font(name='Arial', bold=True, size=10)
    bf11 = Font(name='Arial', bold=True, size=11)
    blu  = Font(name='Arial', bold=True, size=11, color='0000FF')
    nf   = Font(name='Arial', size=10)
    sf   = Font(name='Arial', size=9)
    tf   = Font(name='Arial', size=8)
    LEFT = Alignment(horizontal='left')
    CTR  = Alignment(horizontal='center')

    def cell(coord, val, fnt=None, fill=None, aln=None, fmt=None):
        c = ws[coord]
        c.value = val
        if fnt:  c.font = fnt
        if fill: c.fill = fill
        if aln:  c.alignment = aln
        if fmt:  c.number_format = fmt
        return c

    def hdr(coord, txt):
        c = ws[coord]; c.value = txt; c.font = wbf; c.fill = BLK

    ws.merge_cells('E2:K2')
    cell('D2', 'Fornecedor:',   bf10)
    cell('E2', f'DONI RADIADORES LTDA-ME      JABOTICABAL "{orc["data"]}"', bf10, aln=LEFT)

    ws.merge_cells('E3:K3')
    cell('D3', 'Contato:',        bf10)
    cell('E3', 'JOSE ROBERTO DONI', bf11, aln=LEFT)

    ws.merge_cells('F4:K4')
    cell('D4', 'Telefone:',        bf10)
    cell('E4', '(16)32032183',     bf11)
    cell('F4', f'                                                          "ORCAMENTO-{orc["cnome"].upper()}"', blu, aln=LEFT)

    ws.merge_cells('E5:K5')
    cell('D5', 'Prazo Pagto:',  bf10)
    cell('E5', f'{orc["prazo_pagto"]}                                                                             ORC=No "{orc["numero"]}"', bf11, aln=LEFT)

    ws.merge_cells('G6:I6')
    ws.merge_cells('J6:K6')
    cell('D6', 'Prazo Entrega', bf10)
    cell('E6', orc['prazo_entrega'], bf11)
    cell('G6', f'Frete: {orc["frete"]}', bf11, aln=LEFT)
    cell('J6', f'Garantia: {orc["garantia"]}', bf11, aln=LEFT)

    cell('D7', f'Orc.No "{orc["numero"]}"', bf10)
    cell('E7', f'OS. "{orc["os_numero"] or ""}"', nf)
    _doc_lbl = ('CNPJ' if orc['ccnpj'] else '') or ('CPF' if orc['ccpf'] else '')
    _doc_val = orc['ccnpj'] or orc['ccpf'] or ''
    if orc['ccnpj'] and orc['ccpf']:
        cell('D8', 'CNPJ:', bf10); cell('E8', orc['ccnpj'], nf)
        cell('D9', 'CPF:',  bf10); cell('E9', orc['ccpf'],  nf)
    elif _doc_val:
        cell('D8', f'{_doc_lbl}:', bf10)
        cell('E8', _doc_val, nf)

    for col,txt in [('D','(Opcional)'),('E','(Opcional)'),('F','(Obrigatorio)'),
                    ('G','(Obrigatorio)'),('H','(Obrigatorio)'),('I','(Obrigatorio)'),
                    ('J','(Obrigatorio)'),('K','(Opcional)')]:
        cell(f'{col}9', txt, Font(name='Arial', bold=True, size=9))

    for col,txt in [('D','Frota'),('E','Codigo (Fabricante)'),('F','Descricao Peca'),
                    ('G','Unidade'),('H','Cod. NCM'),('I','Quantidade'),
                    ('J','Valor Unitario'),('K','Total')]:
        hdr(f'{col}10', txt)

    for i, p in enumerate(pecas[:10]):
        r = 11 + i
        cell(f'D{r}', p['frota']  or '', sf)
        cell(f'E{r}', p['codigo'] or '', sf, aln=Alignment(horizontal='right'))
        cell(f'F{r}', p['descricao'],    sf)
        cell(f'G{r}', p['unidade'] or '', sf)
        cell(f'H{r}', p['ncm']    or '', sf, aln=Alignment(horizontal='right'))
        cell(f'I{r}', p['quantidade'],   sf)
        cell(f'J{r}', p['valor_unitario'], sf, fmt='R$ #,##0.00')
        cell(f'K{r}', f'=I{r}*J{r}', sf, fmt='R$ #,##0.00')

    c21 = ws['K21']
    c21.value = '=SUM(K11:K20)'
    c21.font  = Font(name='Arial', size=10, color='FFFFFF')
    c21.fill  = BLK
    c21.number_format = 'R$ #,##0.00'

    obs_text = str(orc['observacao'] or '').strip() if orc['observacao'] else ''
    if obs_text:
        ws.merge_cells('D22:K24')
        obs_cell = ws['D22']
        obs_cell.value = f'Obs.: {obs_text}'
        obs_cell.font  = Font(name='Arial', size=8, italic=True)
        obs_cell.alignment = Alignment(horizontal='left', vertical='top', wrap_text=True)

    ws.merge_cells('D26:F26')
    c26 = ws['D26']; c26.font = wbf; c26.fill = BLK
    for col,txt in [('G','Unidade'),('H','Quantidade'),('I','V.Unitario'),('J','V.TOTAL')]:
        hdr(f'{col}26', txt)

    for i, s in enumerate(servicos[:7]):
        r = 27 + i
        ws.merge_cells(f'D{r}:F{r}')
        cell(f'D{r}', s['descricao'], tf, aln=LEFT)
        cell(f'G{r}', s['unidade'] or 'SV', sf)
        cell(f'H{r}', s['quantidade'],       sf)
        cell(f'I{r}', s['valor_unitario'],   sf, fmt='R$ #,##0.00')
        cell(f'J{r}', f'=H{r}*I{r}',        sf, fmt='R$ #,##0.00')

    for r in range(27 + len(servicos), 34):
        try: ws.merge_cells(f'D{r}:F{r}')
        except: pass

    cell('D28', 'NF.', nf)
    cell('D29', f'OS."{orc["os_numero"] or ""}" =============================FROTA No', nf)

    total_ext = orc['total_texto'] or f'({extenso(orc["total_geral"])})'
    ws.merge_cells('D33:F33')
    cell('D33', f'TOTAL DO ORCAMENTO-{total_ext}', tf, aln=CTR)

    c34 = ws['J34']
    c34.value  = '=SUM(J27:J33)+K21'
    c34.font   = Font(name='Arial', size=9, color='FFFFFF')
    c34.fill   = BLK
    c34.number_format = 'R$ #,##0.00'

    safe_name  = orc['cnome'].replace('/', '_').replace('\\', '_').replace(':', '_')
    client_dir = CLIENTS_DIR / safe_name
    client_dir.mkdir(exist_ok=True)
    data_safe  = orc['data'].replace('/', '-')
    path       = client_dir / f"Orcamento_{orc['numero']:04d}_{data_safe}.xlsx"
    wb.save(str(path))

    with get_db() as c:
        c.execute("UPDATE orcamentos SET xlsx_path=? WHERE id=?", (str(path), orc_id))

    return str(path)


# ── geracao PDF ───────────────────────────────────────────────────────────────

def gerar_pdf(orc_id):
    try:
        from reportlab.lib.pagesizes import A4, landscape
        from reportlab.lib import colors
        from reportlab.platypus import (SimpleDocTemplate, Table, TableStyle,
                                        Paragraph, Spacer, HRFlowable)
        from reportlab.lib.styles import ParagraphStyle
        from reportlab.lib.units import mm
        from reportlab.lib.enums import TA_LEFT, TA_CENTER, TA_RIGHT
    except ImportError:
        import subprocess as _sp
        _sp.run([sys.executable, '-m', 'pip', 'install', 'reportlab'], check=True)
        return gerar_pdf(orc_id)

    with get_db() as c:
        orc      = c.execute("""SELECT o.*, cl.nome as cnome,
                                       cl.cnpj as ccnpj, cl.cpf as ccpf, cl.email as cemail
                                FROM orcamentos o JOIN clientes cl ON cl.id=o.cliente_id
                                WHERE o.id=?""", (orc_id,)).fetchone()
        if not orc: return None
        pecas    = c.execute("SELECT * FROM orcamento_pecas    WHERE orcamento_id=?", (orc_id,)).fetchall()
        servicos = c.execute("SELECT * FROM orcamento_servicos WHERE orcamento_id=?", (orc_id,)).fetchall()

    safe_name  = orc['cnome'].replace('/', '_').replace('\\', '_').replace(':', '_')
    client_dir = CLIENTS_DIR / safe_name
    client_dir.mkdir(exist_ok=True)
    data_safe  = orc['data'].replace('/', '-')
    path       = client_dir / f"Orcamento_{orc['numero']:04d}_{data_safe}.pdf"

    NAVY   = colors.HexColor('#1a1a1a')   # P&B: era azul marinho
    BLK    = colors.HexColor('#1a1a1a')
    LGREY  = colors.HexColor('#e0e0e0')
    MGREY  = colors.HexColor('#bdbdbd')
    DGREY  = colors.HexColor('#757575')
    BGCELL = colors.HexColor('#f7f7f7')   # P&B: era azul claríssimo
    WHITE  = colors.white
    ROW2   = colors.HexColor('#f0f0f0')   # P&B: era azul claro nas linhas
    PAGE_W = 273*mm

    def ps(size=9, bold=False, italic=False, color=colors.black,
           align=TA_LEFT, leading=None):
        fn = ('Helvetica-Bold' if bold else
              'Helvetica-Oblique' if italic else 'Helvetica')
        return ParagraphStyle('', fontSize=size,
                              leading=leading or round(size * 1.3, 1),
                              fontName=fn, textColor=color, alignment=align,
                              spaceAfter=0, spaceBefore=0)

    def P(txt, **kw):
        return Paragraph(str(txt) if txt is not None else '', ps(**kw))

    def brl(v):
        try:
            return f"R$ {float(v):,.2f}".replace(',','X').replace('.', ',').replace('X','.')
        except Exception:
            return 'R$ 0,00'

    story = []

    # 1. CABECALHO
    comp_rows = [
        [P('DONI RADIADORES', bold=True, size=13, color=NAVY)],
        [Spacer(1, 2*mm)],
        [P('Jaboticabal - SP          Tel: (16) 3203-2183', size=8)],
    ]
    comp_tbl = Table(comp_rows, colWidths=[213*mm])
    comp_tbl.setStyle(TableStyle([
        ('VALIGN',       (0,0),(-1,-1), 'TOP'),
        ('TOPPADDING',   (0,0),(-1,-1), 1),
        ('BOTTOMPADDING',(0,0),(-1,-1), 1),
        ('LEFTPADDING',  (0,0),(-1,-1), 0),
        ('RIGHTPADDING', (0,0),(-1,-1), 0),
    ]))

    id_rows = [
        [P('ORCAMENTO', bold=True, size=12, color=WHITE, align=TA_CENTER)],
        [P(f'No. {orc["numero"]:04d}', bold=True, size=20, color=WHITE, align=TA_CENTER)],
        [P(f'Data: {orc["data"]}', size=9, color=WHITE, align=TA_CENTER)],
    ]
    id_tbl = Table(id_rows, colWidths=[60*mm])
    id_tbl.setStyle(TableStyle([
        ('BACKGROUND',   (0,0),(-1,-1), NAVY),
        ('VALIGN',       (0,0),(-1,-1), 'MIDDLE'),
        ('TOPPADDING',   (0,0),(-1,-1), 6),
        ('BOTTOMPADDING',(0,0),(-1,-1), 6),
        ('LEFTPADDING',  (0,0),(-1,-1), 4),
        ('RIGHTPADDING', (0,0),(-1,-1), 4),
    ]))

    header_tbl = Table([[comp_tbl, id_tbl]], colWidths=[213*mm, 60*mm])
    header_tbl.setStyle(TableStyle([
        ('VALIGN',       (0,0),(-1,-1), 'MIDDLE'),
        ('TOPPADDING',   (0,0),(-1,-1), 0),
        ('BOTTOMPADDING',(0,0),(-1,-1), 0),
        ('LEFTPADDING',  (0,0),(-1,-1), 0),
        ('RIGHTPADDING', (0,0),(-1,-1), 0),
    ]))
    story.append(header_tbl)
    story.append(HRFlowable(width=PAGE_W, thickness=2, color=NAVY,
                            spaceBefore=3*mm, spaceAfter=3*mm))

    # 2. DADOS DO CLIENTE & CONDICOES
    _base = [
        ('VALIGN',       (0,0),(-1,-1), 'MIDDLE'),
        ('TOPPADDING',   (0,0),(-1,-1), 3),
        ('BOTTOMPADDING',(0,0),(-1,-1), 3),
        ('LEFTPADDING',  (0,0),(-1,-1), 6),
        ('RIGHTPADDING', (0,0),(-1,-1), 6),
        ('BACKGROUND',   (0,0),(-1,-1), BGCELL),
        ('BOX',          (0,0),(-1,-1), 0.5, MGREY),
        ('LINEBEFORE',   (1,0),(2,-1),  0.5, MGREY),
    ]

    _cr = [
        [P('CLIENTE',       bold=True, size=7, color=DGREY),
         P('O.S. No.',      bold=True, size=7, color=DGREY),
         P('No. ORCAMENTO', bold=True, size=7, color=DGREY)],
        [P(orc['cnome'].upper(), bold=True, size=10),
         P(str(orc['os_numero'] or '-'), size=9),
         P(f'{orc["numero"]:04d}', bold=True, size=10)],
    ]
    _cstyle = list(_base)
    _doc_parts = []
    if orc['ccnpj']: _doc_parts.append(f'CNPJ: {orc["ccnpj"]}')
    if orc['ccpf']:  _doc_parts.append(f'CPF: {orc["ccpf"]}')
    if _doc_parts:
        _row_idx = len(_cr)
        _cr.append([P('   '.join(_doc_parts), size=8, color=DGREY),
                    P('', size=8), P('', size=8)])
        _cstyle.append(('SPAN', (0, _row_idx), (2, _row_idx)))
    client_tbl = Table(_cr, colWidths=[161*mm, 56*mm, 56*mm])
    client_tbl.setStyle(TableStyle(_cstyle))
    story.append(client_tbl)
    story.append(Spacer(1, 1.5*mm))

    cond_tbl = Table([
        [P('PRAZO DE PAGAMENTO', bold=True, size=7, color=DGREY),
         P('PRAZO DE ENTREGA',   bold=True, size=7, color=DGREY),
         P('FRETE',              bold=True, size=7, color=DGREY),
         P('GARANTIA',           bold=True, size=7, color=DGREY)],
        [P(str(orc['prazo_pagto']   or '-'), size=9),
         P(str(orc['prazo_entrega'] or '-'), size=9),
         P(str(orc['frete']         or '-'), size=9),
         P(str(orc['garantia']      or '-'), size=9)],
    ], colWidths=[68*mm, 68*mm, 69*mm, 68*mm])
    cond_tbl.setStyle(TableStyle(_base + [('LINEBEFORE', (3,0),(3,-1), 0.5, MGREY)]))
    story.append(cond_tbl)
    story.append(Spacer(1, 5*mm))

    # 3. TABELA DE PECAS
    _sec_style = TableStyle([
        ('BACKGROUND',   (0,0),(-1,-1), NAVY),
        ('TOPPADDING',   (0,0),(-1,-1), 4),
        ('BOTTOMPADDING',(0,0),(-1,-1), 4),
        ('LEFTPADDING',  (0,0),(-1,-1), 6),
        ('RIGHTPADDING', (0,0),(-1,-1), 6),
    ])

    tit_p = Table([[P('  PECAS', bold=True, size=9, color=WHITE)]], colWidths=[PAGE_W])
    tit_p.setStyle(_sec_style)
    story.append(tit_p)

    CW_P = [26*mm, 41*mm, 103*mm, 18*mm, 26*mm, 18*mm, 24*mm, 17*mm]

    hdrs_p = [
        ('Frota', TA_LEFT), ('Cod. Fabricante', TA_LEFT),
        ('Descricao da Peca', TA_LEFT), ('Unid.', TA_CENTER),
        ('NCM', TA_CENTER), ('Qtd', TA_CENTER),
        ('Vlr Unit.', TA_RIGHT), ('Total', TA_RIGHT),
    ]
    p_rows = [[P(h, bold=True, color=WHITE, size=8, align=a) for h, a in hdrs_p]]

    total_p = 0.0
    for p in pecas:
        tot = float(p['quantidade'] or 0) * float(p['valor_unitario'] or 0)
        total_p += tot
        p_rows.append([
            P(p['frota']     or '', size=8),
            P(p['codigo']    or '', size=8),
            P(p['descricao'] or '', size=8),
            P(p['unidade']   or '', size=8, align=TA_CENTER),
            P(p['ncm']       or '', size=8, align=TA_CENTER),
            P(f"{float(p['quantidade']):g}" if p['quantidade'] else '', size=8, align=TA_CENTER),
            P(brl(p['valor_unitario']), size=8, align=TA_RIGHT),
            P(brl(tot),                size=8, align=TA_RIGHT),
        ])

    while len(p_rows) - 1 < 10:
        p_rows.append([P('', size=8)] * 8)

    p_rows.append(
        [P('', size=8)] * 6 +
        [P('Subtotal:', bold=True, size=8, align=TA_RIGHT),
         P(brl(total_p), bold=True, size=8, color=WHITE, align=TA_RIGHT)]
    )

    pt = Table(p_rows, colWidths=CW_P, repeatRows=1)
    pt.setStyle(TableStyle([
        ('FONTSIZE',       (0,0), (-1,-1), 8),
        ('VALIGN',         (0,0), (-1,-1), 'MIDDLE'),
        ('TOPPADDING',     (0,0), (-1,-1), 2),
        ('BOTTOMPADDING',  (0,0), (-1,-1), 2),
        ('LEFTPADDING',    (0,0), (-1,-1), 3),
        ('RIGHTPADDING',   (0,0), (-1,-1), 3),
        ('GRID',           (0,0), (-1,-1), 0.25, LGREY),
        ('BOX',            (0,0), (-1,-1), 0.5,  BLK),
        ('BACKGROUND',     (0,0), (-1, 0), BLK),
        ('TEXTCOLOR',      (0,0), (-1, 0), WHITE),
        ('FONTNAME',       (0,0), (-1, 0), 'Helvetica-Bold'),
        ('ROWBACKGROUNDS', (0,1), (-1,-2), [WHITE, ROW2]),
        ('BACKGROUND',     (7,-1),(7,-1),  BLK),
        ('FONTNAME',       (6,-1),(7,-1),  'Helvetica-Bold'),
    ]))
    story.append(pt)
    story.append(Spacer(1, 3*mm))

    # 4. TABELA DE SERVICOS
    tit_s = Table([[P('  SERVICOS', bold=True, size=9, color=WHITE)]], colWidths=[PAGE_W])
    tit_s.setStyle(_sec_style)
    story.append(tit_s)

    CW_S = [157*mm, 21*mm, 23*mm, 37*mm, 35*mm]

    hdrs_s = [
        ('Descricao do Servico', TA_LEFT), ('Unid.', TA_CENTER),
        ('Qtd', TA_CENTER), ('Vlr Unit.', TA_RIGHT), ('Total', TA_RIGHT),
    ]
    s_rows = [[P(h, bold=True, color=WHITE, size=8, align=a) for h, a in hdrs_s]]

    total_s = 0.0
    for s in servicos:
        tot = float(s['quantidade'] or 0) * float(s['valor_unitario'] or 0)
        total_s += tot
        s_rows.append([
            P(s['descricao'] or '', size=8),
            P(s['unidade']   or 'SV', size=8, align=TA_CENTER),
            P(f"{float(s['quantidade']):g}" if s['quantidade'] else '', size=8, align=TA_CENTER),
            P(brl(s['valor_unitario']), size=8, align=TA_RIGHT),
            P(brl(tot),                size=8, align=TA_RIGHT),
        ])

    while len(s_rows) - 1 < 7:
        s_rows.append([P('', size=8)] * 5)

    s_rows.append(
        [P('', size=8)] * 3 +
        [P('Subtotal:', bold=True, size=8, align=TA_RIGHT),
         P(brl(total_s), bold=True, size=8, color=WHITE, align=TA_RIGHT)]
    )

    st = Table(s_rows, colWidths=CW_S, repeatRows=1)
    st.setStyle(TableStyle([
        ('FONTSIZE',       (0,0), (-1,-1), 8),
        ('VALIGN',         (0,0), (-1,-1), 'MIDDLE'),
        ('TOPPADDING',     (0,0), (-1,-1), 2),
        ('BOTTOMPADDING',  (0,0), (-1,-1), 2),
        ('LEFTPADDING',    (0,0), (-1,-1), 3),
        ('RIGHTPADDING',   (0,0), (-1,-1), 3),
        ('GRID',           (0,0), (-1,-1), 0.25, LGREY),
        ('BOX',            (0,0), (-1,-1), 0.5,  BLK),
        ('BACKGROUND',     (0,0), (-1, 0), BLK),
        ('TEXTCOLOR',      (0,0), (-1, 0), WHITE),
        ('FONTNAME',       (0,0), (-1, 0), 'Helvetica-Bold'),
        ('ROWBACKGROUNDS', (0,1), (-1,-2), [WHITE, ROW2]),
        ('BACKGROUND',     (4,-1),(4,-1),  BLK),
        ('FONTNAME',       (3,-1),(4,-1),  'Helvetica-Bold'),
    ]))
    story.append(st)
    story.append(Spacer(1, 3*mm))

    # 4b. OBSERVACAO (opcional)
    obs_text = str(orc['observacao'] or '').strip() if orc['observacao'] else ''
    if obs_text:
        obs_tbl = Table(
            [[P('Obs.:', bold=True, size=8, color=DGREY),
              P(obs_text, size=8, italic=True)]],
            colWidths=[18*mm, PAGE_W - 18*mm]
        )
        obs_tbl.setStyle(TableStyle([
            ('VALIGN',       (0,0),(-1,-1), 'TOP'),
            ('TOPPADDING',   (0,0),(-1,-1), 5),
            ('BOTTOMPADDING',(0,0),(-1,-1), 5),
            ('LEFTPADDING',  (0,0),(-1,-1), 6),
            ('RIGHTPADDING', (0,0),(-1,-1), 6),
            ('BACKGROUND',   (0,0),(-1,-1), BGCELL),
            ('BOX',          (0,0),(-1,-1), 0.5, MGREY),
        ]))
        story.append(obs_tbl)
        story.append(Spacer(1, 3*mm))

    # 5. TOTAL GERAL
    grand     = total_p + total_s
    total_ext = orc['total_texto'] or f'({extenso(orc["total_geral"])})'

    ext_row = Table([
        [P(f'Valor por extenso: {total_ext}', size=8, italic=True, color=DGREY),
         P(f'Status: {orc["status"]}', size=8, align=TA_RIGHT, color=DGREY)],
    ], colWidths=[PAGE_W - 50*mm, 50*mm])
    ext_row.setStyle(TableStyle([
        ('VALIGN',       (0,0),(-1,-1), 'MIDDLE'),
        ('TOPPADDING',   (0,0),(-1,-1), 0),
        ('BOTTOMPADDING',(0,0),(-1,-1), 2),
        ('LEFTPADDING',  (0,0),(-1,-1), 0),
        ('RIGHTPADDING', (0,0),(-1,-1), 0),
    ]))
    story.append(ext_row)

    tot_tbl = Table(
        [[P('TOTAL DO ORCAMENTO', bold=True, size=11, color=WHITE),
          P(brl(grand), bold=True, size=13, color=WHITE, align=TA_RIGHT)]],
        colWidths=[PAGE_W - 58*mm, 58*mm]
    )
    tot_tbl.setStyle(TableStyle([
        ('BACKGROUND',   (0,0),(-1,-1), NAVY),
        ('VALIGN',       (0,0),(-1,-1), 'MIDDLE'),
        ('TOPPADDING',   (0,0),(-1,-1), 7),
        ('BOTTOMPADDING',(0,0),(-1,-1), 7),
        ('LEFTPADDING',  (0,0),(-1,-1), 8),
        ('RIGHTPADDING', (0,0),(-1,-1), 8),
        ('BOX',          (0,0),(-1,-1), 0.5, NAVY),
    ]))
    story.append(tot_tbl)

    # 6. RODAPE
    story.append(Spacer(1, 5*mm))
    story.append(HRFlowable(width=PAGE_W, thickness=0.5, color=MGREY,
                            spaceBefore=0, spaceAfter=2*mm))
    story.append(P(
        'Doni Radiadores  |  Jaboticabal - SP  |  (16) 3203-2183',
        size=7, italic=True, color=DGREY, align=TA_CENTER
    ))

    doc = SimpleDocTemplate(str(path), pagesize=landscape(A4),
                            leftMargin=12*mm, rightMargin=12*mm,
                            topMargin=10*mm, bottomMargin=10*mm)
    doc.build(story)
    return str(path)


# ══════════════════════════════════════════════════════════════════════════════
# UI
# ══════════════════════════════════════════════════════════════════════════════

CLR_NAVY   = '#0d2b55'   # header / section title
CLR_BLUE   = '#1565C0'   # table headers / logo / accent
CLR_LBLUE  = '#1976D2'   # hover / lighter accent
CLR_BORDER = '#c8d6e5'   # borders / separators

STYLE_HDR  = {'bg': CLR_NAVY, 'fg': 'white', 'font': ('Arial', 15, 'bold')}
STYLE_BG   = '#eef2f7'   # page background (light blue-grey)
STYLE_CARD = '#ffffff'

# Colunas das tabelas: (chave, rotulo, largura_px)
PECAS_COLS = [
    ('frota',      'Frota',              68),
    ('codigo',     'Cod. Fabricante',   128),
    ('descricao',  'Descricao da Peca', 306),
    ('unidade',    'Unid.',              65),
    ('ncm',        'NCM',                98),
    ('quantidade', 'Qtd',                56),
    ('valor',      'Vlr Unit.',          88),
    ('total',      'Vlr Total',          95),
]

SERV_COLS = [
    ('descricao',  'Descricao do Servico', 487),
    ('unidade',    'Unid.',                 65),
    ('quantidade', 'Qtd',                   56),
    ('valor',      'Vlr Unit.',             97),
    ('total',      'Vlr Total',             95),
]

PECAS_UNIDADES = ['UN', 'PÇ', 'PAR', 'JG', 'CJ', 'CX', 'MT', 'M²', 'KG', 'L']
SERV_UNIDADES  = ['SV', 'UN', 'H', 'MT', 'M²']


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Doni Radiadores — Gerador de Orcamentos")
        self.geometry("1280x800")
        self.minsize(1100, 650)
        self.configure(bg=STYLE_BG)
        ensure_dirs(); init_db()
        backup_db()  # backup silencioso ao iniciar
        self._setup_style()
        try:
            self.iconbitmap(str(_ASSET_DIR / 'doni_icon.ico'))
        except Exception:
            pass
        self._build(); self._refresh_list()

    def _setup_style(self):
        st = ttk.Style(self)
        try:
            st.theme_use('clam')
        except Exception:
            pass
        # Notebook
        st.configure('TNotebook', background=CLR_NAVY, borderwidth=0,
                     tabmargins=[2, 0, 0, 0])
        st.configure('TNotebook.Tab',
                     background='#1a3a6e', foreground='white',
                     font=('Arial', 9, 'bold'), padding=[14, 7], borderwidth=0)
        st.map('TNotebook.Tab',
               background=[('selected', STYLE_BG), ('active', '#2a4a8e')],
               foreground=[('selected', CLR_NAVY), ('active', 'white')])
        # Buttons
        st.configure('TButton',
                     background='#dde6f0', foreground='#1a2744',
                     font=('Arial', 9), padding=[8, 4],
                     borderwidth=1, relief='flat')
        st.map('TButton',
               background=[('active', '#c5d5e8'), ('pressed', '#b0c4dc')])
        # Entry / Combobox
        st.configure('TEntry', fieldbackground='white')
        st.configure('TCombobox', fieldbackground='white')
        # LabelFrame
        st.configure('TLabelframe', background=STYLE_BG,
                     bordercolor=CLR_BORDER, relief='groove')
        st.configure('TLabelframe.Label', background=STYLE_BG,
                     foreground=CLR_NAVY, font=('Arial', 9, 'bold'))
        # Treeview
        st.configure('Treeview',
                     background='white', fieldbackground='white',
                     rowheight=25, font=('Arial', 9))
        st.configure('Treeview.Heading',
                     background=CLR_BLUE, foreground='white',
                     font=('Arial', 9, 'bold'), relief='flat', borderwidth=0)
        st.map('Treeview.Heading',
               background=[('active', CLR_LBLUE)],
               relief=[('active', 'flat')])
        st.map('Treeview',
               background=[('selected', '#bbdefb')],
               foreground=[('selected', CLR_NAVY)])
        # Scrollbar
        st.configure('Vertical.TScrollbar', background=CLR_BORDER,
                     troughcolor=STYLE_BG, arrowsize=12, borderwidth=0)
        st.configure('Horizontal.TScrollbar', background=CLR_BORDER,
                     troughcolor=STYLE_BG, arrowsize=12, borderwidth=0)

    # ── layout raiz ──────────────────────────────────────────────────────────

    def _build(self):
        # Header bar
        hdr = tk.Frame(self, bg=CLR_NAVY, height=64)
        hdr.pack(fill='x')
        hdr.pack_propagate(False)

        # Logo — doni_logo.png se disponivel, senao bloco "D" como fallback
        _logo_loaded = False
        if PIL_OK:
            try:
                _img = Image.open(str(_ASSET_DIR / 'doni_logo.png')).resize(
                    (52, 52), Image.LANCZOS)
                self._logo_photo = ImageTk.PhotoImage(_img)
                tk.Label(hdr, image=self._logo_photo, bg=CLR_NAVY,
                         borderwidth=0).pack(side='left', padx=(10, 0), pady=6)
                _logo_loaded = True
            except Exception:
                pass
        if not _logo_loaded:
            logo = tk.Frame(hdr, bg=CLR_BLUE, width=52, height=52)
            logo.pack(side='left', padx=(10, 0), pady=6)
            logo.pack_propagate(False)
            tk.Label(logo, text="D", bg=CLR_BLUE, fg='white',
                     font=('Arial', 24, 'bold')).pack(expand=True, fill='both')

        # Company name + subtitle
        info = tk.Frame(hdr, bg=CLR_NAVY)
        info.pack(side='left', padx=12)
        tk.Label(info, text="DONI RADIADORES", bg=CLR_NAVY, fg='white',
                 font=('Arial', 16, 'bold')).pack(anchor='w')
        tk.Label(info, text="Gerador de Orcamentos", bg=CLR_NAVY, fg='#90caf9',
                 font=('Arial', 9)).pack(anchor='w')

        # Accent line under header
        tk.Frame(self, bg=CLR_BLUE, height=3).pack(fill='x')

        nb = ttk.Notebook(self)
        nb.pack(fill='both', expand=True, padx=8, pady=8)
        self.nb = nb

        self._tab_list    = tk.Frame(nb, bg=STYLE_BG)
        self._tab_form    = tk.Frame(nb, bg=STYLE_BG)
        self._tab_clients = tk.Frame(nb, bg=STYLE_BG)
        self._tab_dash    = tk.Frame(nb, bg=STYLE_BG)

        nb.add(self._tab_list,    text="  Orcamentos  ")
        nb.add(self._tab_form,    text="  Novo / Editar  ")
        nb.add(self._tab_clients, text="  Clientes  ")
        nb.add(self._tab_dash,    text="  Painel  ")

        self._build_list_tab()
        self._build_form_tab()
        self._build_clients_tab()
        self._build_dash_tab()

    # ─────────────────────────────────────────────────────────────────────────
    # TAB 1 — lista / pesquisa
    # ─────────────────────────────────────────────────────────────────────────

    def _build_list_tab(self):
        t = self._tab_list

        sf = tk.LabelFrame(t, text=" Pesquisar ", bg=STYLE_BG, font=('Arial',9,'bold'))
        sf.pack(fill='x', padx=10, pady=(10,4))

        row = tk.Frame(sf, bg=STYLE_BG)
        row.pack(fill='x', padx=10, pady=6)

        def lbl(text): return tk.Label(row, text=text, bg=STYLE_BG)

        lbl("Cliente:").pack(side='left')
        self.sv_cliente = tk.StringVar()
        self._cb_search_cliente = ttk.Combobox(row, textvariable=self.sv_cliente, width=24)
        self._cb_search_cliente.pack(side='left', padx=(3,10))
        self._cb_search_cliente.bind('<<ComboboxSelected>>', lambda e: self._refresh_list())

        lbl("No Orc:").pack(side='left')
        self.sv_num = tk.StringVar()
        ttk.Entry(row, textvariable=self.sv_num, width=7).pack(side='left', padx=(3,10))

        lbl("Data:").pack(side='left')
        self.sv_data = tk.StringVar()
        ttk.Entry(row, textvariable=self.sv_data, width=10).pack(side='left', padx=(3,1))
        ttk.Button(row, text="📅", width=3,
                   command=lambda: self._open_calendar(self.sv_data)).pack(side='left', padx=(0,8))

        lbl("De:").pack(side='left')
        self.sv_de = tk.StringVar()
        ttk.Entry(row, textvariable=self.sv_de, width=10).pack(side='left', padx=(3,1))
        ttk.Button(row, text="📅", width=3,
                   command=lambda: self._open_calendar(self.sv_de)).pack(side='left', padx=(0,8))

        lbl("Ate:").pack(side='left')
        self.sv_ate = tk.StringVar()
        ttk.Entry(row, textvariable=self.sv_ate, width=10).pack(side='left', padx=(3,1))
        ttk.Button(row, text="📅", width=3,
                   command=lambda: self._open_calendar(self.sv_ate)).pack(side='left', padx=(0,8))

        lbl("Status:").pack(side='left')
        self.sv_status = tk.StringVar(value='Todos')
        ttk.Combobox(row, textvariable=self.sv_status,
                     values=['Todos','Pendente','A Receber','Recebido'],
                     width=11, state='readonly').pack(side='left', padx=(3,10))

        ttk.Button(row, text="Pesquisar", command=self._refresh_list).pack(side='left', padx=4)
        ttk.Button(row, text="Limpar",    command=self._clear_search).pack(side='left')

        # Segunda linha de pesquisa — busca por descricao
        row2 = tk.Frame(sf, bg=STYLE_BG)
        row2.pack(fill='x', padx=10, pady=(0,6))
        tk.Label(row2, text="Descricao:", bg=STYLE_BG).pack(side='left')
        self.sv_desc = tk.StringVar()
        ttk.Entry(row2, textvariable=self.sv_desc, width=40).pack(side='left', padx=(3,10))
        ttk.Button(row2, text="Pesquisar", command=self._refresh_list).pack(side='left', padx=4)

        # area principal: treeview + painel de botoes
        main = tk.Frame(t, bg=STYLE_BG)
        main.pack(fill='both', expand=True, padx=10, pady=(0,8))

        # painel de botoes — direita, largura fixa
        bp = tk.Frame(main, bg=STYLE_BG, width=160)
        bp.pack(side='right', fill='y', padx=(6,0), pady=4)
        bp.pack_propagate(False)

        def abtn(txt, cmd, color=None, pady=2):
            b = tk.Button(bp, text=txt, font=('Arial',9), relief='flat',
                          bg=color or '#dde6f0', activebackground='#c5d5e8',
                          cursor='hand2', anchor='w', padx=8, command=cmd)
            b.pack(fill='x', pady=pady, ipady=5)
            return b

        abtn("+ Novo Orcamento",   self._new_budget,    CLR_BLUE).config(fg='white', activeforeground='white', activebackground=CLR_LBLUE)
        tk.Frame(bp, bg=CLR_BORDER, height=1).pack(fill='x', pady=6)
        abtn("  Editar",           self._edit_budget)
        abtn("  Duplicar",         self._duplicate_budget)
        abtn("  Receber/Baixar",   self._dlg_baixa, '#1b5e20').config(fg='white', activeforeground='white', activebackground='#2e7d32')
        abtn("  Gerar Excel",      self._gen_excel)
        abtn("  Abrir Excel",      self._open_excel)
        abtn("  Gerar PDF",        self._gen_pdf)
        abtn("  Abrir PDF",        self._open_pdf)
        tk.Frame(bp, bg=CLR_BORDER, height=1).pack(fill='x', pady=6)
        abtn("  Marcar Pendente",  lambda: self._set_status('Pendente'))
        abtn("  Marcar A Receber", lambda: self._set_status('A Receber'), '#e65100').config(fg='white', activeforeground='white')
        abtn("  Marcar Recebido",  lambda: self._set_status('Recebido'), '#1b5e20').config(fg='white', activeforeground='white')
        tk.Frame(bp, bg=CLR_BORDER, height=1).pack(fill='x', pady=6)
        abtn("  Excluir",          self._delete_budget, '#c62828').config(fg='white', activeforeground='white')

        # treeview + scrollbars
        tree_frame = tk.Frame(main, bg=STYLE_BG)
        tree_frame.pack(side='left', fill='both', expand=True)

        cols = ('id','num','cliente','data','os','total','recebido','status')
        self.tree = ttk.Treeview(tree_frame, columns=cols, show='headings', selectmode='browse')
        heads = [('id','ID',50,'center'),('num','No Orc.',70,'center'),
                 ('cliente','Cliente',240,'w'),('data','Data',100,'center'),
                 ('os','OS',100,'center'),('total','Total',120,'e'),
                 ('recebido','Vlr Recebido',110,'e'),
                 ('status','Status',90,'center')]
        for cid,txt,w,anc in heads:
            self.tree.heading(cid, text=txt, command=lambda c=cid: self._sort_tree(c))
            self.tree.column(cid, width=w, anchor=anc)

        self.tree.tag_configure('Pendente',  background='#fff8e1')
        self.tree.tag_configure('A Receber', background='#fff3e0', foreground='#b7770d')
        self.tree.tag_configure('Recebido',  background='#e8f5e9')

        vsb = ttk.Scrollbar(tree_frame, orient='vertical',   command=self.tree.yview)
        hsb = ttk.Scrollbar(tree_frame, orient='horizontal', command=self.tree.xview)
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

        hsb.pack(side='bottom', fill='x')
        vsb.pack(side='right',  fill='y')
        self.tree.pack(side='left', fill='both', expand=True)

        self.tree.bind('<Double-1>', lambda e: self._edit_budget())
        self.tree.bind('<Button-3>', self._ctx_menu)
        self._sort_col = None
        self._sort_rev = False

    def _ctx_menu(self, event):
        row = self.tree.identify_row(event.y)
        if not row: return
        self.tree.selection_set(row)
        m = tk.Menu(self, tearoff=0)
        m.add_command(label="  Editar",           command=self._edit_budget)
        m.add_command(label="  Duplicar",         command=self._duplicate_budget)
        m.add_command(label="  Receber/Baixar",   command=self._dlg_baixa)
        m.add_command(label="  Gerar Excel",      command=self._gen_excel)
        m.add_command(label="  Abrir Excel",      command=self._open_excel)
        m.add_command(label="  Gerar PDF",        command=self._gen_pdf)
        m.add_command(label="  Abrir PDF",        command=self._open_pdf)
        m.add_separator()
        m.add_command(label="  Marcar Pendente",  command=lambda: self._set_status('Pendente'))
        m.add_command(label="  Marcar A Receber", command=lambda: self._set_status('A Receber'))
        m.add_command(label="  Marcar Recebido",  command=lambda: self._set_status('Recebido'))
        m.add_separator()
        m.add_command(label="  Excluir",          command=self._delete_budget)
        m.tk_popup(event.x_root, event.y_root)

    def _sort_tree(self, col):
        items = [(self.tree.set(k, col), k) for k in self.tree.get_children('')]
        try: items.sort(key=lambda x: float(x[0].replace('R$','').replace('.','').replace(',','.')), reverse=self._sort_rev)
        except: items.sort(reverse=self._sort_rev)
        for idx,(_, k) in enumerate(items):
            self.tree.move(k, '', idx)
        self._sort_rev = not self._sort_rev

    def _refresh_list(self):
        for i in self.tree.get_children():
            self.tree.delete(i)

        q = """SELECT o.id,o.numero,c.nome,o.data,o.os_numero,o.total_geral,
                      COALESCE(o.valor_recebido,0) as valor_recebido,o.status
               FROM orcamentos o JOIN clientes c ON c.id=o.cliente_id WHERE 1=1"""
        p = []
        if self.sv_cliente.get().strip():
            q += " AND c.nome LIKE ?"; p.append(f'%{self.sv_cliente.get().strip()}%')
        if self.sv_num.get().strip():
            try: q += " AND o.numero=?"; p.append(int(self.sv_num.get().strip()))
            except: pass
        if self.sv_data.get().strip():
            q += " AND o.data LIKE ?"; p.append(f'%{self.sv_data.get().strip()}%')
        if self.sv_status.get() != 'Todos':
            q += " AND o.status=?"; p.append(self.sv_status.get())
        desc_txt = self.sv_desc.get().strip()
        if desc_txt:
            q += """ AND (
                EXISTS (SELECT 1 FROM orcamento_pecas op WHERE op.orcamento_id=o.id
                        AND (op.descricao LIKE ? OR op.codigo LIKE ?))
                OR EXISTS (SELECT 1 FROM orcamento_servicos os WHERE os.orcamento_id=o.id
                           AND os.descricao LIKE ?)
                OR o.observacao LIKE ?
            )"""
            like = f'%{desc_txt}%'
            p += [like, like, like, like]
        q += " ORDER BY o.id DESC"

        with get_db() as c:
            rows = c.execute(q, p).fetchall()

        # filtro por periodo (Python-side, datas sao DD/MM/YYYY)
        de_str  = self.sv_de.get().strip()
        ate_str = self.sv_ate.get().strip()
        if de_str or ate_str:
            def _pd(s):
                try: return datetime.strptime(s.strip(), '%d/%m/%Y')
                except: return None
            de_dt  = _pd(de_str)  if de_str  else None
            ate_dt = _pd(ate_str) if ate_str else None
            filtered = []
            for r in rows:
                rd = _pd(r['data'])
                if rd:
                    if de_dt  and rd < de_dt:  continue
                    if ate_dt and rd > ate_dt: continue
                filtered.append(r)
            rows = filtered

        for r in rows:
            vr     = float(r['valor_recebido'] or 0)
            tot    = float(r['total_geral']    or 0)
            status = r['status']
            # auto-correct status when fully paid
            if vr >= tot > 0 and status != 'Recebido':
                with get_db() as c:
                    c.execute("UPDATE orcamentos SET status='Recebido' WHERE id=?", (r['id'],))
                status = 'Recebido'
            self.tree.insert('', 'end',
                values=(r['id'], r['numero'], r['nome'], r['data'],
                        r['os_numero'] or '-', fmt_brl(tot),
                        fmt_brl(vr) if vr else 'R$ 0,00', status),
                tags=(status,))

        # atualiza painel financeiro
        try: self._refresh_dash()
        except Exception: pass

    def _clear_search(self):
        self.sv_cliente.set(''); self.sv_num.set('')
        self.sv_data.set(''); self.sv_status.set('Todos')
        self.sv_de.set('');   self.sv_ate.set('')
        self.sv_desc.set('')
        self._refresh_list()

    def _selected_id(self):
        sel = self.tree.selection()
        if not sel: messagebox.showwarning("Aviso","Selecione um orcamento."); return None
        return self.tree.item(sel[0])['values'][0]

    def _set_status(self, status):
        oid = self._selected_id()
        if not oid: return
        with get_db() as c:
            c.execute("UPDATE orcamentos SET status=? WHERE id=?", (status, oid))
        self._refresh_list()

    def _gen_excel(self):
        oid = self._selected_id()
        if not oid: return
        path = gerar_excel(oid)
        if path:
            if messagebox.askyesno("Excel criado", f"Salvo em:\n{path}\n\nAbrir agora?"):
                os.startfile(path)
            self._refresh_list()

    def _open_excel(self):
        oid = self._selected_id()
        if not oid: return
        with get_db() as c:
            r = c.execute("SELECT xlsx_path FROM orcamentos WHERE id=?", (oid,)).fetchone()
        path = r['xlsx_path'] if r else None
        if path and os.path.exists(path):
            os.startfile(path)
        else:
            if messagebox.askyesno("Arquivo nao encontrado", "Gerar Excel agora?"):
                p = gerar_excel(oid)
                if p: os.startfile(p)
                self._refresh_list()

    def _gen_pdf(self):
        oid = self._selected_id()
        if not oid: return
        path = gerar_pdf(oid)
        if path:
            if messagebox.askyesno("PDF criado", f"Salvo em:\n{path}\n\nAbrir agora?"):
                os.startfile(path)

    def _open_pdf(self):
        oid = self._selected_id()
        if not oid: return
        with get_db() as c:
            r = c.execute("SELECT xlsx_path FROM orcamentos WHERE id=?", (oid,)).fetchone()
        pdf_path = None
        if r and r['xlsx_path']:
            candidate = r['xlsx_path'].replace('.xlsx', '.pdf')
            if os.path.exists(candidate):
                pdf_path = candidate
        if pdf_path:
            os.startfile(pdf_path)
        else:
            if messagebox.askyesno("Arquivo nao encontrado", "Gerar PDF agora?"):
                p = gerar_pdf(oid)
                if p: os.startfile(p)

    def _new_budget(self):
        self._clear_form()
        self.nb.select(1)

    def _edit_budget(self):
        oid = self._selected_id()
        if not oid: return
        self._load_form(oid)
        self.nb.select(1)

    def _duplicate_budget(self):
        """Clona um orcamento existente como base para um novo."""
        oid = self._selected_id()
        if not oid: return
        self._load_form(oid)
        self._edit_id = None          # trata como novo ao salvar
        self.fv_data.set(datetime.now().strftime('%d/%m/%Y'))
        self.fv_status.set('Pendente')
        self._suggest_numero()        # sugere próximo número disponível
        self.nb.select(1)
        novo_num = self.fv_num.get()
        messagebox.showinfo("Duplicar",
            f"Orc. copiado como N°{novo_num}. Edite e salve para criar.")

    def _delete_budget(self):
        oid = self._selected_id()
        if not oid: return
        vals = self.tree.item(self.tree.selection()[0])['values']
        if not messagebox.askyesno("Confirmar", f"Excluir orcamento N°{vals[1]} - {vals[2]}?"): return
        with get_db() as c:
            c.execute("DELETE FROM pagamentos         WHERE orcamento_id=?", (oid,))
            c.execute("DELETE FROM orcamento_pecas    WHERE orcamento_id=?", (oid,))
            c.execute("DELETE FROM orcamento_servicos WHERE orcamento_id=?", (oid,))
            c.execute("DELETE FROM orcamentos         WHERE id=?",           (oid,))
        self._refresh_list()

    def _dlg_baixa(self):
        oid = self._selected_id()
        if not oid: return

        with get_db() as c:
            orc = c.execute(
                """SELECT o.*, cl.nome as cnome FROM orcamentos o
                   JOIN clientes cl ON cl.id=o.cliente_id WHERE o.id=?""",
                (oid,)).fetchone()
            hist = c.execute(
                """SELECT * FROM pagamentos WHERE orcamento_id=? ORDER BY id""",
                (oid,)).fetchall()

        if not orc: return

        total_geral   = float(orc['total_geral'] or 0)
        valor_recebido = float(orc['valor_recebido'] or 0)
        saldo         = max(0.0, total_geral - valor_recebido)

        dlg = tk.Toplevel(self)
        dlg.title(f"Baixa — Orc. N° {orc['numero']} — {orc['cnome']}")
        dlg.resizable(False, False)
        dlg.transient(self)
        dlg.grab_set()
        dlg.configure(bg=STYLE_BG)

        # ── Resumo ──────────────────────────────────────────────────────────
        res_f = tk.LabelFrame(dlg, text=" Resumo ", bg=STYLE_BG, font=('Arial',9,'bold'))
        res_f.pack(fill='x', padx=12, pady=(10,4))

        def row_res(label, value, fg='#333'):
            f = tk.Frame(res_f, bg=STYLE_BG); f.pack(fill='x', padx=10, pady=2)
            tk.Label(f, text=label, bg=STYLE_BG, width=18, anchor='w').pack(side='left')
            tk.Label(f, text=value, bg=STYLE_BG, fg=fg, font=('Arial',9,'bold')).pack(side='left')

        row_res("Total do Orcamento:", fmt_brl(total_geral))
        row_res("Ja Recebido:",        fmt_brl(valor_recebido), '#2e7d32')
        row_res("Saldo a Receber:",    fmt_brl(saldo),
                '#c62828' if saldo > 0 else '#2e7d32')

        # ── Novo Pagamento ───────────────────────────────────────────────────
        np_f = tk.LabelFrame(dlg, text=" Novo Pagamento ", bg=STYLE_BG, font=('Arial',9,'bold'))
        np_f.pack(fill='x', padx=12, pady=4)

        sv_valor = tk.StringVar(value=fmt_brl(saldo))
        sv_data  = tk.StringVar(value=datetime.now().strftime('%d/%m/%Y'))
        sv_forma = tk.StringVar(value='PIX')
        sv_obs   = tk.StringVar()

        def nr(lbl_txt, widget_fn):
            f = tk.Frame(np_f, bg=STYLE_BG); f.pack(fill='x', padx=10, pady=3)
            tk.Label(f, text=lbl_txt, bg=STYLE_BG, width=12, anchor='w').pack(side='left')
            widget_fn(f)
            return f

        nr("Valor:", lambda f: ttk.Entry(f, textvariable=sv_valor, width=18).pack(side='left', padx=4))

        def _data_row(f):
            ttk.Entry(f, textvariable=sv_data, width=12).pack(side='left', padx=(4,1))
            ttk.Button(f, text="📅", width=3,
                       command=lambda: self._open_calendar(sv_data)).pack(side='left', padx=(0,4))
        nr("Data:", _data_row)

        nr("Forma:", lambda f: ttk.Combobox(f, textvariable=sv_forma, width=16, state='readonly',
           values=['PIX','Dinheiro','Boleto','Cartao','Transferencia','Cheque']).pack(side='left', padx=4))
        nr("Obs:", lambda f: ttk.Entry(f, textvariable=sv_obs, width=40).pack(side='left', padx=4))

        # ── Historico ───────────────────────────────────────────────────────
        hf = tk.LabelFrame(dlg, text=" Historico de Pagamentos ", bg=STYLE_BG, font=('Arial',9,'bold'))
        hf.pack(fill='x', padx=12, pady=4)

        h_cols = ('data','forma','valor','obs')
        h_tree = ttk.Treeview(hf, columns=h_cols, show='headings', height=4)
        for cid, txt, w in [('data','Data',90),('forma','Forma',100),
                             ('valor','Valor',110),('obs','Obs',250)]:
            h_tree.heading(cid, text=txt)
            h_tree.column(cid, width=w, anchor='center' if cid!='obs' else 'w')
        h_tree.pack(fill='x', padx=6, pady=6)

        for h in hist:
            h_tree.insert('','end', values=(
                h['data_pagamento'], h['forma_pagamento'],
                fmt_brl(h['valor']), h['obs'] or ''))

        # ── Botoes ──────────────────────────────────────────────────────────
        bf = tk.Frame(dlg, bg=STYLE_BG)
        bf.pack(fill='x', padx=12, pady=(4,10))

        def _confirmar():
            btn_confirmar.config(state='disabled')
            val = _brl_parse(sv_valor.get())
            if val <= 0:
                messagebox.showerror("Erro", "Valor deve ser maior que zero.", parent=dlg)
                btn_confirmar.config(state='normal')
                return
            dt = sv_data.get().strip()
            if not dt:
                messagebox.showerror("Erro", "Informe a data.", parent=dlg)
                btn_confirmar.config(state='normal')
                return
            try:
                with get_db() as c:
                    c.execute("""INSERT INTO pagamentos
                                 (orcamento_id, data_pagamento, forma_pagamento, valor, obs)
                                 VALUES (?,?,?,?,?)""",
                              (oid, dt, sv_forma.get(), val, sv_obs.get().strip()))
                    novo_recebido = valor_recebido + val
                    novo_status   = 'Recebido' if novo_recebido >= total_geral else orc['status']
                    c.execute("""UPDATE orcamentos SET valor_recebido=?, status=? WHERE id=?""",
                              (novo_recebido, novo_status, oid))
                dlg.destroy()
                self._refresh_list()
                self._refresh_dash()
                messagebox.showinfo("Baixa registrada",
                    f"Pagamento de {fmt_brl(val)} registrado com sucesso!")
            finally:
                try: btn_confirmar.config(state='normal')
                except Exception: pass

        tk.Button(bf, text="Confirmar Baixa", font=('Arial',9,'bold'),
                  bg='#1b5e20', fg='white', relief='flat', padx=10, pady=5,
                  activebackground='#2e7d32', cursor='hand2',
                  command=_confirmar).pack(side='left', padx=4)
        ttk.Button(bf, text="Cancelar", command=dlg.destroy).pack(side='left', padx=4)

        dlg.update_idletasks()
        dlg.geometry(f'+{self.winfo_x()+200}+{self.winfo_y()+150}')

    # ─────────────────────────────────────────────────────────────────────────
    # TAB 2 — formulario novo/editar
    # ─────────────────────────────────────────────────────────────────────────

    def _build_form_tab(self):
        t = self._tab_form
        self._edit_id = None

        canvas = tk.Canvas(t, bg=STYLE_BG, highlightthickness=0)
        self._form_canvas = canvas          # ref para reset de scroll em _load_form
        vsb    = ttk.Scrollbar(t, orient='vertical', command=canvas.yview)
        canvas.configure(yscrollcommand=vsb.set)
        vsb.pack(side='right', fill='y')
        canvas.pack(side='left', fill='both', expand=True)

        self._form_inner = tk.Frame(canvas, bg=STYLE_BG)
        win = canvas.create_window((0,0), window=self._form_inner, anchor='nw')

        def _resize(e):
            canvas.configure(scrollregion=canvas.bbox('all'))
            canvas.itemconfig(win, width=canvas.winfo_width())
        self._form_inner.bind('<Configure>', _resize)
        canvas.bind('<Configure>', _resize)

        def _scroll(e):
            canvas.yview_scroll(int(-1*(e.delta/120)), 'units')
        canvas.bind_all('<MouseWheel>', _scroll)

        self._build_form_widgets(self._form_inner)

    def _build_form_widgets(self, parent):
        gf = tk.LabelFrame(parent, text=" Informacoes ", bg=STYLE_BG, font=('Arial',9,'bold'))
        gf.pack(fill='x', padx=14, pady=8)

        def row_frame():
            f = tk.Frame(gf, bg=STYLE_BG); f.pack(fill='x', padx=10, pady=4); return f

        def lbl(f, txt, w=14):
            tk.Label(f, text=txt, bg=STYLE_BG, width=w, anchor='w').pack(side='left')

        r1 = row_frame()
        lbl(r1, "Cliente: *")
        self.fv_cliente = tk.StringVar()
        self._cb_cliente = ttk.Combobox(r1, textvariable=self.fv_cliente, width=36)
        self._cb_cliente.pack(side='left', padx=4)
        ttk.Button(r1, text="+ Novo Cliente", command=self._dlg_add_client).pack(side='left', padx=4)
        self.fv_cliente.trace_add('write', self._suggest_numero)
        lbl(r1, "Data: *", 8)
        self.fv_data = tk.StringVar(value=datetime.now().strftime('%d/%m/%Y'))
        ttk.Entry(r1, textvariable=self.fv_data, width=12).pack(side='left', padx=(4,1))
        ttk.Button(r1, text="📅", width=3, command=self._open_calendar).pack(side='left', padx=(0,4))

        r2 = row_frame()
        lbl(r2, "No OS:")
        self.fv_os = tk.StringVar()
        ttk.Entry(r2, textvariable=self.fv_os, width=14).pack(side='left', padx=4)
        lbl(r2, "No Orc.:", 9)
        self.fv_num = tk.StringVar()
        ttk.Entry(r2, textvariable=self.fv_num, width=7).pack(side='left', padx=4)
        lbl(r2, "Status:", 8)
        self.fv_status = tk.StringVar(value='Pendente')
        ttk.Combobox(r2, textvariable=self.fv_status,
                     values=['Pendente','A Receber','Recebido'],
                     width=14, state='readonly').pack(side='left', padx=4)

        r3 = row_frame()
        lbl(r3, "Prazo Pagto:")
        self.fv_pagto = tk.StringVar(value='30 DIAS')
        ttk.Combobox(r3, textvariable=self.fv_pagto, width=15,
                     values=['A VISTA','7 DIAS','15 DIAS','30 DIAS',
                             '45 DIAS','60 DIAS','90 DIAS']).pack(side='left', padx=4)
        lbl(r3, "Prazo Entrega:", 14)
        self.fv_entrega = tk.StringVar(value='10 DIAS')
        ttk.Combobox(r3, textvariable=self.fv_entrega, width=11,
                     values=['IMEDIATO','3 DIAS','5 DIAS','7 DIAS',
                             '10 DIAS','15 DIAS','20 DIAS','30 DIAS']).pack(side='left', padx=4)
        lbl(r3, "Frete:", 7)
        self.fv_frete = tk.StringVar(value='SEM FRETE')
        ttk.Combobox(r3, textvariable=self.fv_frete, width=14,
                     values=['SEM FRETE','FOB','CIF','A COMBINAR']).pack(side='left', padx=4)
        lbl(r3, "Garantia:", 9)
        self.fv_garantia = tk.StringVar(value='90 DIAS')
        ttk.Combobox(r3, textvariable=self.fv_garantia, width=13,
                     values=['SEM GARANTIA','30 DIAS','60 DIAS','90 DIAS',
                             '6 MESES','1 ANO','2 ANOS']).pack(side='left', padx=4)

        self._build_pecas_section(parent)
        self._build_servicos_section(parent)

        obs_f = tk.LabelFrame(parent, text=" Observacao ", bg=STYLE_BG, font=('Arial',9,'bold'))
        obs_f.pack(fill='x', padx=14, pady=6)
        self._txt_obs = tk.Text(obs_f, height=3, font=('Arial', 9), wrap='word',
                                relief='flat', bd=1, bg='white', padx=4, pady=4,
                                highlightthickness=1, highlightbackground=CLR_BORDER)
        self._txt_obs.pack(fill='x', expand=True, padx=6, pady=(4, 6))

        tf = tk.LabelFrame(parent, text=" Totais ", bg=STYLE_BG, font=('Arial',9,'bold'))
        tf.pack(fill='x', padx=14, pady=6)

        trow = tk.Frame(tf, bg=STYLE_BG); trow.pack(fill='x', padx=10, pady=6)
        tk.Label(trow, text="Pecas: R$",    bg=STYLE_BG).pack(side='left')
        self.lbl_tp = tk.Label(trow, text="0,00", bg=STYLE_BG, font=('Arial',10,'bold'), width=12, anchor='e')
        self.lbl_tp.pack(side='left', padx=(2,14))
        tk.Label(trow, text="Servicos: R$", bg=STYLE_BG).pack(side='left')
        self.lbl_ts = tk.Label(trow, text="0,00", bg=STYLE_BG, font=('Arial',10,'bold'), width=12, anchor='e')
        self.lbl_ts.pack(side='left', padx=(2,14))
        tk.Label(trow, text="TOTAL GERAL: R$", bg=STYLE_BG, font=('Arial',11,'bold')).pack(side='left')
        self.lbl_tg = tk.Label(trow, text="0,00", bg=STYLE_BG,
                                font=('Arial',11,'bold'), fg='#1b5e20', width=14, anchor='e')
        self.lbl_tg.pack(side='left', padx=(2,14))
        ttk.Button(trow, text="Recalcular", command=self._calc).pack(side='left', padx=8)

        erow = tk.Frame(tf, bg=STYLE_BG); erow.pack(fill='x', padx=10, pady=(0,6))
        tk.Label(erow, text="Valor por Extenso:", bg=STYLE_BG).pack(side='left')
        self.fv_extenso = tk.StringVar()
        ttk.Entry(erow, textvariable=self.fv_extenso, width=68).pack(side='left', padx=4)
        ttk.Button(erow, text="Auto", command=self._auto_extenso).pack(side='left')

        bf = tk.Frame(parent, bg=STYLE_BG); bf.pack(fill='x', padx=14, pady=12)
        ttk.Button(bf, text="  Salvar",            command=self._save).pack(side='left', padx=4)
        ttk.Button(bf, text="  Salvar + Excel",    command=self._save_and_gen).pack(side='left', padx=4)
        ttk.Button(bf, text="  Salvar + PDF",      command=self._save_and_gen_pdf).pack(side='left', padx=4)
        ttk.Button(bf, text="  Salvar + Tudo",     command=self._save_and_gen_all).pack(side='left', padx=4)
        ttk.Button(bf, text="  Limpar",            command=self._clear_form).pack(side='left', padx=4)
        ttk.Button(bf, text="  Excluir Orcamento", command=self._delete_from_form).pack(side='right', padx=4)

        self._refresh_client_combo()

    # ── secao pecas ──────────────────────────────────────────────────────────

    def _build_pecas_section(self, parent):
        pf = tk.LabelFrame(parent, text=" Pecas ", bg=STYLE_BG, font=('Arial',9,'bold'))
        pf.pack(fill='x', padx=14, pady=6)

        self._pecas_table = tk.Frame(pf, bg=STYLE_BG)
        self._pecas_table.pack(fill='x', padx=6, pady=(4,2))

        for i, (key, _, px) in enumerate(PECAS_COLS):
            self._pecas_table.columnconfigure(
                i, minsize=px, weight=1 if key == 'descricao' else 0)

        for i, (_, label, _) in enumerate(PECAS_COLS):
            cell = tk.Frame(self._pecas_table, bg=CLR_BLUE)
            cell.grid(row=0, column=i, sticky='ew', padx=1, pady=(0,2))
            tk.Label(cell, text=label, bg=CLR_BLUE, fg='white',
                     font=('Arial',8,'bold'), anchor='w').pack(padx=5, pady=3)

        self._pecas_rows     = []
        self._pecas_next_row = 1
        for _ in range(10): self._add_peca_row()

        bf = tk.Frame(pf, bg=STYLE_BG); bf.pack(padx=6, pady=4, anchor='w')
        ttk.Button(bf, text="+ Linha", command=self._add_peca_row).pack(side='left', padx=3)
        ttk.Button(bf, text="- Linha", command=self._rem_peca_row).pack(side='left')

    def _add_peca_row(self, frota='', cod='', desc='', un='', ncm='', qtd='', val=''):
        row = self._pecas_next_row
        self._pecas_next_row += 1
        vs = {'total': tk.StringVar(value='')}
        defaults = dict(frota=frota, codigo=cod, descricao=desc,
                        unidade=un, ncm=ncm, quantidade=qtd, valor=val)
        for i, (key, _, _) in enumerate(PECAS_COLS):
            if key == 'total':
                lbl = tk.Label(self._pecas_table, textvariable=vs['total'],
                               bg='#e8edf2', font=('Arial', 9), anchor='e',
                               relief='flat', padx=4)
                lbl.grid(row=row, column=i, sticky='ew', padx=1, pady=1)
            else:
                vs[key] = tk.StringVar(value=str(defaults[key]))
                if key == 'unidade':
                    w = ttk.Combobox(self._pecas_table, textvariable=vs[key],
                                     values=PECAS_UNIDADES, width=4)
                else:
                    w = ttk.Entry(self._pecas_table, textvariable=vs[key])
                w.grid(row=row, column=i, sticky='ew', padx=1, pady=1)
                if key in ('quantidade', 'valor'):
                    vs[key].trace_add('write', lambda *_, _vs=vs: self._update_peca_total(_vs))
                if key == 'valor':
                    w.bind('<FocusOut>', lambda e, sv=vs[key]: _fmt_brl_sv(sv))
                    w.bind('<FocusIn>',  lambda e, sv=vs[key]: _raw_brl_sv(sv))
                    if _brl_parse(defaults['valor']) != 0:
                        _fmt_brl_sv(vs[key])
        self._pecas_rows.append((row, vs))
        self._update_peca_total(vs)

    def _update_peca_total(self, vs):
        try:
            qtd = _brl_parse(vs['quantidade'].get())
            val = _brl_parse(vs['valor'].get())
            tot = qtd * val
            vs['total'].set(fmt_brl(tot) if tot else '')
        except Exception:
            vs['total'].set('')
        if hasattr(self, '_serv_rows'):
            self._calc()

    def _rem_peca_row(self):
        if len(self._pecas_rows) > 1:
            row, _ = self._pecas_rows.pop()
            for w in self._pecas_table.grid_slaves(row=row):
                w.destroy()
            self._pecas_next_row -= 1

    def _clear_pecas_rows(self):
        for row, _ in self._pecas_rows:
            for w in self._pecas_table.grid_slaves(row=row):
                w.destroy()
        self._pecas_rows.clear()
        self._pecas_next_row = 1

    # ── secao servicos ───────────────────────────────────────────────────────

    def _build_servicos_section(self, parent):
        sf = tk.LabelFrame(parent, text=" Servicos ", bg=STYLE_BG, font=('Arial',9,'bold'))
        sf.pack(fill='x', padx=14, pady=6)

        self._serv_table = tk.Frame(sf, bg=STYLE_BG)
        self._serv_table.pack(fill='x', padx=6, pady=(4,2))

        for i, (key, _, px) in enumerate(SERV_COLS):
            self._serv_table.columnconfigure(
                i, minsize=px, weight=1 if key == 'descricao' else 0)

        for i, (_, label, _) in enumerate(SERV_COLS):
            cell = tk.Frame(self._serv_table, bg=CLR_BLUE)
            cell.grid(row=0, column=i, sticky='ew', padx=1, pady=(0,2))
            tk.Label(cell, text=label, bg=CLR_BLUE, fg='white',
                     font=('Arial',8,'bold'), anchor='w').pack(padx=5, pady=3)

        self._serv_rows     = []
        self._serv_next_row = 1
        for _ in range(3): self._add_serv_row()

        bf = tk.Frame(sf, bg=STYLE_BG); bf.pack(padx=6, pady=4, anchor='w')
        ttk.Button(bf, text="+ Linha", command=self._add_serv_row).pack(side='left', padx=3)
        ttk.Button(bf, text="- Linha", command=self._rem_serv_row).pack(side='left')

    def _add_serv_row(self, desc='', un='SV', qtd='', val=''):
        row = self._serv_next_row
        self._serv_next_row += 1
        vs = {'total': tk.StringVar(value='')}
        defaults = dict(descricao=desc, unidade=un, quantidade=qtd, valor=val)
        for i, (key, _, _) in enumerate(SERV_COLS):
            if key == 'total':
                lbl = tk.Label(self._serv_table, textvariable=vs['total'],
                               bg='#e8edf2', font=('Arial', 9), anchor='e',
                               relief='flat', padx=4)
                lbl.grid(row=row, column=i, sticky='ew', padx=1, pady=1)
            else:
                vs[key] = tk.StringVar(value=str(defaults[key]))
                if key == 'unidade':
                    w = ttk.Combobox(self._serv_table, textvariable=vs[key],
                                     values=SERV_UNIDADES, width=4)
                else:
                    w = ttk.Entry(self._serv_table, textvariable=vs[key])
                w.grid(row=row, column=i, sticky='ew', padx=1, pady=1)
                if key in ('quantidade', 'valor'):
                    vs[key].trace_add('write', lambda *_, _vs=vs: self._update_serv_total(_vs))
                if key == 'valor':
                    w.bind('<FocusOut>', lambda e, sv=vs[key]: _fmt_brl_sv(sv))
                    w.bind('<FocusIn>',  lambda e, sv=vs[key]: _raw_brl_sv(sv))
                    if _brl_parse(defaults['valor']) != 0:
                        _fmt_brl_sv(vs[key])
        self._serv_rows.append((row, vs))
        self._update_serv_total(vs)

    def _update_serv_total(self, vs):
        try:
            qtd = _brl_parse(vs['quantidade'].get())
            val = _brl_parse(vs['valor'].get())
            tot = qtd * val
            vs['total'].set(fmt_brl(tot) if tot else '')
        except Exception:
            vs['total'].set('')
        if hasattr(self, 'lbl_tp'):
            self._calc()

    def _rem_serv_row(self):
        if len(self._serv_rows) > 1:
            row, _ = self._serv_rows.pop()
            for w in self._serv_table.grid_slaves(row=row):
                w.destroy()
            self._serv_next_row -= 1

    def _clear_serv_rows(self):
        for row, _ in self._serv_rows:
            for w in self._serv_table.grid_slaves(row=row):
                w.destroy()
        self._serv_rows.clear()
        self._serv_next_row = 1

    # ── calculos ─────────────────────────────────────────────────────────────

    def _parse(self, s):
        return _brl_parse(s)

    def _calc(self):
        tp = sum(self._parse(v['quantidade'].get()) * self._parse(v['valor'].get())
                 for _, v in self._pecas_rows)
        ts = sum(self._parse(v['quantidade'].get()) * self._parse(v['valor'].get())
                 for _, v in self._serv_rows)
        tg = tp + ts
        def fmt(v):
            s = f"{v:,.2f}"; return s.replace(',','X').replace('.', ',').replace('X','.')
        self.lbl_tp.config(text=fmt(tp))
        self.lbl_ts.config(text=fmt(ts))
        self.lbl_tg.config(text=fmt(tg))
        return tp, ts, tg

    def _auto_extenso(self):
        _, _, tg = self._calc()
        self.fv_extenso.set(f'({extenso(tg)})')

    def _suggest_numero(self, *_):
        if self._edit_id:
            return
        nome = self.fv_cliente.get().strip()
        if not nome:
            return
        with get_db() as c:
            cl = c.execute("SELECT id FROM clientes WHERE nome=?", (nome,)).fetchone()
        if cl:
            self.fv_num.set(str(next_numero(cl['id'])))

    def _open_calendar(self, target_sv=None):
        import calendar as _cal
        if target_sv is None:
            target_sv = self.fv_data

        MESES = ['Janeiro','Fevereiro','Marco','Abril','Maio','Junho',
                 'Julho','Agosto','Setembro','Outubro','Novembro','Dezembro']
        DIAS  = ['Seg','Ter','Qua','Qui','Sex','Sab','Dom']

        try:
            curr = datetime.strptime(target_sv.get().strip(), '%d/%m/%Y')
        except ValueError:
            curr = datetime.now()

        sel = {'y': curr.year, 'm': curr.month, 'd': curr.day}
        nav = {'y': curr.year, 'm': curr.month}

        dlg = tk.Toplevel(self)
        dlg.title("Selecionar Data")
        dlg.resizable(False, False)
        dlg.transient(self)
        dlg.grab_set()

        # ── cabeçalho azul com mês/ano e navegação ─────────────────────────
        hdr = tk.Frame(dlg, bg=CLR_NAVY, pady=4)
        hdr.pack(fill='x')
        tk.Button(hdr, text='◀', bg=CLR_NAVY, fg='white',
                  relief='flat', font=('Arial',10,'bold'), cursor='hand2',
                  activebackground=CLR_BLUE, activeforeground='white',
                  command=lambda: _nav(-1)).pack(side='left', padx=8)
        lbl_mes = tk.Label(hdr, text='', bg=CLR_NAVY, fg='white',
                           font=('Arial',10,'bold'), width=16)
        lbl_mes.pack(side='left', expand=True)
        tk.Button(hdr, text='▶', bg=CLR_NAVY, fg='white',
                  relief='flat', font=('Arial',10,'bold'), cursor='hand2',
                  activebackground=CLR_BLUE, activeforeground='white',
                  command=lambda: _nav(1)).pack(side='right', padx=8)

        # ── frame único com 7 colunas uniformes: cabeçalho + dias alinhados
        cal_f = tk.Frame(dlg, bg=STYLE_BG)
        cal_f.pack(padx=8, pady=(6, 8))
        for col in range(7):
            cal_f.columnconfigure(col, minsize=38, uniform='cal')

        # Nomes dos dias (row 0) — mesma grade das colunas
        for col, d in enumerate(DIAS):
            tk.Label(cal_f, text=d, bg=CLR_BLUE, fg='white',
                     font=('Arial', 8, 'bold'), anchor='center').grid(
                row=0, column=col, sticky='ew', padx=1, pady=(0, 2))

        # Dias do mês (rows 1+) — recarregados a cada navegação
        day_btns = []

        def _refresh():
            lbl_mes.config(text=f"{MESES[nav['m']-1]}  {nav['y']}")
            for b in day_btns:
                b.destroy()
            day_btns.clear()

            today = datetime.now().date()
            weeks = _cal.monthcalendar(nav['y'], nav['m'])
            for r, week in enumerate(weeks):
                for c, day in enumerate(week):
                    if day == 0:
                        lbl = tk.Label(cal_f, text='', bg=STYLE_BG)
                        lbl.grid(row=r + 1, column=c, sticky='ew', padx=1, pady=1)
                        day_btns.append(lbl)
                    else:
                        is_sel   = (day == sel['d'] and
                                    nav['m'] == sel['m'] and nav['y'] == sel['y'])
                        is_today = (datetime(nav['y'], nav['m'], day).date() == today)
                        bg  = CLR_BLUE if is_sel  else ('#e3f0ff' if is_today else 'white')
                        fg  = 'white'  if is_sel  else (CLR_BLUE  if is_today else CLR_NAVY)
                        fnt = ('Arial', 9, 'bold') if (is_sel or is_today) else ('Arial', 9)
                        btn = tk.Button(cal_f, text=str(day),
                                        bg=bg, fg=fg, relief='flat', font=fnt,
                                        cursor='hand2',
                                        activebackground=CLR_LBLUE,
                                        activeforeground='white',
                                        command=lambda d=day: _pick(d))
                        btn.grid(row=r + 1, column=c, sticky='ew', padx=1, pady=1)
                        day_btns.append(btn)

        def _nav(delta):
            m = nav['m'] + delta
            if m < 1:   m = 12; nav['y'] -= 1
            elif m > 12: m = 1; nav['y'] += 1
            nav['m'] = m
            _refresh()

        def _pick(day):
            sel['y'] = nav['y']; sel['m'] = nav['m']; sel['d'] = day
            target_sv.set(datetime(nav['y'], nav['m'], day).strftime('%d/%m/%Y'))
            dlg.destroy()

        _refresh()
        dlg.update_idletasks()
        dlg.geometry(f'+{self.winfo_x()+400}+{self.winfo_y()+200}')

    # ── salvar ────────────────────────────────────────────────────────────────

    def _collect_form(self):
        nome = self.fv_cliente.get().strip()
        data = self.fv_data.get().strip()
        if not nome: messagebox.showerror("Erro","Selecione um cliente."); return None
        if not data: messagebox.showerror("Erro","Informe a data.");       return None
        try:
            datetime.strptime(data, '%d/%m/%Y')
        except ValueError:
            messagebox.showerror("Erro","Data invalida. Use o formato DD/MM/YYYY."); return None

        with get_db() as c:
            cl = c.execute("SELECT id FROM clientes WHERE nome=?", (nome,)).fetchone()
        if not cl:
            messagebox.showerror("Erro",f"Cliente '{nome}' nao cadastrado."); return None

        tp, ts, tg = self._calc()

        pecas = []
        for _, v in self._pecas_rows:
            d = v['descricao'].get().strip()
            if not d: continue
            pecas.append((v['frota'].get().strip(), v['codigo'].get().strip(), d,
                          v['unidade'].get().strip(), v['ncm'].get().strip(),
                          self._parse(v['quantidade'].get()), self._parse(v['valor'].get())))

        servicos = []
        for _, v in self._serv_rows:
            d = v['descricao'].get().strip()
            if not d: continue
            servicos.append((d, v['unidade'].get().strip() or 'SV',
                             self._parse(v['quantidade'].get()), self._parse(v['valor'].get())))

        if not pecas and not servicos:
            messagebox.showerror("Erro","Adicione ao menos uma peca ou servico."); return None

        fields = {
            'cliente_id'    : cl['id'],
            'data'          : data,
            'os_numero'     : self.fv_os.get().strip(),
            'prazo_pagto'   : self.fv_pagto.get().strip(),
            'prazo_entrega' : self.fv_entrega.get().strip(),
            'frete'         : self.fv_frete.get().strip(),
            'garantia'      : self.fv_garantia.get().strip(),
            'observacao'    : self._txt_obs.get('1.0', 'end-1c').strip(),
            'total_pecas'   : tp,
            'total_servicos': ts,
            'total_geral'   : tg,
            'total_texto'   : self.fv_extenso.get().strip(),
            'status'        : self.fv_status.get(),
        }
        return fields, pecas, servicos

    def _do_save(self):
        result = self._collect_form()
        if result is None: return None
        fields, pecas, servicos = result
        cid = fields['cliente_id']

        def _parse_num(fallback):
            try:
                n = int(self.fv_num.get().strip())
                return n if n >= 1 else fallback
            except (ValueError, AttributeError):
                return fallback

        try:
          with get_db() as c:
            if self._edit_id:
                num = _parse_num(
                    c.execute("SELECT numero FROM orcamentos WHERE id=?",
                              (self._edit_id,)).fetchone()[0])
                c.execute("""UPDATE orcamentos SET numero=?,data=?,os_numero=?,prazo_pagto=?,
                             prazo_entrega=?,frete=?,garantia=?,total_pecas=?,total_servicos=?,
                             total_geral=?,total_texto=?,status=?,observacao=? WHERE id=?""",
                          (num,fields['data'],fields['os_numero'],fields['prazo_pagto'],
                           fields['prazo_entrega'],fields['frete'],fields['garantia'],
                           fields['total_pecas'],fields['total_servicos'],fields['total_geral'],
                           fields['total_texto'],fields['status'],fields['observacao'],
                           self._edit_id))
                c.execute("DELETE FROM orcamento_pecas    WHERE orcamento_id=?", (self._edit_id,))
                c.execute("DELETE FROM orcamento_servicos WHERE orcamento_id=?", (self._edit_id,))
                oid = self._edit_id
                msg = f"Orcamento N°{num} atualizado."
            else:
                num = _parse_num(next_numero(cid))
                cur = c.execute("""INSERT INTO orcamentos
                                   (cliente_id,numero,data,os_numero,prazo_pagto,prazo_entrega,
                                    frete,garantia,total_pecas,total_servicos,total_geral,
                                    total_texto,status,observacao)
                                   VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
                                (cid,num,fields['data'],fields['os_numero'],fields['prazo_pagto'],
                                 fields['prazo_entrega'],fields['frete'],fields['garantia'],
                                 fields['total_pecas'],fields['total_servicos'],fields['total_geral'],
                                 fields['total_texto'],fields['status'],fields['observacao']))
                oid = cur.lastrowid
                msg = f"Orcamento N°{num} criado."
            for p in pecas:
                c.execute("""INSERT INTO orcamento_pecas
                             (orcamento_id,frota,codigo,descricao,unidade,ncm,quantidade,valor_unitario)
                             VALUES (?,?,?,?,?,?,?,?)""", (oid,)+p)
            for s in servicos:
                c.execute("""INSERT INTO orcamento_servicos
                             (orcamento_id,descricao,unidade,quantidade,valor_unitario)
                             VALUES (?,?,?,?,?)""", (oid,)+s)
        except sqlite3.IntegrityError:
            messagebox.showerror("Numero duplicado",
                f"Ja existe um orcamento N°{self.fv_num.get().strip()} para este cliente.\n"
                "Altere o numero e tente novamente.")
            return None

        messagebox.showinfo("Salvo", msg)
        self._clear_form(ask=False)
        self._refresh_list()
        backup_db()  # backup silencioso apos salvar
        return oid

    def _save(self):
        self._do_save()

    def _save_and_gen(self):
        oid = self._do_save()
        if oid is None: return
        path = gerar_excel(oid)
        if path:
            self._refresh_list()
            if messagebox.askyesno("Excel criado", f"Salvo em:\n{path}\n\nAbrir?"):
                os.startfile(path)

    def _save_and_gen_pdf(self):
        oid = self._do_save()
        if oid is None: return
        path = gerar_pdf(oid)
        if path:
            if messagebox.askyesno("PDF criado", f"Salvo em:\n{path}\n\nAbrir?"):
                os.startfile(path)

    def _save_and_gen_all(self):
        oid = self._do_save()
        if oid is None: return
        xp  = gerar_excel(oid)
        pp  = gerar_pdf(oid)
        self._refresh_list()
        msg = "Arquivos gerados:\n"
        if xp: msg += f"Excel: {xp}\n"
        if pp: msg += f"PDF:   {pp}\n"
        if messagebox.askyesno("Gerado", msg + "\nAbrir Excel?"):
            if xp: os.startfile(xp)

    def _delete_from_form(self):
        if not self._edit_id:
            messagebox.showinfo("Aviso", "Abra um orcamento existente para excluir."); return
        with get_db() as c:
            r = c.execute(
                "SELECT o.numero, cl.nome FROM orcamentos o JOIN clientes cl ON cl.id=o.cliente_id WHERE o.id=?",
                (self._edit_id,)).fetchone()
        if not r: return
        if not messagebox.askyesno("Confirmar exclusao",
                f"Excluir orcamento N°{r[0]} - {r[1]}?\nEssa acao nao pode ser desfeita."): return
        with get_db() as c:
            c.execute("DELETE FROM pagamentos         WHERE orcamento_id=?", (self._edit_id,))
            c.execute("DELETE FROM orcamento_pecas    WHERE orcamento_id=?", (self._edit_id,))
            c.execute("DELETE FROM orcamento_servicos WHERE orcamento_id=?", (self._edit_id,))
            c.execute("DELETE FROM orcamentos         WHERE id=?",           (self._edit_id,))
        self._clear_form(ask=False)
        self._refresh_list()
        self.nb.select(0)

    # ── load form (editar) ────────────────────────────────────────────────────

    def _load_form(self, oid):
        with get_db() as c:
            orc  = c.execute("""SELECT o.*,cl.nome FROM orcamentos o
                                JOIN clientes cl ON cl.id=o.cliente_id
                                WHERE o.id=?""", (oid,)).fetchone()
            pecs = c.execute("SELECT * FROM orcamento_pecas    WHERE orcamento_id=?", (oid,)).fetchall()
            sevs = c.execute("SELECT * FROM orcamento_servicos WHERE orcamento_id=?", (oid,)).fetchall()

        # Define edit_id ANTES de setar fv_cliente para que o trace _suggest_numero
        # detecte que estamos em modo de edicao e nao sobrescreva o numero.
        self._edit_id = oid

        # Reset dos campos sem chamar _clear_form (que recriaria as linhas desnecessariamente
        # para logo em seguida destrui-las de novo — esse duplo-rebuild apagava as pecas).
        self.fv_cliente.set(orc['nome'])
        self.fv_data.set(orc['data'])
        self.fv_os.set(orc['os_numero'] or '')
        self.fv_num.set(str(orc['numero']))
        self.fv_status.set(orc['status'])
        self.fv_pagto.set(orc['prazo_pagto'])
        self.fv_entrega.set(orc['prazo_entrega'])
        self.fv_frete.set(orc['frete'])
        self.fv_garantia.set(orc['garantia'] or '90 DIAS')
        self.fv_extenso.set(orc['total_texto'] or '')
        self._txt_obs.delete('1.0', 'end')
        obs = orc['observacao'] if orc['observacao'] else ''
        if obs:
            self._txt_obs.insert('1.0', obs)

        # Reconstroi pecas uma unica vez (sem duplo-clear)
        self._clear_pecas_rows()
        for p in pecs:
            self._add_peca_row(p['frota'] or '', p['codigo'] or '', p['descricao'],
                               p['unidade'] or '', p['ncm'] or '',
                               p['quantidade'], p['valor_unitario'])
        while len(self._pecas_rows) < 10: self._add_peca_row()

        # Reconstroi servicos uma unica vez (sem duplo-clear)
        self._clear_serv_rows()
        for s in sevs:
            self._add_serv_row(s['descricao'], s['unidade'] or 'SV',
                               s['quantidade'], s['valor_unitario'])
        while len(self._serv_rows) < 3: self._add_serv_row()

        self._calc()
        # Volta o canvas ao topo para que peças (inicio do form) fiquem visíveis.
        # Sem isso, se o usuário tinha rolado o form para baixo antes, ao reabrir
        # para editar as peças sumiam acima da área visível enquanto serviços ficavam.
        self._form_canvas.yview_moveto(0)

    def _clear_form(self, ask=True):
        if ask and self._edit_id and \
           not messagebox.askyesno("Limpar","Descartar alteracoes?"): return

        self._edit_id = None
        self.fv_cliente.set(''); self.fv_data.set(datetime.now().strftime('%d/%m/%Y'))
        self.fv_os.set('');      self.fv_num.set('');      self.fv_status.set('Pendente')
        self.fv_pagto.set('30 DIAS'); self.fv_entrega.set('10 DIAS')
        self.fv_frete.set('SEM FRETE'); self.fv_garantia.set('90 DIAS'); self.fv_extenso.set('')
        self._txt_obs.delete('1.0', 'end')

        self._clear_pecas_rows()
        for _ in range(10): self._add_peca_row()

        self._clear_serv_rows()
        for _ in range(3): self._add_serv_row()

        self._calc()
        # Reset do scroll para que "Novo Orçamento" sempre comece do topo
        if hasattr(self, '_form_canvas'):
            self._form_canvas.yview_moveto(0)

    # ─────────────────────────────────────────────────────────────────────────
    # TAB 3 — clientes
    # ─────────────────────────────────────────────────────────────────────────

    def _build_clients_tab(self):
        t = self._tab_clients
        self._cl_edit_id = None

        cf = tk.LabelFrame(t, text=" Cadastrar / Editar Cliente ", bg=STYLE_BG, font=('Arial',9,'bold'))
        cf.pack(fill='x', padx=10, pady=10)

        # indicador de edicao
        self._cl_edit_lbl = tk.Label(cf, text="", bg=STYLE_BG, fg='#b7770d',
                                     font=('Arial',8,'italic'))
        self._cl_edit_lbl.pack(anchor='w', padx=10)

        def crow():
            f = tk.Frame(cf, bg=STYLE_BG); f.pack(fill='x', padx=10, pady=4); return f

        r1 = crow()
        tk.Label(r1, text="Nome: *", bg=STYLE_BG, width=12, anchor='w').pack(side='left')
        self.cl_nome = tk.StringVar()
        ttk.Entry(r1, textvariable=self.cl_nome, width=42).pack(side='left', padx=4)
        tk.Label(r1, text="Contato:", bg=STYLE_BG).pack(side='left', padx=(10,2))
        self.cl_contato = tk.StringVar()
        ttk.Entry(r1, textvariable=self.cl_contato, width=30).pack(side='left', padx=4)

        r2 = crow()
        tk.Label(r2, text="Telefone:", bg=STYLE_BG, width=12, anchor='w').pack(side='left')
        self.cl_tel = tk.StringVar()
        ttk.Entry(r2, textvariable=self.cl_tel, width=16).pack(side='left', padx=4)
        tk.Label(r2, text="Email:", bg=STYLE_BG).pack(side='left', padx=(10,2))
        self.cl_email = tk.StringVar()
        ttk.Entry(r2, textvariable=self.cl_email, width=38).pack(side='left', padx=4)

        r3 = crow()
        tk.Label(r3, text="CNPJ:", bg=STYLE_BG, width=12, anchor='w').pack(side='left')
        self.cl_cnpj = tk.StringVar()
        ttk.Entry(r3, textvariable=self.cl_cnpj, width=22).pack(side='left', padx=4)
        tk.Label(r3, text="CPF:", bg=STYLE_BG).pack(side='left', padx=(10,2))
        self.cl_cpf = tk.StringVar()
        ttk.Entry(r3, textvariable=self.cl_cpf, width=18).pack(side='left', padx=4)

        r4 = crow()
        tk.Label(r4, text="Endereco:", bg=STYLE_BG, width=12, anchor='w').pack(side='left')
        self.cl_end = tk.StringVar()
        ttk.Entry(r4, textvariable=self.cl_end, width=72).pack(side='left', padx=4)

        rbf = crow()
        self._cl_save_btn = ttk.Button(rbf, text="Salvar Cliente", command=self._save_client)
        self._cl_save_btn.pack(side='left', padx=4)
        ttk.Button(rbf, text="Limpar / Cancelar", command=self._clear_client).pack(side='left')

        # lista
        cols = ('id','nome','cnpj','cpf','telefone','email','qtd')
        self._tree_cl = ttk.Treeview(t, columns=cols, show='headings')
        for cid,txt,w in [('id','ID',40),('nome','Nome',190),('cnpj','CNPJ',130),
                           ('cpf','CPF',110),('telefone','Telefone',100),
                           ('email','Email',180),('qtd','Orcamentos',80)]:
            self._tree_cl.heading(cid, text=txt)
            self._tree_cl.column(cid, width=w, anchor='center' if cid in ('id','qtd') else 'w')

        vsb2 = ttk.Scrollbar(t, orient='vertical', command=self._tree_cl.yview)
        self._tree_cl.configure(yscrollcommand=vsb2.set)
        self._tree_cl.pack(side='left', fill='both', expand=True, padx=(10,0), pady=6)
        vsb2.pack(side='left', fill='y', pady=6)

        bf2 = tk.Frame(t, bg=STYLE_BG)
        bf2.pack(fill='x', padx=10, pady=4)
        ttk.Button(bf2, text="Editar Cliente",  command=self._edit_client).pack(side='left', padx=4)
        ttk.Button(bf2, text="Excluir Cliente", command=self._delete_client).pack(side='left', padx=4)

        self._tree_cl.bind('<Double-1>', lambda e: self._edit_client())

        self._refresh_clients_list()

    def _save_client(self):
        nome = self.cl_nome.get().strip()
        if not nome: messagebox.showerror("Erro","Nome obrigatorio."); return
        try:
            with get_db() as c:
                if self._cl_edit_id:
                    c.execute("""UPDATE clientes SET nome=?,contato=?,telefone=?,endereco=?,
                                 cnpj=?,cpf=?,email=? WHERE id=?""",
                              (nome, self.cl_contato.get().strip(),
                               self.cl_tel.get().strip(), self.cl_end.get().strip(),
                               self.cl_cnpj.get().strip(), self.cl_cpf.get().strip(),
                               self.cl_email.get().strip(), self._cl_edit_id))
                    messagebox.showinfo("Salvo", f"Cliente '{nome}' atualizado.")
                else:
                    c.execute("""INSERT INTO clientes (nome,contato,telefone,endereco,cnpj,cpf,email)
                                 VALUES (?,?,?,?,?,?,?)""",
                              (nome, self.cl_contato.get().strip(),
                               self.cl_tel.get().strip(), self.cl_end.get().strip(),
                               self.cl_cnpj.get().strip(), self.cl_cpf.get().strip(),
                               self.cl_email.get().strip()))
                    messagebox.showinfo("Salvo", f"Cliente '{nome}' cadastrado.")
            self._clear_client()
            self._refresh_clients_list()
            self._refresh_client_combo()
        except sqlite3.IntegrityError:
            messagebox.showerror("Erro", f"Cliente '{nome}' ja existe.")

    def _edit_client(self):
        sel = self._tree_cl.selection()
        if not sel: messagebox.showwarning("Aviso","Selecione um cliente."); return
        vals = self._tree_cl.item(sel[0])['values']
        self._cl_edit_id = vals[0]
        with get_db() as c:
            r = c.execute("SELECT * FROM clientes WHERE id=?", (self._cl_edit_id,)).fetchone()
        self.cl_nome.set(r['nome']     or '')
        self.cl_contato.set(r['contato']  or '')
        self.cl_tel.set(r['telefone']  or '')
        self.cl_email.set(r['email']    or '')
        self.cl_cnpj.set(r['cnpj']     or '')
        self.cl_cpf.set(r['cpf']      or '')
        self.cl_end.set(r['endereco']  or '')
        self._cl_edit_lbl.config(text=f"Editando: {r['nome']}")
        self._cl_save_btn.config(text="Atualizar Cliente")

    def _clear_client(self):
        self._cl_edit_id = None
        self.cl_nome.set('');  self.cl_contato.set('')
        self.cl_tel.set('');   self.cl_email.set('')
        self.cl_cnpj.set('');  self.cl_cpf.set('');   self.cl_end.set('')
        self._cl_edit_lbl.config(text="")
        self._cl_save_btn.config(text="Salvar Cliente")

    def _delete_client(self):
        sel = self._tree_cl.selection()
        if not sel: messagebox.showwarning("Aviso","Selecione um cliente."); return
        vals = self._tree_cl.item(sel[0])['values']
        cid, nome = vals[0], vals[1]
        if not messagebox.askyesno("Confirmar",
                f"Excluir '{nome}'?\nTodos os seus orcamentos tambem serao excluidos."): return
        with get_db() as c:
            ids = [r[0] for r in c.execute(
                "SELECT id FROM orcamentos WHERE cliente_id=?", (cid,)).fetchall()]
            for bid in ids:
                c.execute("DELETE FROM pagamentos         WHERE orcamento_id=?", (bid,))
                c.execute("DELETE FROM orcamento_pecas    WHERE orcamento_id=?", (bid,))
                c.execute("DELETE FROM orcamento_servicos WHERE orcamento_id=?", (bid,))
            c.execute("DELETE FROM orcamentos WHERE cliente_id=?", (cid,))
            c.execute("DELETE FROM clientes   WHERE id=?",         (cid,))
        self._refresh_clients_list()
        self._refresh_list()
        self._refresh_client_combo()

    def _refresh_clients_list(self):
        for i in self._tree_cl.get_children(): self._tree_cl.delete(i)
        with get_db() as c:
            rows = c.execute("""SELECT c.id,c.nome,c.cnpj,c.cpf,c.telefone,c.email,COUNT(o.id)
                                FROM clientes c LEFT JOIN orcamentos o ON o.cliente_id=c.id
                                GROUP BY c.id ORDER BY c.nome""").fetchall()
        for r in rows:
            self._tree_cl.insert('','end', values=(
                r[0], r[1], r[2] or '-', r[3] or '-', r[4] or '-', r[5] or '-', r[6]))

    def _refresh_client_combo(self):
        with get_db() as c:
            names = [r[0] for r in c.execute("SELECT nome FROM clientes ORDER BY nome").fetchall()]
        self._cb_cliente['values'] = names
        if hasattr(self, '_cb_search_cliente'):
            self._cb_search_cliente['values'] = [''] + names

    def _dlg_add_client(self):
        dlg = tk.Toplevel(self)
        dlg.title("Novo Cliente")
        dlg.geometry("560x300")
        dlg.resizable(False, False)
        dlg.transient(self); dlg.grab_set()

        PAD = {'padx': (10, 4), 'pady': 7, 'sticky': 'w'}

        tk.Label(dlg, text="Nome: *").grid(row=0, column=0, **PAD)
        nv = tk.StringVar()
        ttk.Entry(dlg, textvariable=nv, width=48).grid(
            row=0, column=1, columnspan=3, padx=(4,10), pady=7, sticky='w')

        tk.Label(dlg, text="Contato:").grid(row=1, column=0, **PAD)
        contv = tk.StringVar()
        ttk.Entry(dlg, textvariable=contv, width=48).grid(
            row=1, column=1, columnspan=3, padx=(4,10), pady=7, sticky='w')

        tk.Label(dlg, text="Telefone:").grid(row=2, column=0, **PAD)
        tv = tk.StringVar()
        ttk.Entry(dlg, textvariable=tv, width=18).grid(
            row=2, column=1, padx=(4,8), pady=7, sticky='w')
        tk.Label(dlg, text="Email:").grid(row=2, column=2, padx=(8,4), pady=7, sticky='w')
        ev = tk.StringVar()
        ttk.Entry(dlg, textvariable=ev, width=26).grid(
            row=2, column=3, padx=(4,10), pady=7, sticky='w')

        tk.Label(dlg, text="CNPJ:").grid(row=3, column=0, **PAD)
        cnpjv = tk.StringVar()
        ttk.Entry(dlg, textvariable=cnpjv, width=22).grid(
            row=3, column=1, padx=(4,8), pady=7, sticky='w')
        tk.Label(dlg, text="CPF:").grid(row=3, column=2, padx=(8,4), pady=7, sticky='w')
        cpfv = tk.StringVar()
        ttk.Entry(dlg, textvariable=cpfv, width=18).grid(
            row=3, column=3, padx=(4,10), pady=7, sticky='w')

        tk.Label(dlg, text="Endereco:").grid(row=4, column=0, **PAD)
        endv = tk.StringVar()
        ttk.Entry(dlg, textvariable=endv, width=48).grid(
            row=4, column=1, columnspan=3, padx=(4,10), pady=7, sticky='w')

        def _save():
            nome = nv.get().strip()
            if not nome:
                messagebox.showerror("Erro", "Nome obrigatorio.", parent=dlg); return
            try:
                with get_db() as c:
                    c.execute("""INSERT INTO clientes
                                 (nome,contato,telefone,email,cnpj,cpf,endereco)
                                 VALUES (?,?,?,?,?,?,?)""",
                              (nome, contv.get().strip(), tv.get().strip(),
                               ev.get().strip(), cnpjv.get().strip(),
                               cpfv.get().strip(), endv.get().strip()))
                self._refresh_client_combo()
                self._refresh_clients_list()
                self.fv_cliente.set(nome)
                dlg.destroy()
            except sqlite3.IntegrityError:
                messagebox.showerror("Erro", f"Cliente '{nome}' ja existe.", parent=dlg)

        ttk.Button(dlg, text="Cancelar", command=dlg.destroy).grid(
            row=5, column=2, pady=12, padx=4, sticky='e')
        ttk.Button(dlg, text="Salvar Cliente", command=_save).grid(
            row=5, column=3, pady=12, padx=(4,10), sticky='e')

    # ─────────────────────────────────────────────────────────────────────────
    # TAB 4 — painel financeiro
    # ─────────────────────────────────────────────────────────────────────────

    def _build_dash_tab(self):
        t = self._tab_dash

        # ── Cabeçalho ────────────────────────────────────────────────────────
        hf = tk.Frame(t, bg=CLR_NAVY, height=40)
        hf.pack(fill='x')
        hf.pack_propagate(False)
        tk.Label(hf, text="Painel Financeiro", bg=CLR_NAVY, fg='white',
                 font=('Arial',12,'bold')).pack(side='left', padx=15, pady=8)
        ttk.Button(hf, text="↻ Atualizar", command=self._refresh_dash).pack(side='right', padx=10, pady=6)
        ttk.Button(hf, text="💾 Backup", command=self._backup_manual).pack(side='right', padx=(10,0), pady=6)

        # ── Filtros ───────────────────────────────────────────────────────────
        ff = tk.LabelFrame(t, text=" Filtros ", bg=STYLE_BG, font=('Arial',9,'bold'))
        ff.pack(fill='x', padx=15, pady=(8,4))
        rf = tk.Frame(ff, bg=STYLE_BG)
        rf.pack(fill='x', padx=8, pady=6)

        _auto = lambda e=None: self._refresh_dash()

        tk.Label(rf, text="Cliente:", bg=STYLE_BG, font=('Arial',8)).grid(row=0, column=0, padx=(0,3), sticky='w')
        self.dv_cliente = tk.StringVar(value='Todos')
        self._dash_cl_cb = ttk.Combobox(rf, textvariable=self.dv_cliente, width=22, state='readonly')
        self._dash_cl_cb['values'] = ['Todos']
        self._dash_cl_cb.grid(row=0, column=1, padx=(0,12), sticky='w')
        self._dash_cl_cb.bind('<<ComboboxSelected>>', _auto)

        tk.Label(rf, text="Status:", bg=STYLE_BG, font=('Arial',8)).grid(row=0, column=2, padx=(0,3), sticky='w')
        self.dv_dstatus = tk.StringVar(value='Todos')
        _cb_status = ttk.Combobox(rf, textvariable=self.dv_dstatus, width=13,
                     values=['Todos','A Receber','Pendente','Recebido'],
                     state='readonly')
        _cb_status.grid(row=0, column=3, padx=(0,12), sticky='w')
        _cb_status.bind('<<ComboboxSelected>>', _auto)

        tk.Label(rf, text="De:", bg=STYLE_BG, font=('Arial',8)).grid(row=0, column=4, padx=(0,3), sticky='w')
        self.dv_de = tk.StringVar()
        _ent_de = ttk.Entry(rf, textvariable=self.dv_de, width=10)
        _ent_de.grid(row=0, column=5, padx=(0,6), sticky='w')
        _ent_de.bind('<Return>',   _auto)
        _ent_de.bind('<FocusOut>', _auto)

        tk.Label(rf, text="Ate:", bg=STYLE_BG, font=('Arial',8)).grid(row=0, column=6, padx=(0,3), sticky='w')
        self.dv_ate = tk.StringVar()
        _ent_ate = ttk.Entry(rf, textvariable=self.dv_ate, width=10)
        _ent_ate.grid(row=0, column=7, padx=(0,12), sticky='w')
        _ent_ate.bind('<Return>',   _auto)
        _ent_ate.bind('<FocusOut>', _auto)

        tk.Label(rf, text="Vence em:", bg=STYLE_BG, font=('Arial',8)).grid(row=0, column=8, padx=(0,3), sticky='w')
        self.dv_vence = tk.StringVar(value='Todos')
        _cb_vence = ttk.Combobox(rf, textvariable=self.dv_vence, width=13,
                     values=['Todos','Vencidos','Hoje','7 dias','30 dias'],
                     state='readonly')
        _cb_vence.grid(row=0, column=9, padx=(0,12), sticky='w')
        _cb_vence.bind('<<ComboboxSelected>>', _auto)

        ttk.Button(rf, text="Filtrar",  command=self._refresh_dash).grid(row=0, column=10, padx=(0,4))
        ttk.Button(rf, text="Limpar",   command=self._dash_limpar_filtros).grid(row=0, column=11)

        # ── Cards ─────────────────────────────────────────────────────────────
        cards_f = tk.Frame(t, bg=STYLE_BG)
        cards_f.pack(fill='x', padx=15, pady=(4,6))

        def make_card(parent, title, bg, fg='#333'):
            f = tk.Frame(parent, bg=bg, relief='groove', bd=1)
            f.pack(side='left', fill='both', expand=True, padx=5, pady=4)
            tk.Label(f, text=title, bg=bg, fg='#666', font=('Arial',8,'bold')).pack(pady=(8,2))
            vl = tk.Label(f, text="-", bg=bg, fg=fg, font=('Arial',13,'bold'))
            vl.pack()
            cl = tk.Label(f, text="", bg=bg, fg='#888', font=('Arial',8))
            cl.pack(pady=(0,8))
            return vl, cl

        self._dash_ar_val, self._dash_ar_cnt = make_card(cards_f, "A RECEBER",  '#fff3e0', '#e65100')
        self._dash_pd_val, self._dash_pd_cnt = make_card(cards_f, "PENDENTE",   '#fff8e1', '#f57c00')
        self._dash_rc_val, self._dash_rc_cnt = make_card(cards_f, "RECEBIDO",   '#e8f5e9', '#2e7d32')
        self._dash_tt_val, self._dash_tt_cnt = make_card(cards_f, "TOTAL GERAL",'#e3f2fd', '#1565c0')

        # ── Resumo ────────────────────────────────────────────────────────────
        month_f = tk.LabelFrame(t, text=" Resumo ", bg=STYLE_BG, font=('Arial',9,'bold'))
        month_f.pack(fill='x', padx=15, pady=(0,4))
        self._dash_month_lbl = tk.Label(month_f, text="-", bg=STYLE_BG, font=('Arial',9))
        self._dash_month_lbl.pack(padx=10, pady=5, anchor='w')

        # ── Lista de orçamentos ───────────────────────────────────────────────
        ar_f = tk.LabelFrame(t, text=" Orcamentos (duplo clique = editar | clique direito = acoes) ",
                             bg=STYLE_BG, font=('Arial',9,'bold'))
        ar_f.pack(fill='both', expand=True, padx=15, pady=(0,6))

        ar_cols = ('id','num','cliente','data','vencimento','status','total')
        self._dash_tree = ttk.Treeview(ar_f, columns=ar_cols, show='headings', height=8)
        for cid, txt, w, anc in [
            ('id','ID',38,'center'), ('num','No',48,'center'),
            ('cliente','Cliente',210,'w'), ('data','Data',82,'center'),
            ('vencimento','Vencimento',158,'center'), ('status','Status',88,'center'),
            ('total','Total',105,'e'),
        ]:
            self._dash_tree.heading(cid, text=txt,
                                    command=lambda c=cid: self._dash_sort(c))
            self._dash_tree.column(cid, width=w, anchor=anc)

        # Tags de cor
        self._dash_tree.tag_configure('vencido',    background='#ffcdd2', foreground='#b71c1c')
        self._dash_tree.tag_configure('vence_hoje', background='#ffe0b2', foreground='#e65100')
        self._dash_tree.tag_configure('vence_breve',background='#fff9c4', foreground='#f57f17')
        self._dash_tree.tag_configure('recebido',   background='#e8f5e9', foreground='#2e7d32')
        self._dash_tree.tag_configure('normal',     background='white',   foreground='#333')

        ar_vsb = ttk.Scrollbar(ar_f, orient='vertical', command=self._dash_tree.yview)
        self._dash_tree.configure(yscrollcommand=ar_vsb.set)
        self._dash_tree.pack(side='left', fill='both', expand=True, padx=(6,0), pady=6)
        ar_vsb.pack(side='left', fill='y', pady=6)
        self._dash_tree.bind('<Double-1>', self._dash_edit)
        self._dash_tree.bind('<Button-3>', self._dash_context_menu)

        # Legenda de cores
        leg_f = tk.Frame(t, bg=STYLE_BG)
        leg_f.pack(fill='x', padx=15, pady=(0,6))
        for cor, txt in [('#ffcdd2','Vencido'), ('#ffe0b2','Vence hoje'),
                         ('#fff9c4','Vence em 7 dias'), ('#e8f5e9','Recebido')]:
            tk.Label(leg_f, text=f'  {txt}  ', bg=cor, font=('Arial',7),
                     relief='groove', bd=1).pack(side='left', padx=3)

        # Menu de contexto
        self._dash_ctx = tk.Menu(self._dash_tree, tearoff=0)
        self._dash_ctx.add_command(label="  Editar orcamento",        command=lambda: self._dash_edit(None))
        self._dash_ctx.add_separator()
        self._dash_ctx.add_command(label="  Marcar Recebido",          command=lambda: self._dash_set_status('Recebido'))
        self._dash_ctx.add_command(label="  Marcar A Receber",         command=lambda: self._dash_set_status('A Receber'))
        self._dash_ctx.add_command(label="  Marcar Pendente",          command=lambda: self._dash_set_status('Pendente'))

        self._dash_sort_col = None
        self._dash_sort_rev = False

    def _dash_edit(self, event):
        sel = self._dash_tree.selection()
        if not sel: return
        oid = self._dash_tree.item(sel[0])['values'][0]
        self._load_form(oid)
        self.nb.select(1)

    def _dash_context_menu(self, event):
        row = self._dash_tree.identify_row(event.y)
        if row:
            self._dash_tree.selection_set(row)
            self._dash_ctx.post(event.x_root, event.y_root)

    def _dash_set_status(self, status):
        sel = self._dash_tree.selection()
        if not sel: return
        oid = self._dash_tree.item(sel[0])['values'][0]
        with get_db() as c:
            c.execute("UPDATE orcamentos SET status=? WHERE id=?", (status, oid))
        self._refresh_list()
        self._refresh_dash()

    def _backup_manual(self):
        from tkinter import filedialog
        path = backup_db()
        if path:
            dest = filedialog.askdirectory(
                title="Copiar backup para...", initialdir=str(BACKUP_DIR))
            if dest:
                import shutil
                shutil.copy2(path, os.path.join(dest, os.path.basename(path)))
                messagebox.showinfo("Backup", f"Backup salvo em:\n{dest}")
            else:
                messagebox.showinfo("Backup", f"Backup automatico salvo em:\n{path}")
        else:
            messagebox.showerror("Backup", "Erro ao gerar backup.")

    def _dash_limpar_filtros(self):
        self.dv_cliente.set('Todos')
        self.dv_dstatus.set('Todos')
        self.dv_de.set('')
        self.dv_ate.set('')
        self.dv_vence.set('Todos')
        self._refresh_dash()

    def _dash_sort(self, col):
        if self._dash_sort_col == col:
            self._dash_sort_rev = not self._dash_sort_rev
        else:
            self._dash_sort_col = col
            self._dash_sort_rev = False
        rows = [(self._dash_tree.set(k, col), k) for k in self._dash_tree.get_children('')]
        rows.sort(reverse=self._dash_sort_rev,
                  key=lambda x: x[0].replace('R$ ','').replace('.','').replace(',','.') if x[0].startswith('R$') else x[0])
        for idx, (_, k) in enumerate(rows):
            self._dash_tree.move(k, '', idx)

    @staticmethod
    def _calc_venc(data_str, prazo_str):
        try:
            dt = datetime.strptime(data_str, '%d/%m/%Y')
            m = re.search(r'\d+', str(prazo_str or '30'))
            days = int(m.group()) if m else 0   # 'A VISTA' e similares sem numero = 0 dias
            return dt + timedelta(days=days)
        except:
            return None

    def _refresh_dash(self):
        cl_f  = self.dv_cliente.get().strip()
        st_f  = self.dv_dstatus.get().strip()
        de_s  = self.dv_de.get().strip()
        ate_s = self.dv_ate.get().strip()
        vc_f  = self.dv_vence.get().strip()

        month = datetime.now().strftime('%m/%Y')
        today = datetime.now().date()

        with get_db() as c:
            # Resumo do mes atual — sempre global (contexto fixo)
            md = c.execute(
                "SELECT COUNT(*), SUM(total_geral) FROM orcamentos WHERE data LIKE ?",
                (f'%/{month}',)
            ).fetchone()

            # Busca base com filtros SQL (cliente e status)
            sql = """SELECT o.id, o.numero, c.nome, o.data, o.prazo_pagto,
                            o.status, o.total_geral,
                            COALESCE(o.valor_recebido, 0) as valor_recebido
                     FROM orcamentos o JOIN clientes c ON c.id=o.cliente_id
                     WHERE 1=1"""
            params = []
            if cl_f and cl_f != 'Todos':
                sql += " AND c.nome=?"; params.append(cl_f)
            if st_f and st_f != 'Todos':
                sql += " AND o.status=?"; params.append(st_f)
            sql += " ORDER BY o.id DESC"
            rows = list(c.execute(sql, params).fetchall())

            clientes = [r['nome'] for r in
                        c.execute("SELECT nome FROM clientes ORDER BY nome").fetchall()]

        # Atualiza combobox de clientes
        self._dash_cl_cb['values'] = ['Todos'] + clientes

        # Filtro por data (lado Python)
        def _pd(s):
            try: return datetime.strptime(s, '%d/%m/%Y')
            except: return None

        de_dt  = _pd(de_s)  if de_s  else None
        ate_dt = _pd(ate_s) if ate_s else None
        if de_dt or ate_dt:
            filtered = []
            for r in rows:
                rd = _pd(r['data'])
                if rd:
                    if de_dt  and rd < de_dt:  continue
                    if ate_dt and rd > ate_dt: continue
                filtered.append(r)
            rows = filtered

        # Filtro por vencimento (lado Python)
        if vc_f and vc_f != 'Todos':
            vf2 = []
            for r in rows:
                if r['status'] == 'Recebido':
                    continue
                vd = self._calc_venc(r['data'], r['prazo_pagto'])
                if not vd: continue
                delta = (vd.date() - today).days
                if   vc_f == 'Vencidos' and delta < 0:         vf2.append(r)
                elif vc_f == 'Hoje'     and delta == 0:         vf2.append(r)
                elif vc_f == '7 dias'   and 0 <= delta <= 7:   vf2.append(r)
                elif vc_f == '30 dias'  and 0 <= delta <= 30:  vf2.append(r)
            rows = vf2

        # Cards calculados dos rows ja filtrados
        # "Recebido" = soma de TODO valor_recebido (parcial + quitado)
        # "A Receber"/"Pendente" = soma dos saldos (total - recebido) pelo status
        recebido_sum = 0.0
        ar_cnt, ar_sum = 0, 0.0
        pd_cnt, pd_sum = 0, 0.0
        rc_cnt = 0
        grand_cnt, grand_tot = 0, 0.0
        for r in rows:
            st  = r['status']
            tot = float(r['total_geral'] or 0)
            vr  = float(r['valor_recebido'] if 'valor_recebido' in r.keys() else 0)
            saldo = max(0.0, tot - vr)
            recebido_sum += vr          # sempre soma o que foi recebido
            if st == 'A Receber':
                ar_cnt  += 1
                ar_sum  += saldo
            elif st == 'Pendente':
                pd_cnt  += 1
                pd_sum  += saldo
            elif st == 'Recebido':
                rc_cnt  += 1
            grand_cnt += 1
            grand_tot += tot

        def sc(vl, cl, cnt, tot):
            vl.config(text=fmt_brl(tot))
            cl.config(text=f"{cnt} orcamento{'s' if cnt!=1 else ''}")

        sc(self._dash_ar_val, self._dash_ar_cnt, ar_cnt, ar_sum)
        sc(self._dash_pd_val, self._dash_pd_cnt, pd_cnt, pd_sum)
        sc(self._dash_rc_val, self._dash_rc_cnt, rc_cnt, recebido_sum)
        sc(self._dash_tt_val, self._dash_tt_cnt, grand_cnt, grand_tot)

        # Linha de resumo
        mc, mt = (md[0] or 0), float(md[1] or 0)
        has_filter = ((cl_f and cl_f != 'Todos') or (st_f and st_f != 'Todos') or
                      de_dt or ate_dt or (vc_f and vc_f != 'Todos'))
        if has_filter:
            self._dash_month_lbl.config(
                text=f"Filtrado: {grand_cnt} orcamento{'s' if grand_cnt!=1 else ''}  |  "
                     f"Total: {fmt_brl(grand_tot)}  |  "
                     f"Recebido: {fmt_brl(recebido_sum)}  |  "
                     f"A Receber: {ar_cnt} orcamentos — {fmt_brl(ar_sum)}"
                     f"     [Mes atual {month}: {mc} orc. — {fmt_brl(mt)}]"
            )
        else:
            self._dash_month_lbl.config(
                text=f"Mes atual ({month}): {mc} orcamento{'s' if mc!=1 else ''}  |  "
                     f"Total: {fmt_brl(mt)}  |  "
                     f"A Receber: {ar_cnt} orcamentos — {fmt_brl(ar_sum)}"
            )

        # Preenche a arvore
        for i in self._dash_tree.get_children(): self._dash_tree.delete(i)
        for r in rows:
            vd = self._calc_venc(r['data'], r['prazo_pagto'])
            status = r['status']
            if vd:
                delta = (vd.date() - today).days
                base  = vd.strftime('%d/%m/%Y')
                if status == 'Recebido':
                    venc_str = base
                    tag = 'recebido'
                elif delta < 0:
                    venc_str = f"{base} (há {abs(delta)}d)"
                    tag = 'vencido'
                elif delta == 0:
                    venc_str = f"{base} (HOJE)"
                    tag = 'vence_hoje'
                elif delta <= 7:
                    venc_str = f"{base} (em {delta}d)"
                    tag = 'vence_breve'
                else:
                    venc_str = base
                    tag = 'normal'
            else:
                venc_str = '-'
                tag = 'normal'
            self._dash_tree.insert('', 'end', tags=(tag,), values=(
                r['id'], r['numero'], r['nome'], r['data'],
                venc_str, status, fmt_brl(r['total_geral'])
            ))


# ══════════════════════════════════════════════════════════════════════════════

if __name__ == '__main__':
    if not XLSX_OK:
        import subprocess
        subprocess.run([sys.executable,'-m','pip','install','openpyxl'], check=True)
        import openpyxl
        from openpyxl.styles import Font, PatternFill, Alignment
        XLSX_OK = True

    app = App()
    app.mainloop()
