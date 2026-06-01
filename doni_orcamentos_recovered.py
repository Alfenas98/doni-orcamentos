#!/usr/bin/env python3
"""Gerador de Orçamentos - Doni Radiadores LTDA-ME"""

import tkinter as tk
from tkinter import ttk, messagebox
import sqlite3
import os
from datetime import datetime
from pathlib import Path
import sys

try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    XLSX_OK = True
except ImportError:
    XLSX_OK = False

BASE_DIR = Path(__file__).parent / "DoniOrcamentos"
DATA_DIR = BASE_DIR / "data"
CLIENTS_DIR = DATA_DIR / "clientes"
DB_PATH = DATA_DIR / "orcamentos.db"

# ── helpers ──────────────────────────────────────────────────────────────────

def ensure_dirs():
    for d in (BASE_DIR, DATA_DIR, CLIENTS_DIR):
        d.mkdir(exist_ok=True)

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
            contato TEXT, telefone TEXT, endereco TEXT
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

def next_numero(cliente_id):
    with get_db() as c:
        r = c.execute("SELECT MAX(numero) FROM orcamentos WHERE cliente_id=?", (cliente_id,)).fetchone()
        return (r[0] or 0) + 1

def fmt_brl(v):
    return f"R$ {v:,.2f}".replace(',', 'X').replace('.', ',').replace('X', '.')

# ── número por extenso (PT-BR) ───────────────────────────────────────────────

_UN  = ['','UM','DOIS','TRÊS','QUATRO','CINCO','SEIS','SETE','OITO','NOVE',
        'DEZ','ONZE','DOZE','TREZE','QUATORZE','QUINZE','DEZESSEIS',
        'DEZESSETE','DEZOITO','DEZENOVE']
_DZ  = ['','','VINTE','TRINTA','QUARENTA','CINQUENTA','SESSENTA','SETENTA','OITENTA','NOVENTA']
_CEN = ['','CEM','DUZENTOS','TREZENTOS','QUATROCENTOS','QUINHENTOS',
        'SEISCENTOS','SETECENTOS','OITOCENTOS','NOVECENTOS']

def _g(n):
    if n == 0: return ''
    p = []
    c = n // 100
    r = n % 100
    if c:
        p.append('CENTO' if c == 1 and r else _CEN[c])
    if r:
        if r < 20:
            p.append(_UN[r])
        else:
            p.append(_DZ[r // 10])
            if r % 10: p.append(_UN[r % 10])
    return ' E '.join(p)

def extenso(val):
    if val == 0: return 'ZERO REAIS'
    reais = int(val)
    cts   = round((val - reais) * 100)
    parts = []
    if reais >= 1000:
        m = reais // 1000
        parts.append(('MIL' if m == 1 else _g(m) + ' MIL'))
        r = reais % 1000
        if r: parts.append(_g(r))
    elif reais:
        parts.append(_g(reais))
    txt = ' E '.join(parts) + (' REAL' if reais == 1 else ' REAIS')
    if cts:
        txt += ' E ' + _g(cts) + (' CENTAVO' if cts == 1 else ' CENTAVOS')
    return txt

# ── geração Excel ─────────────────────────────────────────────────────────────

def gerar_excel(orc_id):
    if not XLSX_OK:
        messagebox.showerror("Erro", "openpyxl não instalado.\nExecute: pip install openpyxl")
        return None

    with get_db() as c:
        orc  = c.execute("""SELECT o.*,cl.nome as cnome,cl.telefone as ctel
                            FROM orcamentos o JOIN clientes cl ON cl.id=o.cliente_id
                            WHERE o.id=?""", (orc_id,)).fetchone()
        if not orc: return None
        pecas   = c.execute("SELECT * FROM orcamento_pecas   WHERE orcamento_id=?", (orc_id,)).fetchall()
        servicos= c.execute("SELECT * FROM orcamento_servicos WHERE orcamento_id=?", (orc_id,)).fetchall()

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = f"Orçamento {orc['numero']}"

    # column widths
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

    # ── cabeçalho ──
    ws.merge_cells('E2:K2')
    cell('D2', 'Fornecedor:',   bf10)
    cell('E2', f'DONI RADIADORES LTDA-ME      JABOTICABAL "{orc["data"]}"', bf10, aln=LEFT)

    ws.merge_cells('E3:K3')
    cell('D3', 'Contato:',        bf10)
    cell('E3', 'JOSÉ ROBERTO DONI', bf11, aln=LEFT)

    ws.merge_cells('F4:K4')
    cell('D4', 'Telefone:',        bf10)
    cell('E4', '(16)32032183',     bf11)
    cell('F4', f'                                                          "ORÇAMENTO-{orc["cnome"].upper()}"', blu, aln=LEFT)

    ws.merge_cells('E5:K5')
    cell('D5', 'Prazo Pagto:',  bf10)
    cell('E5', f'{orc["prazo_pagto"]}                                                                             ORÇ=Nº "{orc["numero"]}"', bf11, aln=LEFT)

    ws.merge_cells('G6:K6')
    cell('D6', 'Prazo Entrega', bf10)
    cell('E6', orc['prazo_entrega'], bf11)
    cell('G6', f'Frete: {orc["frete"]}', bf11, aln=LEFT)

    cell('D7', f'Orç.Nº "{orc["numero"]}"', bf10)
    cell('E7', f'OS. "{orc["os_numero"] or ""}"', nf)

    # ── tabela peças ──
    for col,txt in [('D','(Opcional)'),('E','(Opcional)'),('F','(Obrigatório)'),
                    ('G','(Obrigatório)'),('H','(Obrigatório)'),('I','(Obrigatório)'),
                    ('J','(Obrigatório)'),('K','(Opcional)')]:
        cell(f'{col}9', txt, Font(name='Arial', bold=True, size=9))

    for col,txt in [('D','Frota'),('E','Codigo (Fabricante)'),('F','Descrição Peça'),
                    ('G','Unidade'),('H','Cod. NCM'),('I','Quantidade'),
                    ('J','Valor Unitário'),('K','Total')]:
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

    # ── tabela serviços ──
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

    # merge linhas não usadas de serviços
    for r in range(27 + len(servicos), 34):
        try: ws.merge_cells(f'D{r}:F{r}')
        except: pass

    cell('D28', f'NF.', nf)
    cell('D29', f'OS."{orc["os_numero"] or ""}" =============================FROTA Nº', nf)

    total_ext = orc['total_texto'] or f'({extenso(orc["total_geral"])})'
    ws.merge_cells('D33:F33')
    cell('D33', f'TOTAL DO ORÇAMENTO-{total_ext}', tf, aln=CTR)

    c34 = ws['J34']
    c34.value  = '=SUM(J27:J33)+K21'
    c34.font   = Font(name='Arial', size=9, color='FFFFFF')
    c34.fill   = BLK
    c34.number_format = 'R$ #,##0.00'

    # salvar
    safe_name = orc['cnome'].replace('/', '_').replace('\\', '_').replace(':', '_')
    client_dir = CLIENTS_DIR / safe_name
    client_dir.mkdir(exist_ok=True)
    data_safe = orc['data'].replace('/', '-')
    path = client_dir / f"Orcamento_{orc['numero']:04d}_{data_safe}.xlsx"
    wb.save(str(path))

    with get_db() as c:
        c.execute("UPDATE orcamentos SET xlsx_path=? WHERE id=?", (str(path), orc_id))

    return str(path)


# ══════════════════════════════════════════════════════════════════════════════
# UI
# ══════════════════════════════════════════════════════════════════════════════

STYLE_HDR  = {'bg': '#1a1a2e', 'fg': 'white', 'font': ('Arial', 15, 'bold')}
STYLE_BG   = '#f4f4f4'
STYLE_CARD = '#ffffff'

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Doni Radiadores — Gerador de Orçamentos")
        self.geometry("1280x800")
        self.minsize(1100, 650)
        self.configure(bg=STYLE_BG)
        ensure_dirs(); init_db()
        self._build(); self._refresh_list()

    # ── layout raiz ──────────────────────────────────────────────────────────

    def _build(self):
        hdr = tk.Frame(self, bg='#1a1a2e', height=55)
        hdr.pack(fill='x')
        hdr.pack_propagate(False)
        tk.Label(hdr, text="DONI RADIADORES  ·  Gerador de Orçamentos",
                 **STYLE_HDR).pack(side='left', padx=20, pady=12)

        nb = ttk.Notebook(self)
        nb.pack(fill='both', expand=True, padx=8, pady=8)
        self.nb = nb

        self._tab_list   = tk.Frame(nb, bg=STYLE_BG)
        self._tab_form   = tk.Frame(nb, bg=STYLE_BG)
        self._tab_clients= tk.Frame(nb, bg=STYLE_BG)

        nb.add(self._tab_list,    text="  Orçamentos  ")
        nb.add(self._tab_form,    text="  Novo / Editar  ")
        nb.add(self._tab_clients, text="  Clientes  ")

        self._build_list_tab()
        self._build_form_tab()
        self._build_clients_tab()

    # ─────────────────────────────────────────────────────────────────────────
    # TAB 1 — lista / pesquisa
    # ─────────────────────────────────────────────────────────────────────────

    def _build_list_tab(self):
        t = self._tab_list

        # pesquisa
        sf = tk.LabelFrame(t, text=" Pesquisar ", bg=STYLE_BG,
                           font=('Arial', 9, 'bold'))
        sf.pack(fill='x', padx=10, pady=(10,4))

        row = tk.Frame(sf, bg=STYLE_BG)
        row.pack(fill='x', padx=10, pady=6)

        def lbl(text): return tk.Label(row, text=text, bg=STYLE_BG)

        lbl("Cliente:").pack(side='left')
        self.sv_cliente = tk.StringVar()
        ttk.Entry(row, textvariable=self.sv_cliente, width=28).pack(side='left', padx=(3,10))

        lbl("Nº Orç:").pack(side='left')
        self.sv_num = tk.StringVar()
        ttk.Entry(row, textvariable=self.sv_num, width=8).pack(side='left', padx=(3,10))

        lbl("Data:").pack(side='left')
        self.sv_data = tk.StringVar()
        ttk.Entry(row, textvariable=self.sv_data, width=12).pack(side='left', padx=(3,10))

        lbl("Status:").pack(side='left')
        self.sv_status = tk.StringVar(value='Todos')
        ttk.Combobox(row, textvariable=self.sv_status,
                     values=['Todos','Pendente','Recebido'],
                     width=10, state='readonly').pack(side='left', padx=(3,10))

        ttk.Button(row, text="Pesquisar", command=self._refresh_list).pack(side='left', padx=4)
        ttk.Button(row, text="Limpar",    command=self._clear_search).pack(side='left')

        # treeview
        cols = ('id','num','cliente','data','os','total','status')
        self.tree = ttk.Treeview(t, columns=cols, show='headings', selectmode='browse')
        heads = [('id','ID',55,'center'),('num','Nº Orç.',70,'center'),
                 ('cliente','Cliente',270,'w'),('data','Data',105,'center'),
                 ('os','OS',110,'center'),('total','Total',130,'e'),
                 ('status','Status',100,'center')]
        for cid,txt,w,anc in heads:
            self.tree.heading(cid, text=txt,
                              command=lambda c=cid: self._sort_tree(c))
            self.tree.column(cid, width=w, anchor=anc)

        self.tree.tag_configure('Pendente', background='#fff8e1')
        self.tree.tag_configure('Recebido', background='#e8f5e9')

        vsb = ttk.Scrollbar(t, orient='vertical',   command=self.tree.yview)
        hsb = ttk.Scrollbar(t, orient='horizontal',  command=self.tree.xview)
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

        self.tree.pack(side='left', fill='both', expand=True, padx=(10,0), pady=4)
        vsb.pack(side='left', fill='y', pady=4)

        # botões de ação
        bf = tk.Frame(t, bg=STYLE_BG)
        bf.pack(fill='x', padx=10, pady=6)

        btns = [
            ("✏  Editar",           self._edit_budget),
            ("📄 Gerar Excel",      self._gen_excel),
            ("📂 Abrir Excel",      self._open_excel),
            ("⏳ Marcar Pendente",  lambda: self._set_status('Pendente')),
            ("✅ Marcar Recebido",  lambda: self._set_status('Recebido')),
            ("🗑  Excluir",         self._delete_budget),
        ]
        for txt, cmd in btns:
            ttk.Button(bf, text=txt, command=cmd).pack(side='left', padx=4)

        ttk.Button(bf, text="+ Novo Orçamento",
                   command=self._new_budget).pack(side='right', padx=4)

        self.tree.bind('<Double-1>', lambda e: self._open_excel())

        self._sort_col = None
        self._sort_rev = False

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

        q = """SELECT o.id,o.numero,c.nome,o.data,o.os_numero,o.total_geral,o.status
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
        q += " ORDER BY o.id DESC"

        with get_db() as c:
            rows = c.execute(q, p).fetchall()

        for r in rows:
            self.tree.insert('', 'end',
                values=(r['id'], r['numero'], r['nome'], r['data'],
                        r['os_numero'] or '—', fmt_brl(r['total_geral']), r['status']),
                tags=(r['status'],))

    def _clear_search(self):
        self.sv_cliente.set(''); self.sv_num.set('')
        self.sv_data.set(''); self.sv_status.set('Todos')
        self._refresh_list()

    def _selected_id(self):
        sel = self.tree.selection()
        if not sel: messagebox.showwarning("Aviso","Selecione um orçamento."); return None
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
            if messagebox.askyesno("Arquivo não encontrado", "Gerar Excel agora?"):
                p = gerar_excel(oid)
                if p: os.startfile(p)
                self._refresh_list()

    def _new_budget(self):
        self._clear_form()
        self.nb.select(1)

    def _edit_budget(self):
        oid = self._selected_id()
        if not oid: return
        self._load_form(oid)
        self.nb.select(1)

    def _delete_budget(self):
        oid = self._selected_id()
        if not oid: return
        vals = self.tree.item(self.tree.selection()[0])['values']
        if not messagebox.askyesno("Confirmar", f"Excluir orçamento N°{vals[1]} — {vals[2]}?"): return
        with get_db() as c:
            c.execute("DELETE FROM orcamento_pecas    WHERE orcamento_id=?", (oid,))
            c.execute("DELETE FROM orcamento_servicos WHERE orcamento_id=?", (oid,))
            c.execute("DELETE FROM orcamentos         WHERE id=?",           (oid,))
        self._refresh_list()

    # ─────────────────────────────────────────────────────────────────────────
    # TAB 2 — formulário novo/editar
    # ─────────────────────────────────────────────────────────────────────────

    def _build_form_tab(self):
        t = self._tab_form
        self._edit_id = None

        canvas = tk.Canvas(t, bg=STYLE_BG, highlightthickness=0)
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

        # scroll com roda do mouse
        def _scroll(e):
            canvas.yview_scroll(int(-1*(e.delta/120)), 'units')
        canvas.bind_all('<MouseWheel>', _scroll)

        self._build_form_widgets(self._form_inner)

    def _build_form_widgets(self, parent):
        # ── info geral ──
        gf = tk.LabelFrame(parent, text=" Informações ", bg=STYLE_BG,
                            font=('Arial',9,'bold'))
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

        lbl(r1, "Data: *", 8)
        self.fv_data = tk.StringVar(value=datetime.now().strftime('%d/%m/%Y'))
        ttk.Entry(r1, textvariable=self.fv_data, width=12).pack(side='left', padx=4)

        r2 = row_frame()
        lbl(r2, "Nº OS:")
        self.fv_os = tk.StringVar()
        ttk.Entry(r2, textvariable=self.fv_os, width=16).pack(side='left', padx=4)

        lbl(r2, "Status:", 8)
        self.fv_status = tk.StringVar(value='Pendente')
        ttk.Combobox(r2, textvariable=self.fv_status,
                     values=['Pendente','Recebido'], width=12, state='readonly').pack(side='left', padx=4)

        r3 = row_frame()
        lbl(r3, "Prazo Pagto:")
        self.fv_pagto = tk.StringVar(value='30 DIAS')
        ttk.Entry(r3, textvariable=self.fv_pagto, width=16).pack(side='left', padx=4)

        lbl(r3, "Prazo Entrega:", 14)
        self.fv_entrega = tk.StringVar(value='10 DIAS')
        ttk.Entry(r3, textvariable=self.fv_entrega, width=12).pack(side='left', padx=4)

        lbl(r3, "Frete:", 7)
        self.fv_frete = tk.StringVar(value='SEM FRETE')
        ttk.Entry(r3, textvariable=self.fv_frete, width=22).pack(side='left', padx=4)

        # ── tabela peças ──
        self._build_pecas_section(parent)

        # ── tabela serviços ──
        self._build_servicos_section(parent)

        # ── totais ──
        tf = tk.LabelFrame(parent, text=" Totais ", bg=STYLE_BG, font=('Arial',9,'bold'))
        tf.pack(fill='x', padx=14, pady=6)

        trow = tk.Frame(tf, bg=STYLE_BG); trow.pack(fill='x', padx=10, pady=6)
        tk.Label(trow, text="Peças: R$",     bg=STYLE_BG).pack(side='left')
        self.lbl_tp = tk.Label(trow, text="0,00", bg=STYLE_BG, font=('Arial',10,'bold'), width=12, anchor='e')
        self.lbl_tp.pack(side='left', padx=(2,14))

        tk.Label(trow, text="Serviços: R$",  bg=STYLE_BG).pack(side='left')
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

        # ── botões salvar ──
        bf = tk.Frame(parent, bg=STYLE_BG); bf.pack(fill='x', padx=14, pady=12)
        ttk.Button(bf, text="💾 Salvar",              command=self._save).pack(side='left', padx=4)
        ttk.Button(bf, text="💾 Salvar + Gerar Excel", command=self._save_and_gen).pack(side='left', padx=4)
        ttk.Button(bf, text="🔄 Limpar formulário",   command=self._clear_form).pack(side='left', padx=4)

        self._refresh_client_combo()

    # ── seção peças ──────────────────────────────────────────────────────────

    def _build_pecas_section(self, parent):
        pf = tk.LabelFrame(parent, text=" Peças ", bg=STYLE_BG, font=('Arial',9,'bold'))
        pf.pack(fill='x', padx=14, pady=6)

        hdr_f = tk.Frame(pf, bg='#263238')
        hdr_f.pack(fill='x', padx=6, pady=(4,1))
        for txt,w in [('Frota',8),('Cód. Fabricante',16),('Descrição da Peça',38),
                      ('Unid.',7),('NCM',12),('Qtd',7),('Vlr Unit.',11)]:
            tk.Label(hdr_f, text=txt, bg='#263238', fg='white',
                     font=('Arial',8,'bold'), width=w).pack(side='left', padx=1, pady=3)

        self._pecas_rows = []
        self._pecas_cont = tk.Frame(pf, bg=STYLE_BG)
        self._pecas_cont.pack(fill='x', padx=6)

        for _ in range(10): self._add_peca_row()

        bf = tk.Frame(pf, bg=STYLE_BG); bf.pack(padx=6, pady=4, anchor='w')
        ttk.Button(bf, text="+ Linha", command=self._add_peca_row).pack(side='left', padx=3)
        ttk.Button(bf, text="— Linha", command=self._rem_peca_row).pack(side='left')

    def _add_peca_row(self, frota='', cod='', desc='', un='', ncm='', qtd='', val=''):
        f = tk.Frame(self._pecas_cont, bg=STYLE_BG); f.pack(fill='x', pady=1)
        vs = {}
        for key, w, dv in [('frota',8,frota),('codigo',16,cod),('descricao',38,desc),
                            ('unidade',7,un),('ncm',12,ncm),
                            ('quantidade',7,qtd),('valor',11,val)]:
            vs[key] = tk.StringVar(value=str(dv))
            e = ttk.Entry(f, textvariable=vs[key], width=w)
            e.pack(side='left', padx=1)
            if key in ('quantidade','valor'):
                vs[key].trace_add('write', lambda *_: self._calc())
        self._pecas_rows.append((f, vs))

    def _rem_peca_row(self):
        if len(self._pecas_rows) > 1:
            f, _ = self._pecas_rows.pop()
            f.destroy()

    # ── seção serviços ───────────────────────────────────────────────────────

    def _build_servicos_section(self, parent):
        sf = tk.LabelFrame(parent, text=" Serviços ", bg=STYLE_BG, font=('Arial',9,'bold'))
        sf.pack(fill='x', padx=14, pady=6)

        hdr_f = tk.Frame(sf, bg='#263238')
        hdr_f.pack(fill='x', padx=6, pady=(4,1))
        for txt,w in [('Descrição do Serviço',60),('Unid.',8),('Qtd',7),('Vlr Unit.',12)]:
            tk.Label(hdr_f, text=txt, bg='#263238', fg='white',
                     font=('Arial',8,'bold'), width=w).pack(side='left', padx=1, pady=3)

        self._serv_rows = []
        self._serv_cont = tk.Frame(sf, bg=STYLE_BG)
        self._serv_cont.pack(fill='x', padx=6)

        for _ in range(3): self._add_serv_row()

        bf = tk.Frame(sf, bg=STYLE_BG); bf.pack(padx=6, pady=4, anchor='w')
        ttk.Button(bf, text="+ Linha", command=self._add_serv_row).pack(side='left', padx=3)
        ttk.Button(bf, text="— Linha", command=self._rem_serv_row).pack(side='left')

    def _add_serv_row(self, desc='', un='SV', qtd='', val=''):
        f = tk.Frame(self._serv_cont, bg=STYLE_BG); f.pack(fill='x', pady=1)
        vs = {}
        for key, w, dv in [('descricao',60,desc),('unidade',8,un),
                            ('quantidade',7,qtd),('valor',12,val)]:
            vs[key] = tk.StringVar(value=str(dv))
            e = ttk.Entry(f, textvariable=vs[key], width=w)
            e.pack(side='left', padx=1)
            if key in ('quantidade','valor'):
                vs[key].trace_add('write', lambda *_: self._calc())
        self._serv_rows.append((f, vs))

    def _rem_serv_row(self):
        if len(self._serv_rows) > 1:
            f, _ = self._serv_rows.pop()
            f.destroy()

    # ── cálculos ─────────────────────────────────────────────────────────────

    def _parse(self, s):
        try: return float(str(s).replace(',','.') or 0)
        except: return 0.0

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

    # ── salvar ────────────────────────────────────────────────────────────────

    def _collect_form(self):
        """Returns (cliente_id, data, fields_dict, pecas_list, servicos_list) or None."""
        nome = self.fv_cliente.get().strip()
        data = self.fv_data.get().strip()
        if not nome:
            messagebox.showerror("Erro","Selecione um cliente."); return None
        if not data:
            messagebox.showerror("Erro","Informe a data."); return None

        with get_db() as c:
            cl = c.execute("SELECT id FROM clientes WHERE nome=?", (nome,)).fetchone()
        if not cl:
            messagebox.showerror("Erro",f"Cliente '{nome}' não cadastrado."); return None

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
            messagebox.showerror("Erro","Adicione ao menos uma peça ou serviço."); return None

        fields = {
            'cliente_id'   : cl['id'],
            'data'         : data,
            'os_numero'    : self.fv_os.get().strip(),
            'prazo_pagto'  : self.fv_pagto.get().strip(),
            'prazo_entrega': self.fv_entrega.get().strip(),
            'frete'        : self.fv_frete.get().strip(),
            'total_pecas'  : tp,
            'total_servicos': ts,
            'total_geral'  : tg,
            'total_texto'  : self.fv_extenso.get().strip(),
            'status'       : self.fv_status.get(),
        }
        return fields, pecas, servicos

    def _do_save(self):
        result = self._collect_form()
        if result is None: return None
        fields, pecas, servicos = result
        cid = fields['cliente_id']

        with get_db() as c:
            if self._edit_id:
                c.execute("""UPDATE orcamentos SET data=?,os_numero=?,prazo_pagto=?,
                             prazo_entrega=?,frete=?,total_pecas=?,total_servicos=?,
                             total_geral=?,total_texto=?,status=? WHERE id=?""",
                          (fields['data'],fields['os_numero'],fields['prazo_pagto'],
                           fields['prazo_entrega'],fields['frete'],fields['total_pecas'],
                           fields['total_servicos'],fields['total_geral'],fields['total_texto'],
                           fields['status'], self._edit_id))
                c.execute("DELETE FROM orcamento_pecas    WHERE orcamento_id=?", (self._edit_id,))
                c.execute("DELETE FROM orcamento_servicos WHERE orcamento_id=?", (self._edit_id,))
                oid = self._edit_id
                msg = f"Orçamento N°{c.execute('SELECT numero FROM orcamentos WHERE id=?',(oid,)).fetchone()[0]} atualizado."
            else:
                num = next_numero(cid)
                cur = c.execute("""INSERT INTO orcamentos
                                   (cliente_id,numero,data,os_numero,prazo_pagto,prazo_entrega,
                                    frete,total_pecas,total_servicos,total_geral,total_texto,status)
                                   VALUES (?,?,?,?,?,?,?,?,?,?,?,?)""",
                                (cid,num,fields['data'],fields['os_numero'],fields['prazo_pagto'],
                                 fields['prazo_entrega'],fields['frete'],fields['total_pecas'],
                                 fields['total_servicos'],fields['total_geral'],fields['total_texto'],
                                 fields['status']))
                oid = cur.lastrowid
                msg = f"Orçamento N°{num} criado."

            for p in pecas:
                c.execute("""INSERT INTO orcamento_pecas
                             (orcamento_id,frota,codigo,descricao,unidade,ncm,quantidade,valor_unitario)
                             VALUES (?,?,?,?,?,?,?,?)""", (oid,)+p)
            for s in servicos:
                c.execute("""INSERT INTO orcamento_servicos
                             (orcamento_id,descricao,unidade,quantidade,valor_unitario)
                             VALUES (?,?,?,?,?)""", (oid,)+s)

        messagebox.showinfo("Salvo", msg)
        self._clear_form()
        self._refresh_list()
        self.nb.select(0)
        return oid

    def _save(self):          self._do_save()
    def _save_and_gen(self):
        oid = self._do_save()
        if oid is None: return
        path = gerar_excel(oid)
        if path:
            self._refresh_list()
            if messagebox.askyesno("Excel criado", f"Salvo em:\n{path}\n\nAbrir?"):
                os.startfile(path)

    # ── load form (editar) ────────────────────────────────────────────────────

    def _load_form(self, oid):
        with get_db() as c:
            orc  = c.execute("""SELECT o.*,cl.nome FROM orcamentos o
                                JOIN clientes cl ON cl.id=o.cliente_id
                                WHERE o.id=?""", (oid,)).fetchone()
            pecs = c.execute("SELECT * FROM orcamento_pecas    WHERE orcamento_id=?", (oid,)).fetchall()
            sevs = c.execute("SELECT * FROM orcamento_servicos WHERE orcamento_id=?", (oid,)).fetchall()

        self._clear_form(ask=False)
        self._edit_id = oid

        self.fv_cliente.set(orc['nome'])
        self.fv_data.set(orc['data'])
        self.fv_os.set(orc['os_numero'] or '')
        self.fv_status.set(orc['status'])
        self.fv_pagto.set(orc['prazo_pagto'])
        self.fv_entrega.set(orc['prazo_entrega'])
        self.fv_frete.set(orc['frete'])
        self.fv_extenso.set(orc['total_texto'] or '')

        for f, _ in self._pecas_rows: f.destroy()
        self._pecas_rows.clear()
        for p in pecs:
            self._add_peca_row(p['frota'] or '', p['codigo'] or '', p['descricao'],
                               p['unidade'] or '', p['ncm'] or '',
                               p['quantidade'], p['valor_unitario'])
        while len(self._pecas_rows) < 10: self._add_peca_row()

        for f, _ in self._serv_rows: f.destroy()
        self._serv_rows.clear()
        for s in sevs:
            self._add_serv_row(s['descricao'], s['unidade'] or 'SV',
                               s['quantidade'], s['valor_unitario'])
        while len(self._serv_rows) < 3: self._add_serv_row()

        self._calc()

    def _clear_form(self, ask=True):
        if ask and self._edit_id and \
           not messagebox.askyesno("Limpar","Descartar alterações?"): return

        self._edit_id = None
        self.fv_cliente.set(''); self.fv_data.set(datetime.now().strftime('%d/%m/%Y'))
        self.fv_os.set(''); self.fv_status.set('Pendente')
        self.fv_pagto.set('30 DIAS'); self.fv_entrega.set('10 DIAS')
        self.fv_frete.set('SEM FRETE'); self.fv_extenso.set('')

        for f, _ in self._pecas_rows: f.destroy()
        self._pecas_rows.clear()
        for _ in range(10): self._add_peca_row()

        for f, _ in self._serv_rows: f.destroy()
        self._serv_rows.clear()
        for _ in range(3): self._add_serv_row()

        self._calc()

    # ─────────────────────────────────────────────────────────────────────────
    # TAB 3 — clientes
    # ─────────────────────────────────────────────────────────────────────────

    def _build_clients_tab(self):
        t = self._tab_clients

        # cadastro
        cf = tk.LabelFrame(t, text=" Cadastrar Cliente ", bg=STYLE_BG, font=('Arial',9,'bold'))
        cf.pack(fill='x', padx=10, pady=10)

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
        ttk.Entry(r2, textvariable=self.cl_tel, width=20).pack(side='left', padx=4)
        tk.Label(r2, text="Endereço:", bg=STYLE_BG).pack(side='left', padx=(10,2))
        self.cl_end = tk.StringVar()
        ttk.Entry(r2, textvariable=self.cl_end, width=52).pack(side='left', padx=4)

        rbf = crow()
        ttk.Button(rbf, text="Salvar Cliente", command=self._save_client).pack(side='left', padx=4)
        ttk.Button(rbf, text="Limpar",         command=self._clear_client).pack(side='left')

        # lista
        cols = ('id','nome','contato','telefone','qtd')
        self._tree_cl = ttk.Treeview(t, columns=cols, show='headings')
        for cid,txt,w in [('id','ID',55),('nome','Nome',320),('contato','Contato',200),
                           ('telefone','Telefone',140),('qtd','Orçamentos',100)]:
            self._tree_cl.heading(cid, text=txt)
            self._tree_cl.column(cid, width=w, anchor='center' if cid in ('id','qtd') else 'w')

        vsb2 = ttk.Scrollbar(t, orient='vertical', command=self._tree_cl.yview)
        self._tree_cl.configure(yscrollcommand=vsb2.set)
        self._tree_cl.pack(side='left', fill='both', expand=True, padx=(10,0), pady=6)
        vsb2.pack(side='left', fill='y', pady=6)

        bf2 = tk.Frame(t, bg=STYLE_BG)
        bf2.pack(fill='x', padx=10, pady=4)
        ttk.Button(bf2, text="Excluir Cliente", command=self._delete_client).pack(side='left', padx=4)

        self._refresh_clients_list()

    def _save_client(self):
        nome = self.cl_nome.get().strip()
        if not nome:
            messagebox.showerror("Erro","Nome obrigatório."); return
        try:
            with get_db() as c:
                c.execute("INSERT INTO clientes (nome,contato,telefone,endereco) VALUES (?,?,?,?)",
                          (nome, self.cl_contato.get().strip(),
                           self.cl_tel.get().strip(), self.cl_end.get().strip()))
            messagebox.showinfo("Salvo", f"Cliente '{nome}' cadastrado.")
            self._clear_client()
            self._refresh_clients_list()
            self._refresh_client_combo()
        except sqlite3.IntegrityError:
            messagebox.showerror("Erro", f"Cliente '{nome}' já existe.")

    def _clear_client(self):
        self.cl_nome.set(''); self.cl_contato.set('')
        self.cl_tel.set('');  self.cl_end.set('')

    def _delete_client(self):
        sel = self._tree_cl.selection()
        if not sel: messagebox.showwarning("Aviso","Selecione um cliente."); return
        vals = self._tree_cl.item(sel[0])['values']
        cid, nome = vals[0], vals[1]
        if not messagebox.askyesno("Confirmar",
                f"Excluir '{nome}'?\nTodos os seus orçamentos também serão excluídos."): return
        with get_db() as c:
            ids = [r[0] for r in c.execute(
                "SELECT id FROM orcamentos WHERE cliente_id=?", (cid,)).fetchall()]
            for bid in ids:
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
            rows = c.execute("""SELECT c.id,c.nome,c.contato,c.telefone,COUNT(o.id)
                                FROM clientes c LEFT JOIN orcamentos o ON o.cliente_id=c.id
                                GROUP BY c.id ORDER BY c.nome""").fetchall()
        for r in rows:
            self._tree_cl.insert('','end', values=(r[0],r[1],r[2] or '—',r[3] or '—',r[4]))

    def _refresh_client_combo(self):
        with get_db() as c:
            names = [r[0] for r in c.execute("SELECT nome FROM clientes ORDER BY nome").fetchall()]
        self._cb_cliente['values'] = names

    def _dlg_add_client(self):
        dlg = tk.Toplevel(self)
        dlg.title("Novo Cliente")
        dlg.geometry("380x130")
        dlg.transient(self); dlg.grab_set()

        tk.Label(dlg, text="Nome: *").grid(row=0,column=0,padx=10,pady=10,sticky='w')
        nv = tk.StringVar()
        ttk.Entry(dlg, textvariable=nv, width=32).grid(row=0,column=1,padx=8)

        tk.Label(dlg, text="Telefone:").grid(row=1,column=0,padx=10,sticky='w')
        tv = tk.StringVar()
        ttk.Entry(dlg, textvariable=tv, width=20).grid(row=1,column=1,sticky='w',padx=8)

        def _save():
            nome = nv.get().strip()
            if not nome:
                messagebox.showerror("Erro","Nome obrigatório.", parent=dlg); return
            try:
                with get_db() as c:
                    c.execute("INSERT INTO clientes (nome,telefone) VALUES (?,?)",
                              (nome, tv.get().strip()))
                self._refresh_client_combo()
                self._refresh_clients_list()
                self.fv_cliente.set(nome)
                dlg.destroy()
            except sqlite3.IntegrityError:
                messagebox.showerror("Erro",f"Cliente '{nome}' já existe.", parent=dlg)

        ttk.Button(dlg, text="Salvar", command=_save).grid(row=2,column=1,pady=10,sticky='e',padx=8)


# ══════════════════════════════════════════════════════════════════════════════

if __name__ == '__main__':
    if not XLSX_OK:
        import subprocess
        subprocess.run([sys.executable,'-m','pip','install','openpyxl'], check=True)
        import importlib
        import openpyxl
        from openpyxl.styles import Font, PatternFill, Alignment
        XLSX_OK = True

    app = App()
    app.mainloop()

