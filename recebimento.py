import sqlite3, hashlib, datetime, os, re
from pathlib import Path

def digest(p): return hashlib.sha256(Path(p).read_bytes()).hexdigest()
def connect(out):
    Path(out).mkdir(parents=True,exist_ok=True)
    c=sqlite3.connect(Path(out)/'Historico.sqlite',timeout=30)
    c.execute('CREATE TABLE IF NOT EXISTS recebimentos (id TEXT, origem TEXT, arquivo TEXT, data TEXT, mensagem TEXT, unidade_msg TEXT, PRIMARY KEY(id,origem))');return c

def registrar(out,p,origem,mensagem='',unidade=''):
    c=connect(out)
    with c:c.execute('INSERT OR IGNORE INTO recebimentos VALUES(?,?,?,?,?,?)',(digest(p),origem,str(Path(p).resolve()),datetime.datetime.now().isoformat(timespec='seconds'),mensagem,unidade))
    c.close()

def listar(out):
    c=connect(out)
    c.execute('CREATE TABLE IF NOT EXISTS boletos(id TEXT PRIMARY KEY, unidade TEXT, competencias TEXT, vencimento TEXT, valor REAL, arquivo TEXT, alerta TEXT)')
    rows=c.execute('SELECT r.origem,r.data,r.arquivo,coalesce(b.unidade,r.unidade_msg),coalesce(b.competencias,\'\'),coalesce(b.valor,\'\'),CASE WHEN b.id IS NULL THEN \'A processar / revisar\' ELSE \'Importado\' END,coalesce(b.arquivo,r.arquivo),r.mensagem FROM recebimentos r LEFT JOIN boletos b ON r.id=b.id ORDER BY r.data DESC').fetchall();c.close();return rows

def janela(root,out,folder,run):
    import tkinter as tk
    from tkinter import ttk,messagebox
    win=tk.Toplevel(root);win.title('Central de recebimento');win.geometry('1200x600'); q=tk.StringVar(); origin=tk.StringVar(value='Todos'); info=tk.StringVar()
    bar=ttk.Frame(win);bar.pack(fill='x');ttk.Entry(bar,textvariable=q,width=30).pack(side='left');ttk.Combobox(bar,textvariable=origin,values=['Todos','WhatsApp','Manual','Origem anterior não confirmada'],state='readonly').pack(side='left');ttk.Label(win,textvariable=info).pack(anchor='w')
    frame=ttk.Frame(win);frame.pack(fill='both',expand=True);tree=ttk.Treeview(frame,columns=tuple(range(7)),show='headings');tree.pack(side='left',fill='both',expand=True);s=ttk.Scrollbar(frame,command=tree.yview);s.pack(side='right',fill='y');tree.configure(yscrollcommand=s.set)
    for i,(name,width) in enumerate(zip(['Origem','Recebido em','Arquivo original','Unidade','Competências','Valor','Situação'],[110,145,250,80,150,90,170])):tree.heading(i,text=name);tree.column(i,width=width)
    paths={}
    def refresh():
        rows=listar(out);tree.delete(*tree.get_children());paths.clear()
        for r in rows:
            if origin.get()!='Todos' and r[0]!=origin.get():continue
            if q.get().lower() not in ' '.join(map(str,r)).lower():continue
            item=tree.insert('','end',values=(*r[:2],Path(r[2]).name,*r[3:7]));paths[item]=r[7]
        info.set(f'{len(rows)} registros | {sum(r[0]=="WhatsApp" for r in rows)} WhatsApp | {sum(r[6]!="Importado" for r in rows)} a processar / revisar')
    def abrir():
        if tree.selection():
            try:os.startfile(paths[tree.selection()[0]])
            except Exception as e:messagebox.showerror('Erro',str(e))
    def export():
        import openpyxl
        w=openpyxl.Workbook();s=w.active;s.title='Recebimentos';s.append(['Origem','Data de registro','Arquivo original','Unidade','Competências','Valor','Situação','PDF','Mensagem']);
        for r in listar(out):s.append(r)
        s.freeze_panes='A2';s.auto_filter.ref=s.dimensions;p=Path(out)/f'Recebimentos_{datetime.datetime.now():%Y%m%d_%H%M%S_%f}.xlsx';w.save(p);messagebox.showinfo('Exportado',str(p))
    for label,fn in [('Atualizar / filtrar',refresh),('Abrir PDF',abrir),('Importar e conciliar',lambda:(run(),refresh())),('Exportar recebimentos',export)]:ttk.Button(bar,text=label,command=fn).pack(side='left',padx=3)
    refresh()
