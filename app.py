from legado import *
from recebimento import registrar, listar, janela, digest
import sqlite3
import zipfile
from collections import Counter

def db(out):
    out=Path(out); out.mkdir(parents=True,exist_ok=True)
    c=sqlite3.connect(out/'Historico.sqlite'); c.executescript('''CREATE TABLE IF NOT EXISTS boletos(id TEXT PRIMARY KEY, unidade TEXT, competencias TEXT, vencimento TEXT, valor REAL, arquivo TEXT, alerta TEXT); CREATE TABLE IF NOT EXISTS decisoes(unidade TEXT, competencia TEXT, status TEXT, nota TEXT, data TEXT, PRIMARY KEY(unidade,competencia)); CREATE TABLE IF NOT EXISTS auditoria(unidade TEXT, competencia TEXT, status TEXT, nota TEXT, data TEXT); CREATE TABLE IF NOT EXISTS notificacoes(id INTEGER PRIMARY KEY AUTOINCREMENT, tipo TEXT, mensagem TEXT, data TEXT, lida INTEGER DEFAULT 0);'''); return c

def notificar(out,tipo,mensagem):
    c=db(out); c.execute('INSERT INTO notificacoes(tipo,mensagem,data) VALUES(?,?,?)',(tipo,mensagem,datetime.datetime.now().isoformat(timespec='seconds'))); c.commit(); c.close()

def notificacoes(out,limit=10):
    c=db(out); rows=c.execute('SELECT id,tipo,mensagem,data,lida FROM notificacoes ORDER BY id DESC LIMIT ?',(limit,)).fetchall(); c.close(); return rows

def criar_backup(out, folder=None):
    out=Path(out); out.mkdir(parents=True,exist_ok=True); backup_dir=out/'Backups'; backup_dir.mkdir(exist_ok=True)
    path=backup_dir/f'Backup_{datetime.datetime.now():%Y%m%d_%H%M%S}.zip'
    with zipfile.ZipFile(path,'w',zipfile.ZIP_DEFLATED) as archive:
        for source in (out/'Historico.sqlite',):
            if source.is_file(): archive.write(source, f'Historico/{source.name}')
        for source in (out/'Boletos',):
            if source.is_dir():
                for item in source.rglob('*'):
                    if item.is_file(): archive.write(item, f'Boletos/{item.relative_to(source)}')
        if folder:
            folder=Path(folder)
            if folder.is_dir():
                for item in folder.rglob('*.pdf'):
                    if item.is_file(): archive.write(item, f'Recebidos/{item.relative_to(folder)}')
    backups=sorted(backup_dir.glob('Backup_*.zip'),key=lambda p:p.stat().st_mtime,reverse=True)
    for old in backups[10:]: old.unlink(missing_ok=True)
    return path

def mapa_status_entrega(path):
    if not path or not Path(path).is_file(): return {}
    w=openpyxl.load_workbook(path,data_only=True,read_only=True)
    sheet=next((s for s in w.worksheets if norm(s.title)=='planilha1'), w.worksheets[0]); rows=list(sheet.values); w.close()
    header_index=next((i for i,row in enumerate(rows) if any('dt' in norm(x).strip() and 'chave' in norm(x).strip() for x in row)), None)
    if header_index is None: return {}
    h=[norm(x).strip() for x in rows[header_index]]
    unit_idx=next((h.index(x) for x in ('unid.','unid','unidade','unidades') if x in h), None)
    delivery_idx=next((h.index(x) for x in ('dt. entr. chave','dt entr. chave','dt entr chave','chaves') if x in h), None)
    responsibility_idx=next((h.index(x) for x in ('responsável pagamento condominio','responsavel pagamento condominio') if x in h), None)
    if unit_idx is None: return {}
    result={}
    for row in rows[header_index+1:]:
        value=row[unit_idx] if unit_idx < len(row) else None
        if value is None: continue
        try: unit=str(int(value))
        except (ValueError,TypeError): continue
        result[unit]=(row[delivery_idx] if delivery_idx is not None and delivery_idx < len(row) else None, row[responsibility_idx] if responsibility_idx is not None and responsibility_idx < len(row) else '')
    return result

def controle(path,year,status_path=None):
    w=openpyxl.load_workbook(path,data_only=True,read_only=True)
    sheet=next((s for s in w.worksheets if norm(s.title)=='taxa condominial'), w.worksheets[0]); rows=list(sheet.values); w.close()
    header_index=next(i for i,row in enumerate(rows) if 'unidades' in {norm(x).strip() for x in row})
    h=[norm(x).strip() for x in rows[header_index]]; unit_idx=h.index('unidades'); tower_idx=h.index('torre') if 'torre' in h else None
    resp_idx=next((h.index(x) for x in ('responsável pagamento condominio','responsavel pagamento condominio','resp.') if x in h), None)
    paid_idx=next((h.index(x) for x in ('pago?','pago') if x in h), None)
    delivery_idx=next((h.index(x) for x in ('dt. entr. chave','dt entr. chave','dt entr chave') if x in h), None)
    cols={m:h.index(norm(name)) for m,name in enumerate(MONTHS,1) if norm(name) in h}; status_map=mapa_status_entrega(status_path); result={}; counts=Counter()
    for r in rows[header_index+1:]:
        value=r[unit_idx] if unit_idx < len(r) else None
        if value is None: continue
        try: unit=str(int(value))
        except (ValueError,TypeError): continue
        u=f'{str(r[tower_idx]).strip().upper()}{unit}' if tower_idx is not None and str(r[tower_idx]).strip().upper() in ('A','B','J') else unit; counts[u]+=1
        delivery=r[delivery_idx] if delivery_idx is not None and delivery_idx < len(r) and not isinstance(r[delivery_idx],str) else status_map.get(unit,(None,''))[0]
        source_resp=r[resp_idx] if resp_idx is not None and resp_idx < len(r) else status_map.get(unit,(None,''))[1]
        paid=r[paid_idx] if paid_idx is not None and paid_idx < len(r) else ''
        for m,col in cols.items():
            v=r[col] if col < len(r) else None
            if isinstance(v,(int,float)) and v>0: result[u,f'{year}-{m:02}']=(v,str(paid or ''),str(source_resp or ''),delivery)
    return result,counts

def mes_responsabilidade_proprietario(data_entrega):
    """Retorna o primeiro mês do proprietário: o mês seguinte à entrega."""
    if not data_entrega: return None
    if isinstance(data_entrega, datetime.datetime): data_entrega=data_entrega.date()
    if isinstance(data_entrega, datetime.date):
        year,month=data_entrega.year,data_entrega.month
    else:
        try: year,month=map(int,str(data_entrega)[:10].split('-')[:2])
        except (ValueError,TypeError):
            try: month,day,year=map(int,str(data_entrega).split('/')[:3])
            except (ValueError,TypeError): return None
    month += 1
    if month > 12: year,month=year+1,month-12
    return f'{year}-{month:02}'

def normalizar_responsabilidade(valor):
    """Mantém somente as categorias de responsabilidade usadas no painel."""
    texto=norm(valor).strip()
    return 'Construtora' if 'construtora' in texto or texto in ('spe','incorporadora') else 'Proprietário'

def data_vencimento(valor):
    """Converte datas dos boletos sem interromper o painel por um valor inválido."""
    if isinstance(valor, datetime.datetime): return valor.date()
    if isinstance(valor, datetime.date): return valor
    texto=str(valor or '').strip()
    for formato in ('%d/%m/%Y','%Y-%m-%d','%d-%m-%Y'):
        try: return datetime.datetime.strptime(texto, formato).date()
        except ValueError: pass
    return None

def importar_lote(folder,control,out,year):
    path,n,v=process(folder,control,out,year); w=openpyxl.load_workbook(path,data_only=True); c=db(out); added=0
    with c:
        for r in list(w['Conciliação'].values)[1:]:
            if not r[12]: continue
            p=Path(r[12]); digest=hashlib.sha256(p.read_bytes()).hexdigest()
            added+=c.execute('INSERT OR IGNORE INTO boletos VALUES(?,?,?,?,?,?,?)',(digest,r[1],r[2],r[3],r[4],str(p.resolve()),r[11])).rowcount
    c.close(); w.close(); return path,added

def importar(folder,control,out,year):
    folder=Path(folder); folder.mkdir(parents=True,exist_ok=True)
    for sub in ('WhatsApp','Manual'): (folder/sub).mkdir(exist_ok=True)
    total=0; path=None
    for f,origem in [(folder,'Origem anterior não confirmada'),(folder/'Manual','Manual'),(folder/'WhatsApp','WhatsApp'),(folder/'Outlook','Outlook')]:
        for p in f.glob('*.pdf'):
            # Only downloader-confirmed WhatsApp origin is asserted.
            if origem=='WhatsApp':
                from recebimento import connect
                c=connect(out); known=c.execute('SELECT 1 FROM recebimentos WHERE id=? AND origem=?',(digest(p),'WhatsApp')).fetchone();c.close()
                registrar(out,p,'WhatsApp' if known else 'Origem anterior não confirmada')
            else: registrar(out,p,origem)
        if any(f.glob('*.pdf')): path,n=importar_lote(f,control,out,year);total+=n
    if path is None: raise ValueError('Nenhum PDF na pasta de recebimento.')
    notificar(out,'importacao',f'{total} novo(s) boleto(s) importado(s).')
    criar_backup(out, folder)
    return path,total

def painel(control,out,year,status_path=None):
    base,counts=controle(control,year,status_path); c=db(out); bills=c.execute('SELECT * FROM boletos ORDER BY unidade, vencimento').fetchall(); decisions={(u,k):(s,n,d) for u,k,s,n,d in c.execute('SELECT * FROM decisoes')}; c.close(); coverage={}
    for ident,u,comps,d,v,p,a in bills:
        for k in comps.split('_'): coverage.setdefault((u,k),[]).append((ident,d,v,p,a))
    result=[]
    for u,k in sorted(set(base)|set(coverage)|set(decisions)):
        v,pago,resp,delivery=base.get((u,k),(None,'','',None)); b=coverage.get((u,k),[]); dec=decisions.get((u,k)); flags=[]
        owner_from=mes_responsabilidade_proprietario(delivery)
        if owner_from:
            resp='Proprietário' if k >= owner_from else 'Construtora'
        else:
            resp=normalizar_responsabilidade(resp)
        if counts[u]!=1: flags.append('Unidade ausente/duplicada')
        if v is None: flags.append('Sem valor no controle')
        if v is None and b:
            v=round(sum(item[2] or 0 for item in b),2)
            flags=[flag for flag in flags if flag!='Sem valor no controle']
            flags.append('Competência fora da planilha de controle')
        if norm(pago).strip()=='pago': flags.append('PAGO na origem: confirmar mês')
        if len(b)>1: flags.append('Acordos sobrepostos')
        if b and any('Diferença' in x[4] for x in b): flags.append('Diferença no acordo')
        if b and any((due := data_vencimento(x[1])) and due < datetime.date.today() for x in b) and (not dec or dec[0] not in ('Pago confirmado', 'Não devido')):
            flags.append('Boleto vencido')
        if not b and v is not None and (k < f'{datetime.date.today().year}-{datetime.date.today().month:02}'):
            flags.append('Competência sem boleto recebido')
        status=dec[0] if dec else ('Revisar' if flags else 'Boleto recebido' if b else 'A confirmar / sem boleto')
        alert_text='Quitado' if dec and dec[0]=='Pago confirmado' else '; '.join(flags)
        delivery_label = delivery.strftime('%d/%m/%Y') if isinstance(delivery, (datetime.datetime, datetime.date)) else '' if isinstance(delivery, datetime.time) else str(delivery or '')
        result.append((u,k,v,status,len(b),resp,pago,alert_text,dec[1] if dec else '',dec[2] if dec else '',delivery_label))
    return result,bills

def decidir(out,u,k,status,nota):
    if not nota.strip(): raise ValueError('Informe a evidência ou justificativa.')
    c=db(out); d=datetime.datetime.now().isoformat(timespec='seconds')
    with c:
        c.execute('INSERT OR REPLACE INTO decisoes VALUES(?,?,?,?,?)',(u,k,status,nota,d)); c.execute('INSERT INTO auditoria VALUES(?,?,?,?,?)',(u,k,status,nota,d)); c.execute('INSERT INTO notificacoes(tipo,mensagem,data) VALUES(?,?,?)',('decisao',f'Decisão registrada: {u} / {k} — {status}.',d))
    c.close(); criar_backup(out)

def exportar(control,out,year,status_path=None):
    rows,bills=painel(control,out,year,status_path); w=openpyxl.Workbook()
    exceptions=[r for r in rows if 'Competência fora da planilha de controle' in r[7]]
    base_rows=[r for r in rows if r not in exceptions]
    s=w.active; s.title='Resumo executivo'
    s.append(['Relatório de gestão condominial','Valor'])
    s.append(['Gerado em',datetime.datetime.now().strftime('%d/%m/%Y %H:%M:%S')])
    s.append(['Ano analisado',year])
    s.append(['Total de competências',len(base_rows)])
    s.append(['Pagamentos confirmados',sum(r[3]=='Pago confirmado' for r in base_rows)])
    s.append(['Valor quitado',sum(r[2] or 0 for r in base_rows if r[3]=='Pago confirmado')])
    s.append(['Itens para revisão',sum(r[3]=='Revisar' or (bool(r[7]) and r[7]!='Quitado') for r in base_rows)])
    s.append(['Valor a pagar (revisar)',sum(r[2] or 0 for r in base_rows if r[3]=='Revisar')])
    s.append(['Sem boleto a verificar',sum(r[4]==0 and r[3] not in ('Pago confirmado','Não devido') for r in base_rows)])
    s.append(['Boletos importados fora do controle',len(exceptions)])
    s.append(['Total de acordos importados',len(bills)])

    s=w.create_sheet('Resumo mensal'); s.append(['Competência','Competências','Pagamentos confirmados','Itens para revisão','Sem boleto','Valor controle','Valor quitado','Valor a pagar','Boletos fora do controle','Valor fora do controle'])
    monthly={}
    for r in base_rows:
        item=monthly.setdefault(r[1],[0,0,0,0,0.0,0.0,0.0,0,0.0]); item[0]+=1; item[1]+=r[3]=='Pago confirmado'; item[2]+=r[3]=='Revisar' or (bool(r[7]) and r[7]!='Quitado'); item[3]+=r[4]==0 and r[3] not in ('Pago confirmado','Não devido'); item[4]+=r[2] or 0; item[5]+=r[2] or 0 if r[3]=='Pago confirmado' else 0; item[6]+=r[2] or 0 if r[3]=='Revisar' else 0
    for r in exceptions:
        item=monthly.setdefault(r[1],[0,0,0,0,0.0,0.0,0.0,0,0.0]); item[7]+=1; item[8]+=r[2] or 0
    for key in sorted(monthly): s.append([key,*monthly[key]])

    s=w.create_sheet('Controle mensal'); s.append(['Unidade','Competência','Valor controle','Situação','Qtd acordos','Responsável','Pago na origem','Alertas','Justificativa','Data decisão','Data entrega das chaves'])
    for r in base_rows + exceptions:s.append(r)
    s=w.create_sheet('Pendências'); s.append(['Unidade','Competência','Valor controle','Situação','Qtd acordos','Responsável','Pago na origem','Alertas','Justificativa','Data decisão','Data entrega das chaves'])
    for r in base_rows:
        if r[3] not in ('Pago confirmado','Não devido') or (r[7] and r[7]!='Quitado'): s.append(r)
    s=w.create_sheet('Alertas'); s.append(['Unidade','Competência','Situação','Alertas','Valor controle','Qtd acordos','Arquivo(s) relacionado(s)'])
    bill_files={u:[] for u,_,_,_,_,_,_ in bills}
    for _,u,_,_,_,arquivo,_ in bills: bill_files.setdefault(u,[]).append(Path(arquivo).name)
    for r in base_rows:
        if r[7] and r[7]!='Quitado': s.append([r[0],r[1],r[3],r[7],r[2],r[4],'; '.join(bill_files.get(r[0],[]))])
    s=w.create_sheet('Exceções fora do controle'); s.append(['Unidade','Competência','Valor do débito','Qtd acordos','Alertas','Data entrega das chaves'])
    for r in exceptions: s.append([r[0],r[1],r[2],r[4],r[7],r[10]])
    s=w.create_sheet('Histórico boletos');s.append(['ID','Unidade','Competências','Vencimento','Valor total acordo','Arquivo','Alertas']);
    for r in bills:s.append(r)
    s=w.create_sheet('Auditoria');s.append(['Unidade','Competência','Situação','Justificativa','Data']);c=db(out)
    for r in c.execute('SELECT * FROM auditoria ORDER BY data'):s.append(r)
    c.close()
    for s in w:
        s.freeze_panes='C2';s.auto_filter.ref=s.dimensions
        for x in s[1]:x.fill=PatternFill('solid',fgColor='17365D');x.font=Font(bold=True,color='FFFFFF')
        for col in s.columns:s.column_dimensions[get_column_letter(col[0].column)].width=min(75,max(15,max(len(str(x.value or '')) for x in col)+2))
    p=Path(out)/f'Gestao_{datetime.datetime.now():%Y%m%d_%H%M%S_%f}.xlsx';w.save(p);return p

def gui():
    root=tk.Tk();root.title('Gestão Condominial 3.2 | Livus Oriente');root.geometry('1100x720');root.columnconfigure(1,weight=1);root.rowconfigure(6,weight=1)
    (BASE/'Recebidos').mkdir(exist_ok=True); vs=[tk.StringVar(value=str(BASE/'Recebidos')),tk.StringVar(),tk.StringVar(value=str(BASE/'Resultados'))];year=tk.StringVar(value='2026'); filt=tk.StringVar(); info=tk.StringVar()
    for i,label in enumerate(['Pasta dos boletos','Planilha original','Pasta de histórico e resultados']):
        ttk.Label(root,text=label).grid(row=i,column=0,padx=8,pady=5,sticky='w');ttk.Entry(root,textvariable=vs[i]).grid(row=i,column=1,sticky='ew');ttk.Button(root,text='Selecionar',command=lambda i=i:vs[i].set((filedialog.askopenfilename(filetypes=[('Excel','*.xlsx')]) if i==1 else filedialog.askdirectory()) or vs[i].get())).grid(row=i,column=2)
    ttk.Label(root,text='Ano da planilha').grid(row=3,column=0);ttk.Entry(root,textvariable=year).grid(row=3,column=1,sticky='w');bar=ttk.Frame(root);bar.grid(row=4,column=0,columnspan=3,sticky='ew');ttk.Label(root,textvariable=info).grid(row=5,column=0,columnspan=3,sticky='w')
    frame=ttk.Frame(root);frame.grid(row=6,column=0,columnspan=3,sticky='nsew');frame.rowconfigure(0,weight=1);frame.columnconfigure(0,weight=1)
    tree=ttk.Treeview(frame,columns=('u','k','v','s','n','r','a'),show='headings',selectmode='browse');tree.grid(row=0,column=0,sticky='nsew');scroll=ttk.Scrollbar(frame,orient='vertical',command=tree.yview);scroll.grid(row=0,column=1,sticky='ns');tree.configure(yscrollcommand=scroll.set)
    for k,l,width in zip(tree['columns'],['Unidade','Competência','Valor controle','Situação','Acordos','Responsável','Alertas'],[80,100,110,180,65,110,330]):tree.heading(k,text=l);tree.column(k,width=width)
    def args():
        if not vs[1].get():raise ValueError('Selecione a planilha.')
        return vs[1].get(),vs[2].get(),int(year.get())
    def refresh():
        rows,bills=painel(*args());tree.delete(*tree.get_children());q=filt.get().lower();
        for u,k,v,s,n,r,p,a,nota,d,_delivery in rows:
            if q in ' '.join(map(str,(u,k,s,r,a))).lower():tree.insert('', 'end',values=(u,k,f'{v:.2f}' if v is not None else '',s,n,r,a))
        info.set(f'{len(bills)} acordos históricos | {len(rows)} competências | {sum(r[3]=="Pago confirmado" for r in rows)} pagamentos confirmados | {sum(r[4]==0 and r[3] not in ("Pago confirmado","Não devido") for r in rows)} sem boleto a verificar')
    def safe(fn):
        try:fn()
        except Exception as e:messagebox.showerror('Erro',str(e))
    def run():
        p,n=importar(vs[0].get(),*args());refresh();messagebox.showinfo('Importação',f'{n} novos boletos. Relatório: {p}')
    def mark():
        from tkinter import simpledialog
        sel=tree.selection()
        if not sel:raise ValueError('Selecione uma competência.')
        u,k,*_=tree.item(sel[0],'values');s=status.get();nota=simpledialog.askstring('Evidência',f'{u} / {k}: informe comprovante ou justificativa')
        if nota is None:return
        if messagebox.askyesno('Confirmar',f'Registrar {s} para {u} / {k}?'):
            decidir(vs[2].get(),u,k,s,nota);refresh()
    for label,fn in [('Importar boletos',run),('Atualizar painel',refresh),('Exportar relatório completo',lambda:messagebox.showinfo('Exportado',str(exportar(*args()))))]:ttk.Button(bar,text=label,command=lambda fn=fn:safe(fn)).pack(side='left',padx=4)
    def whatsapp():
        import subprocess, sys
        if not vs[0].get(): raise ValueError('Selecione a pasta dos boletos.')
        subprocess.Popen([sys.executable, str(BASE/'whatsapp.py'), vs[0].get(), '--out', vs[2].get()], creationflags=getattr(subprocess,'CREATE_NEW_CONSOLE',0))
    ttk.Button(bar,text='WhatsApp Web',command=lambda:safe(whatsapp)).pack(side='left',padx=4)
    ttk.Button(bar,text='Central de recebimento',command=lambda:safe(lambda:janela(root,vs[2].get(),vs[0].get(),lambda:safe(run)))).pack(side='left',padx=4)
    ttk.Entry(bar,textvariable=filt,width=18).pack(side='left');ttk.Button(bar,text='Filtrar',command=lambda:safe(refresh)).pack(side='left');bottom=ttk.Frame(root);bottom.grid(row=7,column=0,columnspan=3,pady=10);status=tk.StringVar(value='Pago confirmado');ttk.Combobox(bottom,textvariable=status,values=['Pago confirmado','Não devido','Em aberto confirmado','Revisar','Boleto recebido'],state='readonly').pack(side='left');ttk.Button(bottom,text='Registrar decisão na competência selecionada',command=lambda:safe(mark)).pack(side='left');root.mainloop()
if __name__=='__main__':gui()
