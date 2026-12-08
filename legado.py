import re, shutil, hashlib, unicodedata, datetime, csv
from pathlib import Path
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import fitz
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter
BASE=Path(__file__).resolve().parent
MONTHS='janeiro fevereiro março abril maio junho julho agosto setembro outubro novembro dezembro'.split()
def norm(s): return ''.join(c for c in unicodedata.normalize('NFD',str(s).lower()) if unicodedata.category(c)!='Mn')

def money(value):
    value=str(value).strip().replace('R$','').replace(' ','')
    if ',' in value: value=value.replace('.','').replace(',','.')
    return float(value)

def boleto_data(text, year):
    normalized=norm(text)
    units={a.upper()+str(int(b)) for a,b in re.findall(r'unidades?\s+([ab])\s*-\s*0*(\d+)',normalized)}
    if len(units)>1: raise ValueError('Mais de uma unidade no PDF')
    unit=next(iter(units), '')
    if not unit: raise ValueError('Unidade não identificada; preencher unidades.csv')
    if 'livus oriente' not in normalized: raise ValueError('Empreendimento não confirmado')

    comps=set()
    for month,year_text in re.findall(r'\b(0?[1-9]|1[0-2])\s*/\s*(\d{2}|\d{4})\b',text):
        full_year=int(year_text); full_year=2000+full_year if full_year<100 else full_year
        if full_year==year: comps.add((full_year,int(month)))
    normalized_months=[norm(m) for m in MONTHS]
    for month_name,year_text in re.findall(r'\b(janeiro|fevereiro|marco|abril|maio|junho|julho|agosto|setembro|outubro|novembro|dezembro)\s*[-/]\s*(\d{4})\b',normalized):
        comps.add((int(year_text),normalized_months.index(month_name)+1))
    if not comps: raise ValueError('Competências não identificadas')

    due_match=re.search(r'vencimento\s*(?:\n|:)\s*(\d{2}/\d{2}/\d{4})',normalized)
    dates=re.findall(r'\b\d{2}/\d{2}/\d{4}\b',text)
    due=due_match.group(1) if due_match else (max(dates,key=lambda d:datetime.datetime.strptime(d,'%d/%m/%Y')) if dates else '')
    value_match=re.search(r'\(=\)\s*valor\s+do\s+documento\s*(?:\n|:)\s*r?\$?\s*([\d.]+(?:,\d{2})?)',normalized)
    if not value_match:
        value_match=re.search(r'valor\s+do\s+documento\s*(?:\n|:)\s*r?\$?\s*([\d.]+(?:,\d{2})?)',normalized)
    if not value_match: raise ValueError('Valor do documento não identificado')
    return unit,sorted(comps),due,money(value_match.group(1))

def process(folder,control,out,year):
    folder,control,out=map(Path,(folder,control,out)); out.mkdir(parents=True,exist_ok=True)
    dest=out/'Boletos'; dest.mkdir(exist_ok=True)
    w=openpyxl.load_workbook(control,data_only=True); s=w['Taxa condominial']; rows=list(s.values); w.close()
    headers=[norm(x).strip() for x in rows[3]]; cols={i:headers.index(norm(m)) for i,m in enumerate(MONTHS,1) if norm(m) in headers}
    index={}
    for r in rows[4:]:
        if str(r[1]).strip().upper() in ('A','B') and str(r[2]).isdigit(): index.setdefault(str(r[1]).upper()+str(int(r[2])),[]).append(r)
    mapping={}; mp=folder/'unidades.csv'
    if mp.exists():
        with mp.open(encoding='utf-8-sig',newline='') as f:
            for r in csv.DictReader(f,delimiter=';'): mapping[r['arquivo'].strip()]=re.sub(r'[^A-Z0-9]','',r['unidade'].upper())
    report=openpyxl.Workbook(); sh=report.active; sh.title='Conciliação'; sh.append(['Arquivo original','Unidade','Competências boleto','Vencimento','Valor boleto','Valor controle','Diferença','Meses com valor no controle','Meses não cobertos neste boleto','Pago? (unidade)','Processo UAU','Situação','Arquivo salvo'])
    detail=report.create_sheet('Competências'); detail.append(['Unidade','Competência','Valor controle','Arquivo','Situação'])
    seen=set(); coverage=set(); count=0; total=0
    for p in sorted(folder.glob('*.pdf')):
        try:
            digest=hashlib.sha256(p.read_bytes()).hexdigest()
            with fitz.open(p) as doc: t='\n'.join(page.get_text(sort=True) for page in doc)
            n=norm(t); matches={a.upper()+str(int(b)) for a,b in re.findall(r'unidades?\s+([ab])\s*-\s*0*(\d+)',n)}
            manual=mapping.get(p.name); flags=[]
            u=next(iter(matches),manual)
            if not u: raise ValueError('Unidade não identificada; preencher unidades.csv')
            if manual and manual!=u: raise ValueError('Unidade da conversa diverge do PDF')
            detected_u,comps,due,value=boleto_data(t,year)
            if u!=detected_u: raise ValueError('Unidade da conversa diverge do PDF')
            if digest in seen: raise ValueError('PDF duplicado no lote')
            seen.add(digest); count+=1; total+=value
            if any((u,c) in coverage for c in comps): flags.append('Competência repetida no lote')
            coverage.update((u,c) for c in comps)
            rr=index.get(u,[]); r=rr[0] if len(rr)==1 else None
            if not r: flags.append('Unidade ausente ou duplicada no controle')
            recorded={m:r[i] for m,i in cols.items() if r and isinstance(r[i],(int,float)) and r[i]>0}
            amounts=[]
            for y,m in comps:
                v=recorded.get(m) if y==year else None; amounts.append(v); detail.append([u,f'{m:02}/{y}',v,p.name,'Localizado' if v is not None else 'Sem valor confirmado'])
            base=round(sum(amounts),2) if all(v is not None for v in amounts) else None
            diff=round(value-base,2) if base is not None else None
            if base is None: flags.append('Competência sem valor confirmado')
            elif diff: flags.append('Diferença de valor')
            if r and norm(r[15]).strip()=='pago': flags.append('Unidade marcada PAGO; conferir competência')
            label='_'.join(f'{y}-{m:02}' for y,m in comps); target=dest/f'{u} - {label} - {digest[:10]}.pdf'
            if not target.exists(): shutil.copy2(p,target)
            sh.append([p.name,u,label,due,value,base,diff,', '.join(f'{m:02}/{year}' for m in recorded),', '.join(f'{m:02}/{year}' for m in recorded if (year,m) not in comps),r[15] if r else None,r[14] if r else None,'; '.join(flags) or 'Conciliado - recebido',str(target)])
        except Exception as e: sh.append([p.name,None,None,None,None,None,None,None,None,None,None,'REVISAR: '+str(e),None])
    for sheet in report:
        sheet.freeze_panes='C2'; sheet.auto_filter.ref=sheet.dimensions
        for cell in sheet[1]: cell.fill=PatternFill('solid',fgColor='17365D'); cell.font=Font(color='FFFFFF',bold=True)
        for col in sheet.columns:
            sheet.column_dimensions[get_column_letter(col[0].column)].width=min(65,max(15,max(len(str(c.value or '')) for c in col)+2))
        for row in sheet.iter_rows(min_row=2):
            for c in row:
                if isinstance(c.value,(int,float)) and (sheet==sh and c.column in (5,6,7) or sheet==detail and c.column==3): c.number_format='#,##0.00'
    path=out/f'Conciliacao_{datetime.datetime.now():%Y%m%d_%H%M%S_%f}.xlsx'; report.save(path); return path,count,total

def gui():
    root=tk.Tk(); root.title('Gestão Condominial | Livus Oriente'); root.geometry('780x400'); root.columnconfigure(1,weight=1)
    ttk.Label(root,text='Gestão Condominial — Livus Oriente',font=('Segoe UI',20,'bold')).grid(row=0,column=0,columnspan=3,padx=20,pady=20,sticky='w')
    vars=[tk.StringVar(value=str(BASE/'Recebidos')),tk.StringVar(),tk.StringVar(value=str(BASE/'Resultados'))]; (BASE/'Recebidos').mkdir(exist_ok=True)
    for i,label in enumerate(['Pasta dos boletos','Planilha de controle','Pasta de resultados']):
        ttk.Label(root,text=label).grid(row=i+1,column=0,padx=12,pady=10,sticky='w'); ttk.Entry(root,textvariable=vars[i]).grid(row=i+1,column=1,sticky='ew'); ttk.Button(root,text='Selecionar',command=lambda i=i: vars[i].set((filedialog.askopenfilename(filetypes=[('Excel','*.xlsx')]) if i==1 else filedialog.askdirectory()) or vars[i].get())).grid(row=i+1,column=2,padx=12)
    year=tk.StringVar(value='2026'); ttk.Label(root,text='Ano da planilha').grid(row=4,column=0); ttk.Entry(root,textvariable=year,width=10).grid(row=4,column=1,sticky='w')
    status=tk.StringVar(value='A planilha original e os PDFs serão preservados.'); ttk.Label(root,textvariable=status,wraplength=720).grid(row=6,column=0,columnspan=3,pady=15)
    def run():
        try:
            p,n,v=process(*(x.get() for x in vars),int(year.get())); status.set(f'{n} PDFs lidos | Total R$ {v:,.2f}\n{p}'); messagebox.showinfo('Concluído','Relatório salvo em:\n'+str(p))
        except Exception as e: messagebox.showerror('Erro',str(e))
    ttk.Button(root,text='Processar boletos e gerar relatório',command=run).grid(row=5,column=0,columnspan=3,pady=20); root.mainloop()
if __name__=='__main__': gui()
