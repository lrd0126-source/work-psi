"""Windows Excel을 사용하는 XF 식세기 PSI 자동작성 GUI."""
import csv
import hashlib
import json
import os
from pathlib import Path, PureWindowsPath
import queue
import sys
import threading
import traceback
import uuid
from datetime import date, datetime
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from xf_core import prepare, col, MemoryBook, round_excel, template_blocks, plan_layout, choose_plan_sheet, PlanHeaderNotFound
from rules import process, source_records
from xf_settings import normalize_path, normalize_paths, load_settings, save_settings
from xf_plan_export import plan_part_numbers, export_plan_copy

BASE = Path(sys.executable if getattr(sys,'frozen',False) else __file__).resolve().parent

INPUT_LABELS = {'plan':'생산계획서', 'bom':'BOM_LIST', 's7':'S7 입고일정', 'template':'PSI 양식'}
BUNDLED_FILES = {'bom':'BOM_LIST1.xlsx', 'template':'XF_식세기PSI_양식.xlsx'}

def resolve_bundled_paths(paths, base=BASE):
    """Repair moved bundled defaults while preserving other user selections."""
    resolved = normalize_paths(paths,base)
    repairs = []
    for key, filename in BUNDLED_FILES.items():
        value = str(resolved.get(key) or '').strip()
        local = Path(base)/filename
        if (not value or (not Path(value).is_file() and
                          PureWindowsPath(value).name.casefold() == filename.casefold())) and local.is_file():
            resolved[key] = normalize_path(local,base)
            if value and value != str(local):
                repairs.append(f'{INPUT_LABELS[key]} 경로 복구: {resolved[key]}')
    return resolved, repairs

def validate_input_files(paths):
    sources = []
    missing = []
    for key, label in INPUT_LABELS.items():
        value = str(paths.get(key) or '').strip()
        p = Path(value).resolve() if value else None
        if p is None or not p.is_file():
            missing.append(f'{label}: {value or "파일 미선택"}')
        sources.append(p)
    if missing:
        raise ValueError('다음 입력 파일을 찾을 수 없습니다.\n\n'+'\n'.join(missing)+
                         '\n\n해당 항목의 [찾기]로 실제 파일을 다시 선택하세요.')
    duplicates = []
    keys = list(INPUT_LABELS)
    for i, p in enumerate(sources):
        for j in range(i):
            if p == sources[j]:
                duplicates.append(f'{INPUT_LABELS[keys[j]]} / {INPUT_LABELS[keys[i]]}: {p}')
    if duplicates:
        raise ValueError('서로 다른 입력 항목에 같은 파일이 선택되어 있습니다.\n\n'+'\n'.join(duplicates))
    return sources

def set_number_format(sheet, address, primary, fallback, log):
    """지역별 Excel 서식 차이는 표시 문제로 기록하고 계산을 중단하지 않습니다."""
    target=sheet.Range(address)
    failures=[]
    for prop,fmt in (('NumberFormat',primary),('NumberFormatLocal',primary),
                     ('NumberFormat',fallback),('NumberFormatLocal',fallback)):
        try:
            setattr(target,prop,fmt)
            return None
        except Exception as exc:
            failures.append(f'{prop}={fmt!r}: {exc}')
    location=f'{sheet.Name}!{address}'
    warning=f'{location}: 표시형식을 변경하지 못해 기존 양식의 표시형식을 유지합니다. 수량 계산은 계속합니다.'
    log(warning)
    log('서식 상세: '+' / '.join(failures))
    return warning

def csv_report(path, rows, fields):
    def literal(v):
        return "'"+v if isinstance(v,str) and v.startswith(('=','+','-','@','\t','\r')) else v
    with path.open('w',encoding='utf-8-sig',newline='') as f:
        w=csv.DictWriter(f,fieldnames=fields);w.writeheader()
        for row in rows:w.writerow({k:literal(row.get(k,'')) for k in fields})

def read_plan_book(book, log):
    candidates=[]
    for i in range(1,book.Worksheets.Count+1):
        sheet=book.Worksheets(i)
        used=sheet.UsedRange
        probe_col=min(1000,int(used.Column+used.Columns.Count-1))
        probe_row=min(50,int(used.Row+used.Rows.Count-1))
        try:layout=plan_layout(sheet.Range(sheet.Cells(1,1),sheet.Cells(max(1,probe_row),max(1,probe_col))).Value2)
        except PlanHeaderNotFound:continue
        candidates.append((sheet.Name,layout))
    name,layout=choose_plan_sheet(candidates)
    sheet=book.Worksheets(name)
    last=int(sheet.Cells(sheet.Rows.Count,layout['key']+1).End(-4162).Row)
    lastcol=max(int(sheet.Cells(r+1,sheet.Columns.Count).End(-4159).Column)
                for r in (layout['header'],layout['date_header']))
    if last>100000 or lastcol>1000:raise ValueError('생산계획서 데이터 범위가 비정상적으로 큽니다.')
    log(f'생산계획 자동 인식: {name} / {layout["name"]} / 항목 {layout["header"]+1}행 / 날짜 {layout["date_header"]+1}행')
    return sheet.Range(sheet.Cells(1,1),sheet.Cells(last,lastcol)).Value2,name

class ExcelAdapter:
    def __init__(self, excel, book):
        self.excel=excel; self.sheet=book.Worksheets('F1')
        last=int(self.sheet.UsedRange.Row+self.sheet.UsedRange.Rows.Count-1)
        self.grid=self.sheet.Range(f'A1:R{last}').Value2
    def rows(self,name): return self.grid
    def clear_supply(self,name,row):
        r=self.sheet.Range(f'D{row}:R{row}');r.ClearContents();r.Interior.Color=16777215
    def write_supply(self,name,row,c,qty,color):
        cell=self.sheet.Cells(row,c);cell.Value2=float(qty)
        rgb=[int(color[i:i+2],16) for i in (0,2,4)]
        cell.Interior.Color=rgb[0]+256*rgb[1]+65536*rgb[2]
    def calculate(self):self.excel.CalculateFull()
    def balances(self,name,row):return self.sheet.Range(f'D{row}:R{row}').Value2[0]
    def value(self,name,row,c):return self.sheet.Cells(row,c).Value2

def run(paths,day,log):
    paths, repairs = resolve_bundled_paths(paths)
    for message in repairs:log(message)
    sources = validate_input_files(paths)
    try:
        import pythoncom
        import win32com.client
    except ImportError as e:
        raise RuntimeError('Excel 연결 모듈이 없습니다. 압축을 푼 폴더의 최초준비.pyw를 실행하세요.') from e
    folder=Path(paths['output']).resolve()/(day.strftime('%Y%m%d')+'_'+datetime.now().strftime('%H%M%S')+'_'+uuid.uuid4().hex[:4])
    before=[hashlib.sha256(p.read_bytes()).hexdigest() for p in sources]
    excel=None;books=[];pb=None;adapter=None
    pythoncom.CoInitialize()
    try:
        excel=win32com.client.DispatchEx('Excel.Application')
        excel.Visible=False;excel.DisplayAlerts=False;excel.EnableEvents=False
        excel.AskToUpdateLinks=False;excel.AutomationSecurity=3
        def open_source(p):
            b=excel.Workbooks.Open(str(p),0,True);books.append(b)
            if b.Date1904:raise ValueError('1904 날짜 체계 파일은 지원하지 않습니다.')
            return b
        log('생산계획 · BOM · S7 파일을 읽습니다.')
        b=open_source(sources[0])
        plan,plan_sheet=read_plan_book(b,log)
        b=open_source(sources[1]);s=b.Worksheets(1)
        last=int(s.Cells(s.Rows.Count,5).End(-4162).Row)
        bom=s.Range(f'A1:E{last}').Value2
        annotation=plan_part_numbers(plan,bom)
        b=open_source(sources[2]);s=b.Worksheets('S7계획')
        last=int(s.Cells(s.Rows.Count,5).End(-4162).Row)
        s7=s.Range(f'A1:Y{last}').Value2
        for b in books:b.Close(False)
        books=[];b=s=None
        pb=open_source(sources[3]);sheet=pb.Worksheets('F1');src=pb.Worksheets('원본')
        if sheet.ProtectContents or src.ProtectContents:raise ValueError('PSI 시트 보호를 해제해주세요.')
        template_last=int(sheet.UsedRange.Row+sheet.UsedRange.Rows.Count-1)
        if template_last>10000:raise ValueError('PSI 양식의 행 범위를 확인하세요.')
        blocks=template_blocks(sheet.Range(f'A1:R{template_last}').Value2)
        parts=tuple(dict.fromkeys(p for p,_ in blocks))
        data=prepare(plan,bom,s7,day,blocks)
        log(f'양식 확인: {len(parts)}개 품번 / {len(blocks)}개 구간')
        log('PMS 매칭: '+', '.join(f'{p} {data["counts"][p]}행' for p in parts))
        if data['missing_parts']:log('BOM 미등록: '+', '.join(data['missing_parts'])+' — 해당 품번의 계획·과부족은 공란으로 둡니다.')
        if data['missing_stock_parts']:log('S7 미등록: '+', '.join(data['missing_stock_parts'])+' — 재고는 미확인, 과부족은 공란으로 두고 나머지 품번을 작성합니다.')
        excel.Calculation=-4135
        # 원본 탭은 이번 생산계획의 매칭 자료로 매번 새로 채웁니다.
        src.UsedRange.ClearContents()
        src.Range('A1:E1').Value2=(('LINE','P/NO','모델서픽스','Demand ID','계획서 행'),)
        src.Range('Q1').Value2='시작재고(부품)';src.Range('T1').Value2='일일 생산대수 (나누기 전)'
        format_warnings=[]
        def fmt(s,address,primary,fallback):
            warning=set_number_format(s,address,primary,fallback,log)
            if warning:format_warnings.append(warning)
        src.Range('T2:AH2').Value2=(tuple(data['dates']),)
        fmt(src,'T2:AH2','mm/dd','m/d')
        last=len(data['raw'])+2
        src.Range(f'A3:AH{last}').Value2=tuple(tuple(r) for r in data['raw'])
        for c,width in (('B',18),('C',29),('D',18),('Q',18)):src.Columns(c).ColumnWidth=width
        for p,r in blocks:
            sheet.Range(f'D{r-1}:R{r-1}').Formula=(tuple(f"='원본'!{col(c)}$2" for c in range(20,35)),)
            fmt(sheet,f'D{r-1}:R{r-1}','mm/dd','m/d')
            sheet.Cells(r,2).Formula=f"=SUMIF('원본'!$B$3:$B${last},A{r},'원본'!$Q$3:$Q${last})"
            sheet.Range(f'D{r}:R{r}').Formula=(tuple(f"=ROUND(SUMIF('원본'!$B$3:$B${last},$A{r},'원본'!{col(c)}$3:{col(c)}${last})/2,0)" for c in range(20,35)),)
            sheet.Range(f'D{r+5}:R{r+5}').Formula=(tuple(f'=ROUND(B{r}-D{r},0)' if i==0 else f'=ROUND({col(i+3)}{r+5}-{col(i+4)}{r}+SUM({col(i+3)}{r+1}:{col(i+3)}{r+4}),0)' for i in range(15)),)
            sheet.Cells(r+2,1).Value2='부품비율 50%'
            if p in data['missing_parts']:
                sheet.Range(f'D{r}:R{r}').Formula=(tuple('=""' for _ in range(15)),)
                sheet.Range(f'D{r+5}:R{r+5}').Formula=(tuple('=""' for _ in range(15)),)
                sheet.Cells(r+2,1).Value2='BOM 미등록'
            if p in data['missing_stock_parts']:
                sheet.Cells(r,2).Value2='미확인'
                sheet.Range(f'D{r+5}:R{r+5}').Formula=(tuple('=""' for _ in range(15)),)
                sheet.Cells(r+2,1).Value2='BOM·S7 미등록' if p in data['missing_parts'] else 'S7 재고 미확인'
            fmt(sheet,f'D{r}:R{r+5}','#,##0','0')
            fmt(sheet,f'D{r+1}:R{r+4}','#,##0','0')
            for i in range(15):
                from datetime import timedelta
                dow=(day+timedelta(days=i)).weekday()
                sheet.Cells(r-1,i+4).Font.Color=255 if dow==6 else 15773696 if dow==5 else 0
        sheet.PageSetup.PrintArea=f'$A$1:$R${max(r for _,r in blocks)+5}'
        excel.CalculateFull()
        adapter=ExcelAdapter(excel,pb)
        records=source_records(s7)
        writes,issues,counts=process(adapter,records,day,log)
        # Excel 결과와 별도 계산 결과의 과부족/입고 배치를 대조합니다.
        check=MemoryBook(data);expected_writes,_,_=process(check,records,day)
        if writes!=expected_writes:raise ValueError('Excel과 독립 계산의 입고 배치 결과가 다릅니다.')
        for p,r in blocks:
            if p in data['missing_parts'] or p in data['missing_stock_parts']:continue
            expected=check.balances('F1',r+5)
            actual=adapter.balances('F1',r+5)
            if any(not isinstance(x,(int,float)) or abs(x-y)>1e-7 for x,y in zip(actual,expected)):
                raise ValueError(f'{p} 과부족 수식 검증 실패')
        for p in data['missing_parts']:
            issues.append({'시트':'F1','품번':p,'구분':'BOM 미등록','사유':'선택한 새 BOM에 품번이 없어 계획수량·과부족을 계산하지 않았습니다. 기존 BOM은 사용하지 않습니다.'})
        for p in data['missing_stock_parts']:
            issues.append({'시트':'F1','품번':p,'구분':'S7 미등록','사유':'선택한 S7에 품번이 없어 재고를 미확인으로 표시하고 과부족을 비웠습니다. BOM과 생산계획이 있으면 계획수량은 작성합니다.'})
        folder.mkdir(parents=True,exist_ok=False)
        output=folder/f'XF_식세기PSI_{day:%Y%m%d}.xlsx'
        csv_report(folder/'입력내역.csv',writes,['시트','품번','원본행','구분','날짜','수량','셀'])
        csv_report(folder/'확인필요.csv',issues,['시트','품번','원본행','수량','구분','입고일','사유'])
        csv_report(folder/'생산계획_메모.csv',data['annotations'],['행','날짜','메모'])
        csv_report(folder/'BOM대상외.csv',[{'PMS':k,'행수':v} for k,v in data['ignored'].items()],['PMS','행수'])
        lines=[f'기준일: {day}, 표시기간 15일',f'생산계획 시트: {plan_sheet}, 형식: {data["plan_format"]}', '생산대수 그대로 저장 → PSI 계획수량은 날짜별 합계 /2 후 정수 반올림. 과부족도 정수 반올림.',
               '시작재고: S7 품번별 W 합계 + 첫 X. 선적은 K 입고일, 사내조립은 최초 부족 전 평일.',
               '과부족은 양식대로 전일 공급을 다음 날 반영합니다.',
               '일반 선적 초록 / @@ 파랑 / 사내조립 주황',
               f'입력 {len(writes)}건, 확인필요 {len(issues)}건. 확인필요.csv를 확인하세요.']
        for p in parts:
            if p in data['missing_parts']:
                lines.append(f'{p}: BOM 미등록 — 계획수량·과부족 계산 보류')
            else:
                stock_text='미확인 (S7 미등록, 과부족 계산 보류)' if p in data['missing_stock_parts'] else f'{data["stocks"][p]:g}'
                lines.append(f'{p}: 시작재고 {stock_text}, 생산대수 {sum(data["totals"][p]):g}, 부품소요 {sum(round_excel(q/2) for q in data["totals"][p]):g}')
        if format_warnings:lines.extend(['표시형식 확인사항:']+format_warnings)
        (folder/'실행결과.txt').write_text('\n'.join(lines),encoding='utf-8-sig')
        excel.Calculation=-4105;pb.CheckCompatibility=False
        pb.SaveAs(str(output),51)
        pb.Close(False);books=[];pb=None;adapter=sheet=src=None
        if not output.is_file():raise RuntimeError('결과 파일이 저장되지 않았습니다.')
        plan_output=folder/(sources[0].stem+'_PN작성'+sources[0].suffix)
        log('생산계획 PMS/모델서픽스 오른쪽에 P/N을 작성하고 있습니다.')
        csv_report(folder/'P_N매칭확인.csv',annotation['issues'],['행','PMS/모델서픽스','사유'])
        plan_issue=0
        try:
            pn_col=export_plan_copy(excel,sources[0],plan_output,plan_sheet,annotation,books,log)
        except Exception:
            plan_issue=1
            (folder/'P_N작성실패.txt').write_text(traceback.format_exc(),encoding='utf-8-sig')
            plan_result='PSI 저장 완료. P/N 사본을 저장하지 못했습니다. P_N작성실패.txt를 확인하세요.'
        else:
            plan_result=f'P/N 작성 완료: {plan_output.name} / {col(pn_col)}열'
        with (folder/'실행결과.txt').open('a',encoding='utf-8-sig') as f:
            f.write(f'\n{plan_result}\nP/N 매칭 {annotation["matched"]}행, BOM 미등록 {len(annotation["issues"])}행. P_N매칭확인.csv 참조.\n')
        log(plan_result)
        if before!=[hashlib.sha256(p.read_bytes()).hexdigest() for p in sources]:
            raise RuntimeError('실행 중 입력 파일 변경이 감지됐습니다.')
        return folder,len(issues)+len(annotation['issues'])+plan_issue
    except Exception:
        if folder.exists():(folder/'실행실패.txt').write_text(traceback.format_exc(),encoding='utf-8-sig')
        raise
    finally:
        adapter=None
        for b in books:
            try:b.Close(False)
            except Exception:pass
        books=[];pb=None
        if excel is not None:
            try:excel.Quit()
            except Exception:pass
        excel=None
        import gc
        gc.collect();pythoncom.CoUninitialize()

class App:
    def __init__(self,root):
        self.root=root;self.events=queue.Queue();self.result=None
        root.title('XF 식세기 PSI · 파이리 에디션 v1.9.2')
        root.geometry('1040x720');root.minsize(980,680);root.configure(bg='#FFF7ED')
        style=ttk.Style(root);style.theme_use('clam')
        style.configure('TFrame',background='#FFF7ED')
        style.configure('Card.TFrame',background='#FFFFFF')
        style.configure('TLabel',background='#FFF7ED',foreground='#38271F',font=('맑은 고딕',10))
        style.configure('Card.TLabel',background='#FFFFFF',foreground='#654B3C',font=('맑은 고딕',10))
        style.configure('TEntry',fieldbackground='#FFF9F3',foreground='#38271F',bordercolor='#EBD6C6',padding=8)
        style.configure('TButton',background='#FFE4CE',foreground='#773B1C',borderwidth=0,padding=(13,9),font=('맑은 고딕',10))
        style.map('TButton',background=[('active','#FFD0A7'),('disabled','#F1E8DF')],foreground=[('disabled','#B5A79C')])
        style.configure('Fire.TButton',background='#F47C2C',foreground='#FFFFFF',padding=(26,12),font=('맑은 고딕',11,'bold'))
        style.map('Fire.TButton',background=[('active','#DF6419'),('disabled','#D2AB8C')])
        style.configure('Fire.Horizontal.TProgressbar',background='#F47C2C',troughcolor='#F2E0D0',bordercolor='#FFF7ED',lightcolor='#F47C2C',darkcolor='#F47C2C')
        side=tk.Frame(root,bg='#45251B',width=245);side.pack(side='left',fill='y');side.pack_propagate(False)
        tk.Label(side,text='CHARMANDER',bg='#45251B',fg='#FFBC77',font=('Segoe UI',11,'bold')).pack(anchor='w',padx=24,pady=(28,6))
        tk.Label(side,text='파이리',bg='#45251B',fg='#FFF3DF',font=('맑은 고딕',27,'bold')).pack(anchor='w',padx=22)
        self.character_canvas=tk.Canvas(side,width=245,height=280,bg='#45251B',highlightthickness=0)
        self.character_canvas.pack(pady=(22,0))
        asset_root=Path(getattr(sys,'_MEIPASS',BASE))
        asset=asset_root/'assets'/'charmander.png'
        self.character=tk.PhotoImage(file=str(asset)).subsample(2,2)
        self.character_id=self.character_canvas.create_image(122,138,image=self.character)
        self.small_icon=tk.PhotoImage(file=str(asset)).subsample(8,8);root.iconphoto(True,self.small_icon)
        tk.Label(side,text='XF  /  생산계획',bg='#45251B',fg='#FFD9B8',font=('맑은 고딕',12,'bold')).pack(anchor='w',padx=24,pady=(18,10))
        tk.Label(side,text='PMS → BOM → 우리 품번\n계획수량 · 과부족 정수 반올림',bg='#45251B',fg='#D8B9A5',justify='left',font=('맑은 고딕',10),wraplength=210).pack(anchor='w',padx=24)
        tk.Label(side,text='LOCAL WORKSPACE  /  v1.9.2',bg='#45251B',fg='#AD8068',font=('Segoe UI',8)).pack(side='bottom',anchor='w',padx=24,pady=24)
        frame=ttk.Frame(root,padding=(26,22));frame.pack(side='left',fill='both',expand=True)
        ttk.Label(frame,text='XF 식세기 PSI',font=('맑은 고딕',22,'bold')).pack(anchor='w')
        ttk.Label(frame,text='생산계획과 입고일정을 한 번에 작성해요.',foreground='#9D7560').pack(anchor='w',pady=(5,17))
        config=load_settings(BASE)
        if Path(str(config.get('bom',''))).name.lower() in ('bom_list.xls','bom_list.xlsx'):
            config['bom']=str(BASE/'BOM_LIST1.xlsx')
        config, _ = resolve_bundled_paths(config)
        self.values={}
        form=ttk.Frame(frame,style='Card.TFrame',padding=16);form.pack(fill='x');form.columnconfigure(1,weight=1)
        items=[('plan','생산계획서'),('bom','BOM_LIST'),('s7','S7 입고일정'),('template','PSI 양식'),('output','저장 폴더')]
        defaults=normalize_paths({'bom':str(BASE/'BOM_LIST1.xlsx'),'template':str(BASE/'XF_식세기PSI_양식.xlsx'),'output':str(BASE/'결과')},BASE)
        for i,(key,label) in enumerate(items):
            self.values[key]=tk.StringVar(value=config.get(key,defaults.get(key,'')))
            ttk.Label(form,text=label,width=13,style='Card.TLabel').grid(row=i,column=0,sticky='w',pady=6)
            ttk.Entry(form,textvariable=self.values[key]).grid(row=i,column=1,sticky='ew',padx=(0,8))
            ttk.Button(form,text='찾기',command=lambda k=key:self.browse(k)).grid(row=i,column=2)
        self.day=tk.StringVar(value=date.today().isoformat())
        ttk.Label(form,text='기준일',style='Card.TLabel').grid(row=5,column=0,sticky='w',pady=(10,0))
        ttk.Entry(form,textvariable=self.day,width=16).grid(row=5,column=1,sticky='w',pady=(5,0))
        ttk.Label(frame,text='확정 선적  초록     @@ 요청  파랑     사내조립  주황',foreground='#8D6C57',font=('맑은 고딕',9)).pack(anchor='w',pady=(13,7))
        bar=ttk.Frame(frame);bar.pack(fill='x',pady=(0,10))
        self.start=ttk.Button(bar,text='PSI 작성하기',style='Fire.TButton',command=self.start_run);self.start.pack(side='left')
        self.openbtn=ttk.Button(bar,text='결과 폴더 열기',command=self.open_result,state='disabled');self.openbtn.pack(side='left',padx=8)
        self.progress=ttk.Progressbar(bar,style='Fire.Horizontal.TProgressbar',mode='indeterminate',length=90);self.progress.pack(side='right',fill='x',expand=True,padx=(8,0))
        self.status=tk.StringVar(value='파일을 선택하면 준비 완료!')
        ttk.Label(frame,textvariable=self.status,foreground='#9C653F',font=('맑은 고딕',9)).pack(anchor='w',pady=(0,5))
        self.log=tk.Text(frame,height=7,font=('맑은 고딕',9),wrap='word',state='disabled',bg='#FFFDFC',fg='#624735',relief='flat',highlightthickness=1,highlightbackground='#EBD6C6',padx=10,pady=8)
        self.log.pack(fill='both',expand=True)
        self.bob_phase=0
        self.animate_character()
        root.after(150,self.poll)
    def animate_character(self):
        import math
        self.bob_phase+=0.08
        self.character_canvas.coords(self.character_id,122,138+3*math.sin(self.bob_phase))
        self.root.after(70,self.animate_character)
    def browse(self,key):
        current=normalize_path(self.values[key].get(),BASE)
        initial=Path(current) if key=='output' else Path(current).parent
        options={'initialdir':str(initial)} if current and initial.is_dir() else {}
        p=filedialog.askdirectory(**options) if key=='output' else filedialog.askopenfilename(filetypes=[('Excel','*.xls *.xlsx *.xlsb *.xlsm'),('모든 파일','*.*')],**options)
        if p:
            self.values[key].set(normalize_path(p,BASE))
            self.remember_paths()
    def remember_paths(self):
        paths=normalize_paths({k:v.get() for k,v in self.values.items()},BASE)
        for key,value in paths.items():self.values[key].set(value)
        try:save_settings(paths,BASE)
        except OSError as exc:self.events.put(('log',str(exc)))
        return paths
    def start_run(self):
        try:d=date.fromisoformat(self.day.get().strip())
        except ValueError:messagebox.showerror('기준일 확인','예: 2026-10-15');return
        paths=normalize_paths({k:v.get() for k,v in self.values.items()},BASE)
        paths, repairs = resolve_bundled_paths(paths)
        for key,value in paths.items():self.values[key].set(value)
        for message in repairs:self.events.put(('log',message))
        try:save_settings(paths,BASE)
        except OSError as exc:self.events.put(('log',str(exc)))
        try:validate_input_files(paths)
        except ValueError as exc:
            messagebox.showerror('입력 파일 확인',str(exc));return
        if not paths.get('output'):messagebox.showerror('저장 폴더 확인','저장 폴더를 선택하세요.');return
        self.start.config(state='disabled');self.progress.start(12);self.status.set('파이리와 함께 작성 중…')
        def worker():
            try:self.events.put(('done',run(paths,d,lambda t:self.events.put(('log',t)))))
            except Exception:self.events.put(('error',traceback.format_exc()))
        threading.Thread(target=worker,daemon=True).start()
    def poll(self):
        while not self.events.empty():
            kind,value=self.events.get()
            if kind=='done':
                self.result,n=value;value=f'완료: {self.result}\n확인필요 {n}건 — 결과 폴더의 CSV를 확인하세요.'
                self.openbtn.config(state='normal');self.status.set('작성 완료! 결과 폴더를 확인해줘.')
            if kind in ('done','error'):self.start.config(state='normal');self.progress.stop()
            self.log.config(state='normal');self.log.insert('end',str(value)+'\n');self.log.see('end');self.log.config(state='disabled')
            if kind=='error':
                self.status.set('확인이 필요해. 아래 오류 내용을 확인해줘.')
                messagebox.showerror('작성 실패',str(value).splitlines()[-1])
        self.root.after(150,self.poll)
    def open_result(self):
        if self.result:os.startfile(self.result)

def main():
    root=tk.Tk();App(root);root.mainloop()

if __name__=='__main__':main()
