"""Local Windows desktop app. No PowerShell, macros or network calls."""
import csv
from datetime import date, datetime
import os
from pathlib import Path
import queue
import re
import sys
import threading
import traceback
import uuid
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from rules import SHEETS, GREEN, BLUE, ORANGE, process, source_records
from theme import setup as setup_theme, header as theme_header
from file_settings import (display_path, load_settings, save_settings, discover, output_name,
                           plan_matches, discover_previous_psi, plan_list_filename, plan_list_matches)
from inventory import read_stock, apply_stock, FIELDS
from plan_list import read_plan_list, replace_original


class ExcelAdapter:
    def __init__(self, excel, book):
        self.excel, self.book = excel, book
        self.sheets = {name: book.Worksheets(name) for name in SHEETS}
        self.cached_rows = {}
        for name, sheet in self.sheets.items():
            if sheet.ProtectContents:
                raise ValueError(f'{name}: 보호된 시트입니다.')
            used = sheet.UsedRange
            last = int(used.Row + used.Rows.Count - 1)
            if last > 10000:
                raise ValueError(f'{name}: PSI 양식의 행 범위를 확인해주세요.')
            self.cached_rows[name] = sheet.Range(f'A1:R{last}').Value2

    def rows(self, name):
        return self.cached_rows[name]

    def clear_supply(self, name, row):
        cells = self.sheets[name].Range(f'D{row}:R{row}')
        cells.ClearContents()
        cells.Interior.Pattern = -4142

    def write_supply(self, name, row, col, qty, color):
        cell = self.sheets[name].Cells(row, col)
        cell.Value2 = float(qty)
        cell.Interior.Pattern = 1
        r, g, b = (int(color[i:i+2], 16) for i in (0, 2, 4))
        cell.Interior.Color = r + 256*g + 65536*b

    def calculate(self):
        self.excel.CalculateFull()

    def balances(self, name, row):
        return self.sheets[name].Range(f'D{row}:R{row}').Value2[0]

    def value(self, name, row, col):
        return self.sheets[name].Cells(row, col).Value2


def csv_report(path, rows, fields):
    # Keep source notes literal when CSV is opened in Excel.
    def literal(value):
        if isinstance(value, str) and value.startswith(('=', '+', '-', '@', '\t', '\r')):
            return "'" + value
        return value
    with path.open('w', encoding='utf-8-sig', newline='') as f:
        writer = csv.DictWriter(f, fieldnames=fields)
        writer.writeheader()
        writer.writerows({k: literal(v) for k, v in row.items()} for row in rows)


def run(source, s7, template, out_root, day, plan_path, log):
    try:
        import pythoncom
        import win32com.client
    except ImportError as exc:
        raise RuntimeError('Excel 연결 모듈이 없습니다. 사용방법.txt의 최초 준비 절차로 pywin32를 설치해주세요.') from exc
    source, s7, template, out_root = (Path(p).resolve() for p in (source,s7,template,out_root))
    plan_file=Path(plan_path).resolve() if plan_path else None
    if plan_file is None or not plan_list_matches(plan_file, day) or not plan_file.is_file():
        raise ValueError(f'기초파일을 선택해주세요: {plan_list_filename(day)}')
    inputs=(source,s7,template,plan_file)
    if not all(p.is_file() for p in inputs) or len(set(inputs))!=len(inputs):
        raise ValueError('S2, S7, PSI 파일과 PLAN_LIST 기초파일을 각각 선택해주세요.')
    if not plan_matches(source,day,'source') or not plan_matches(s7,day,'s7') or template.suffix.lower()!='.xlsx':
        raise ValueError(f'기준일에 맞는 {day:%m%d}-s2, {day:%m%d}s7 및 PSI .xlsx를 선택해주세요.')
    folder = out_root / (day.strftime('%Y%m%d') + '_' + datetime.now().strftime('%H%M%S') + '_' + uuid.uuid4().hex[:6])
    excel = sb = pb = adapter = None
    original_hashes = None
    pythoncom.CoInitialize()
    try:
        import hashlib
        original_hashes = [hashlib.sha256(p.read_bytes()).hexdigest() for p in inputs]
        log('Excel에서 S2·S7·PSI 파일을 읽고 있습니다.')
        excel = win32com.client.DispatchEx('Excel.Application')
        excel.Visible = False
        excel.DisplayAlerts = False
        excel.EnableEvents = False
        excel.AskToUpdateLinks = False
        excel.AutomationSecurity = 3
        # UpdateLinks=0, ReadOnly=True. Source workbooks are never saved.
        def load_plan(path):
            wb=excel.Workbooks.Open(str(path),0,True)
            try:
                if wb.Worksheets.Count != 1:
                    raise ValueError(f'{path.name}: 계획 시트가 여러 개입니다.')
                sh=wb.Worksheets(1)
                if str(sh.Cells(1,5).Value2).strip().upper()!='P/NO':
                    raise ValueError(f'{path.name}: E열 P/NO 헤더를 찾지 못했습니다.')
                last=int(sh.Cells(sh.Rows.Count,5).End(-4162).Row)
                if last<2:
                    raise ValueError(f'{path.name}: 계획 데이터가 없습니다.')
                return sh.Range(f'A1:W{last}').Value2
            finally:
                wb.Close(False)
        s2_rows=load_plan(source)
        s7_rows=load_plan(s7)
        records=source_records(s2_rows)
        for part, entries in source_records(s7_rows).items():
            records.setdefault(part, []).extend(entries)
        stock_s2=read_stock(s2_rows)
        stock_s7=read_stock(s7_rows)
        if not all(stock[0] for stock in (stock_s2,stock_s7)):
            raise ValueError('S7 또는 S2에서 숫자로 된 W열 재고를 찾지 못했습니다.')
        plan=read_plan_list(plan_file,day)
        log(f"PLAN_LIST 전체 복사: {len(plan)-2}개 데이터 행 ({plan_file.name})")
        pb = excel.Workbooks.Open(str(template), 0, True)
        if pb.Date1904:
            raise ValueError('1904 날짜 체계 파일은 지원하지 않습니다.')
        excel.Calculation = -4135
        replace_original(pb,plan)
        excel.CalculateFull()
        inventory,verify_original=apply_stock(pb,stock_s7,stock_s2)
        applied=sum(r['처리'].startswith('반영') for r in inventory)
        if not applied:
            raise ValueError('PSI 원본 B열과 매칭되어 갱신할 재고 품번이 없습니다.')
        log(f'원본 재고에 W열 재고 {applied}품번 합산 / 보류 {len(inventory)-applied}품번')
        excel.CalculateFull()
        adapter = ExcelAdapter(excel, pb)
        writes, issues, counts = process(adapter, records, day, log)
        log('입력 수량 검증을 마쳤습니다. 결과를 저장합니다.')
        folder.mkdir(parents=True, exist_ok=False)
        output = folder / output_name(day)
        csv_report(folder / '재고반영내역.csv',inventory,FIELDS)
        csv_report(folder / '입력내역.csv', writes, ['시트','품번','원본행','구분','날짜','수량','셀'])
        csv_report(folder / '확인필요.csv', issues, ['시트','품번','원본행','수량','구분','입고일','사유'])
        excel.Calculation = -4105
        verify_original()
        pb.CheckCompatibility = False
        pb.SaveAs(str(output), 51)
        pb.Close(False); pb = None
        adapter = None
        if not output.is_file() or output.stat().st_size == 0:
            raise RuntimeError('결과 파일 저장을 확인하지 못했습니다.')
        hashes = [hashlib.sha256(p.read_bytes()).hexdigest() for p in inputs]
        if hashes != original_hashes:
            raise RuntimeError('작업 중 원본 파일 변경이 감지됐습니다. 다른 사용자의 수정 여부를 확인해주세요.')
        summary = (f'기준일: {day}\n생산계획서: {source}\n기준 PSI: {template}\n'
                   f'초록 {counts[GREEN]}칸 / 파랑 {counts[BLUE]}칸 / 주황 {counts[ORANGE]}칸\n'
                   f'입력내역 {len(writes)}건 / 확인필요 {len(issues)}건\n'
                   f'PLAN_LIST: {plan_file}\n'
                   f'S7: {s7}\n재고 갱신: {applied}품번 / 보류: {len(inventory)-applied}품번\n'
                   '확인필요.csv의 보류 항목은 새 공급수량에 입력하지 않았습니다.\n')
        (folder / '실행결과.txt').write_text(summary, encoding='utf-8-sig')
        return folder, counts, len(issues)
    except Exception:
        if folder.exists():
            (folder / '실행실패_사용전확인.txt').write_text(traceback.format_exc(), encoding='utf-8-sig')
        raise
    finally:
        adapter = None
        for book in (pb, sb):
            if book is not None:
                try: book.Close(False)
                except Exception: pass
        pb = sb = None
        if excel is not None:
            try: excel.Quit()
            except Exception: pass
        excel = None
        import gc
        gc.collect()
        pythoncom.CoUninitialize()


class App:
    def __init__(self, root):
        self.root, self.events, self.busy, self.result = root, queue.Queue(), False, None
        root.title('SL전자 PSI 자동작성 v2.6 · STK_DFZ 기초파일')
        root.geometry('900x910')
        root.minsize(820, 720)
        setup_theme(root)
        root.protocol('WM_DELETE_WINDOW', self.close)
        frame = ttk.Frame(root, padding=20)
        frame.pack(fill='both', expand=True)
        theme_header(frame)
        ttk.Label(frame, text='01  파일 준비', font=('맑은 고딕',12,'bold')).pack(anchor='w', pady=(0,8))
        today = date.today()
        desktop = Path.home() / 'Desktop'
        # Resolve redirected Desktop where available, without altering settings.
        if sys.platform == 'win32':
            import ctypes
            buf = ctypes.create_unicode_buffer(1024)
            if ctypes.windll.shell32.SHGetFolderPathW(None, 0x10, None, 0, buf) == 0:
                desktop = Path(buf.value)
        self.desktop = desktop
        self.saved = load_settings()
        psi_dir = Path(display_path(self.saved.get('psi_dir', desktop / 'PSI')))
        self.day = tk.StringVar(value=today.isoformat())
        self.source = tk.StringVar()
        self.s7 = tk.StringVar()
        self.plan = tk.StringVar()
        self.template = tk.StringVar()
        self.output = tk.StringVar(value=display_path(self.saved.get('output_dir', psi_dir / '자동작성결과')))
        self.autofind()
        self.inputs = []
        form = ttk.Frame(frame); form.pack(fill='x')
        form.columnconfigure(1,weight=1)
        for idx,(title,var,mode) in enumerate([('기준일 (YYYY-MM-DD)',self.day,None),('생산계획서 S2',self.source,'source'),('재고 계획서 S7',self.s7,'s7'),('PSI 양식 (직전 자동 선택)',self.template,'psi'),('기초파일 (STK_DFZ)',self.plan,'plan'),('결과 저장 폴더',self.output,'folder')]):
            ttk.Label(form,text=title).grid(row=idx,column=0,sticky='w',padx=(0,12),pady=7)
            entry=ttk.Entry(form,textvariable=var); entry.grid(row=idx,column=1,sticky='ew',pady=7);self.inputs.append(entry)
            if mode:
                btn=ttk.Button(form,text='선택',command=lambda v=var,m=mode:self.choose(v,m));btn.grid(row=idx,column=2,padx=(8,0));self.inputs.append(btn)
        auto=ttk.Button(frame,text='당일 파일 자동 찾기',command=self.autofind);auto.pack(anchor='e',pady=(6,0));self.inputs.append(auto)
        self.day.trace_add('write',lambda *_: self.autofind())
        ttk.Label(frame,text='색상: 일반 선적·AIR 초록 / @@ 파랑 / 사내조립 주황').pack(anchor='w',pady=(14,5))
        ttk.Label(frame,text='STK_DFZ의 전체 표를 결과 파일의 원본 시트에 복사합니다.').pack(anchor='w')
        actions=ttk.Frame(frame);actions.pack(fill='x',pady=16)
        self.start=ttk.Button(actions,text='PSI 작성하기  →',style='Run.TButton',command=self.start_run);self.start.pack(side='left')
        self.open=ttk.Button(actions,text='결과 폴더 열기',command=self.open_result,state='disabled');self.open.pack(side='left',padx=10)
        self.status=tk.StringVar(value='파일을 확인한 후 실행해주세요.')
        ttk.Label(frame,textvariable=self.status).pack(anchor='w',pady=4)
        self.progress=ttk.Progressbar(frame,mode='indeterminate');self.progress.pack(fill='x',pady=(4,12))
        self.logbox=tk.Text(frame,height=8,font=('맑은 고딕',10),wrap='word',state='disabled',background='#FFFFFF',foreground='#393426',relief='flat',padx=14,pady=12,highlightthickness=1,highlightbackground='#E2D7BA')
        self.logbox.pack(fill='both',expand=True)
        root.after(100,self.poll)

    def autofind(self):
        try:
            day = date.fromisoformat(self.day.get().strip())
        except ValueError:
            return
        psi = self.saved.get('psi_dir', self.desktop / 'PSI')
        common = [psi, self.desktop, self.desktop / 'PSI']
        self.source.set(discover(day,[self.saved.get('source_dir',self.desktop),*common],'source'))
        self.s7.set(discover(day,[self.saved.get('s7_dir',self.desktop),self.saved.get('source_dir',self.desktop),*common],'s7'))
        self.template.set(discover_previous_psi(day, [psi, *common], self.output.get()))
        self.plan.set(discover(day,[self.saved.get('plan_dir') or Path.home() / 'Downloads',Path.home() / 'Downloads',*common],'plan'))
        if hasattr(self,'status'):
            if not self.plan.get():
                self.status.set(f'기초파일을 찾지 못했습니다: {plan_list_filename(day)}')
            elif self.source.get() and self.s7.get() and self.template.get():
                self.status.set('당일 파일과 직전 PSI 양식을 찾았습니다.')
            else:
                self.status.set('찾지 못한 파일은 선택해주세요. 선택한 폴더는 다음 실행에도 기억합니다.')

    def remember(self):
        for key,var,is_file in [('source_dir',self.source,True),('s7_dir',self.s7,True),('plan_dir',self.plan,True),('psi_dir',self.template,True),('output_dir',self.output,False)]:
            value=display_path(var.get())
            if value:
                self.saved[key]=display_path(Path(value).parent if is_file else value)
        try:
            save_settings(self.saved)
        except OSError as exc:
            if hasattr(self,'logbox'): self.append('폴더 설정 저장 실패: '+str(exc))

    def choose(self,var,mode):
        current=display_path(var.get())
        initial=Path(current) if mode=='folder' else Path(current).parent
        if not current or not initial.is_dir():
            initial=Path(self.saved.get({'source':'source_dir','s7':'s7_dir','plan':'plan_dir'}.get(mode,'psi_dir'), Path.home() / 'Downloads' if mode=='plan' else self.desktop))
        if mode=='folder':path=filedialog.askdirectory(parent=self.root,initialdir=str(initial))
        else:path=filedialog.askopenfilename(parent=self.root,initialdir=str(initial),filetypes=[('Excel','*.xls *.xlsx')] if mode in ('source','s7') else [('PLAN_LIST','*.xls')] if mode=='plan' else [('Excel','*.xlsx')])
        if path:
            if mode in ('source','s7') and not plan_matches(Path(path),date.fromisoformat(self.day.get().strip()),mode):
                messagebox.showerror('계획서 확인','기준일에 맞는 S2 또는 S7 계획서를 해당 칸에 선택해주세요.',parent=self.root)
                return
            if mode == 'plan':
                try:
                    day = date.fromisoformat(self.day.get().strip())
                except ValueError:
                    messagebox.showerror('날짜 확인', '기준일을 YYYY-MM-DD 형식으로 입력해주세요.', parent=self.root)
                    return
                if not plan_list_matches(Path(path), day):
                    messagebox.showerror('기초파일 확인', f'기초파일을 선택해주세요: {plan_list_filename(day)}', parent=self.root)
                    return
            var.set(display_path(path))
            self.remember()

    def append(self,text):
        self.logbox.configure(state='normal');self.logbox.insert('end',text+'\n');self.logbox.see('end');self.logbox.configure(state='disabled')

    def start_run(self):
        try:day=date.fromisoformat(self.day.get().strip())
        except ValueError:messagebox.showerror('날짜 확인','2026-09-29 형식으로 입력해주세요.');return
        for var in (self.source,self.s7,self.template,self.output): var.set(display_path(var.get()))
        args=(self.source.get(),self.s7.get(),self.template.get(),self.output.get(),day)
        if not all(args[:4]):messagebox.showerror('파일 확인','S2·S7·PSI 파일과 결과 폴더를 선택해주세요.');return
        plan_path=display_path(self.plan.get())
        if not plan_path or not plan_list_matches(Path(plan_path), day) or not Path(plan_path).is_file():
            messagebox.showerror('기초파일 확인', f'기초파일을 선택해주세요: {plan_list_filename(day)}', parent=self.root)
            return
        self.remember()
        self.busy=True;self.result=None
        self.progress.start(14)
        self.start.configure(state='disabled');self.open.configure(state='disabled')
        for item in self.inputs:item.configure(state='disabled')
        self.status.set('작성 중입니다. Excel 창을 조작하지 않아도 됩니다.')
        self.append(f'시작: {day}')
        def work():
            try:self.events.put(('done',run(*args,plan_path=plan_path,log=lambda t:self.events.put(('log',t)))))
            except Exception as exc:self.events.put(('error',str(exc)))
        threading.Thread(target=work,daemon=False).start()

    def poll(self):
        try:
            while True:
                kind,payload=self.events.get_nowait()
                if kind=='log':self.append(payload);continue
                self.busy=False;self.start.configure(state='normal')
                self.progress.stop()
                for item in self.inputs:item.configure(state='normal')
                if kind=='done':
                    folder,counts,issues=payload;self.result=folder;self.open.configure(state='normal')
                    text=f'완료: 초록 {counts[GREEN]}칸 / 파랑 {counts[BLUE]}칸 / 주황 {counts[ORANGE]}칸'
                    self.status.set(text);self.append(text);self.append(f'확인필요 {issues}건 — 확인필요.csv를 확인해주세요.');self.append(str(folder))
                else:
                    self.status.set('작업이 중단되었습니다. 오류를 확인해주세요.');self.append(payload)
                    messagebox.showerror('실행 오류',payload,parent=self.root)
        except queue.Empty:pass
        self.root.after(100,self.poll)

    def open_result(self):
        if self.result:os.startfile(str(self.result))

    def close(self):
        if self.busy:messagebox.showinfo('작성 중','파일 저장이 끝난 뒤 닫아주세요.');return
        self.root.destroy()


if __name__=='__main__':
    root=tk.Tk()
    if sys.platform!='win32':
        root.withdraw();messagebox.showerror('Windows 전용','이 프로그램은 Windows와 데스크톱 Excel이 필요합니다.');root.destroy()
    else:
        App(root);root.mainloop()
