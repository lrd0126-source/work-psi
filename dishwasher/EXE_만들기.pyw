"""개발/허용된 Windows PC에서 독립 실행 파일을 만드는 선택 도구."""
import subprocess,sys,shutil,threading
from pathlib import Path
import tkinter as tk
from tkinter import messagebox
root=tk.Tk();root.withdraw();base=Path(__file__).resolve().parent
if messagebox.askyesno('EXE 만들기','PyInstaller와 pywin32를 설치한 뒤 EXE를 만들까요?\n인터넷이 가능한 Windows PC에서 실행하세요.'):
    def work():
        exe=Path(sys.executable).with_name('python.exe');logs=[]
        commands=[[str(exe),'-m','pip','install','--user','pyinstaller','pywin32'],[str(exe),'-m','PyInstaller','--noconfirm','--clean','--onefile','--windowed','--name','XF_PSI','--add-data','assets;assets','--hidden-import','win32timezone','XF_PSI_실행.pyw']]
        success=False
        try:
            for cmd in commands:
                r=subprocess.run(cmd,cwd=base,capture_output=True,text=True,creationflags=0x08000000);logs.extend([r.stdout,r.stderr])
                if r.returncode:raise RuntimeError('EXE 생성 실패. EXE_생성기록.txt를 확인하세요.')
            shutil.copy2(base/'XF_식세기PSI_양식.xlsx',base/'dist'/'XF_식세기PSI_양식.xlsx');shutil.copy2(base/'BOM_LIST1.xlsx',base/'dist'/'BOM_LIST1.xlsx');success=True
        except Exception as e:logs.append(str(e))
        (base/'EXE_생성기록.txt').write_text('\n'.join(logs),encoding='utf-8')
        root.after(0,lambda:(messagebox.showinfo('EXE 만들기','완료. dist 폴더의 EXE와 양식을 함께 사용하세요.' if success else '실패. EXE_생성기록.txt를 확인하세요.'),root.destroy()))
    threading.Thread(target=work,daemon=True).start();root.mainloop()
