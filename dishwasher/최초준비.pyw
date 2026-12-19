"""사용자가 직접 실행할 때에만 Excel 연결 모듈을 설치합니다."""
import subprocess,sys,threading
from pathlib import Path
import tkinter as tk
from tkinter import messagebox
root=tk.Tk();root.withdraw()
if messagebox.askyesno('최초 준비','Excel 연결에 필요한 pywin32를 설치할까요?\n최초 1회 인터넷 연결이 필요합니다.'):
    def work():
        exe=Path(sys.executable).with_name('python.exe')
        result=subprocess.run([str(exe),'-m','pip','install','--user','pywin32'],capture_output=True,text=True,creationflags=0x08000000)
        (Path(__file__).parent/'최초준비_기록.txt').write_text(result.stdout+'\n'+result.stderr,encoding='utf-8')
        root.after(0,lambda:(messagebox.showinfo('최초 준비','완료. XF_PSI_실행.pyw를 실행하세요.' if result.returncode==0 else '설치 실패. 최초준비_기록.txt를 확인하세요.'),root.destroy()))
    threading.Thread(target=work,daemon=True).start();root.mainloop()
