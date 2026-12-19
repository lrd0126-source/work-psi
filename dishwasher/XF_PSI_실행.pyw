import tkinter as tk
from tkinter import messagebox
import traceback
try:
    from xf_app import main
    main()
except Exception:
    root=tk.Tk();root.withdraw()
    messagebox.showerror('XF PSI 실행 오류',traceback.format_exc())
