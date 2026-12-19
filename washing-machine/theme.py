"""Yellow desktop theme. Optional user-supplied mascot.png beside this file."""
import tkinter as tk
from tkinter import ttk
from pathlib import Path

BG = '#FFF9E8'
INK = '#29251E'
YELLOW = '#FFD83D'

def setup(root):
    root.configure(background=BG)
    style = ttk.Style(root)
    style.theme_use('clam')
    style.configure('.', font=('맑은 고딕', 10), background=BG, foreground=INK)
    style.configure('TFrame', background=BG)
    style.configure('TLabel', background=BG, foreground=INK)
    style.configure('TEntry', fieldbackground='#FFFFFF', padding=8, bordercolor='#D9CBA7')
    style.configure('TButton', padding=(15, 9), background='#FFF1AE', bordercolor='#D9CBA7')
    style.map('TButton', background=[('active', '#FFE477'), ('disabled', '#EEE9DD')],
              foreground=[('disabled', '#938B7B')])
    style.configure('Run.TButton', background=YELLOW, font=('맑은 고딕', 12, 'bold'), padding=(25, 12))
    style.map('Run.TButton', background=[('active', '#FFC914'), ('disabled', '#EEE9DD')])
    style.configure('Horizontal.TProgressbar', background='#F1BB00', troughcolor='#F0E7CB', borderwidth=0)

def header(parent):
    panel = tk.Frame(parent, background=INK, height=210)
    panel.pack(fill='x', pady=(0, 22))
    panel.pack_propagate(False)
    text = tk.Frame(panel, background=INK)
    text.pack(side='left', padx=24, pady=20)
    tk.Label(text, text='PIKACHU  /  YELLOW EDITION', background=INK,
             foreground=YELLOW, font=('맑은 고딕', 10, 'bold')).pack(anchor='w')
    tk.Label(text, text='PSI 자동작성', background=INK, foreground='white',
             font=('맑은 고딕', 25, 'bold')).pack(anchor='w', pady=(6, 3))
    tk.Label(text, text='오늘의 생산계획을 한 번에.', background=INK,
             foreground='#D8D2C2', font=('맑은 고딕', 11)).pack(anchor='w')
    image_path = Path(__file__).with_name('mascot.png')
    if image_path.exists():
        try:
            photo = tk.PhotoImage(file=str(image_path))
            scale = max(1, (max(photo.width(), photo.height()) + 189) // 190)
            photo = photo.subsample(scale)
            label = tk.Label(panel, image=photo, background=INK)
            label.image = photo
            label.pack(side='right', padx=22)
            return
        except tk.TclError:
            pass
    canvas = tk.Canvas(panel, width=130, height=130, background=INK, highlightthickness=0)
    canvas.pack(side='right', padx=22)
    canvas.create_oval(10, 10, 120, 120, fill=YELLOW, outline='')
    canvas.create_polygon(70, 24, 37, 70, 61, 70, 51, 108, 95, 56, 70, 56,
                          fill=INK, outline='')
