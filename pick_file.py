import sys
import tkinter as tk
from tkinter import filedialog
sys.stdout.reconfigure(encoding='utf-8')
root=tk.Tk();root.withdraw();root.attributes('-topmost',True)
try:
    types=[('Excel 模板','*.xlsx')] if len(sys.argv)>1 and sys.argv[1]=='template' else [('综合表','*.zip *.xlsx')]
    print(filedialog.askopenfilename(parent=root,title='选择本机文件（不会上传）',filetypes=types))
finally:root.destroy()
