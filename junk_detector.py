import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import os
import pandas as pd
from docx import Document

# Junk detection logic
import re

def detect_bibliography_junk(text):
    issues = []
    if not text or not isinstance(text, str):
        return issues

    # Only flag patterns like: . K . K, . R . R, . M . A . R . S, . M . M . A . R . A, . A . M
    # Require >5 repetitions for all formats
    pattern = r'(?:\.[ ]?[A-Z][ ]?){6,}'  # At least 6 dot-letter groups (so >5)
    matches = re.findall(pattern, text)
    for match in matches:
        letters = re.findall(r'[A-Z]', match)
        if len(letters) > 5:
            if len(set(letters)) == 1:
                issues.append(f"Letter repeats >5 times; Multi-token pattern repeats >5 times: {match.strip()}")
            elif len(set(letters)) > 1:
                issues.append(f"Multi-token pattern repeats >5 times: {match.strip()}")
    return issues

def get_last_n_pages(docx_path, n=3):
    try:
        doc = Document(docx_path)
        paragraphs = [p.text for p in doc.paragraphs if p.text.strip()]
        # Approximate: split into n equal parts, take last n
        if len(paragraphs) < n:
            return '\n'.join(paragraphs)
        per_page = max(1, len(paragraphs)//n)
        return '\n'.join(paragraphs[-per_page*n:])
    except Exception as e:
        return ''

class JunkDetectorApp:
    def __init__(self, root):
        self.root = root
        self.root.title('DOCX Bibliography Junk Detector')
        self.files = []
        self.results = []
        self.create_widgets()

    def create_widgets(self):
        frm = ttk.Frame(self.root, padding=10)
        frm.pack(fill='both', expand=True)

        self.upload_btn = ttk.Button(frm, text='Upload DOCX Files', command=self.upload_files)
        self.upload_btn.grid(row=0, column=0, sticky='ew')
        self.file_count_lbl = ttk.Label(frm, text='Files: 0')
        self.file_count_lbl.grid(row=0, column=1, sticky='w', padx=10)

        self.run_btn = ttk.Button(frm, text='Run', command=self.run_detection, state='disabled')
        self.run_btn.grid(row=1, column=0, sticky='ew', pady=10)
        self.progress_lbl = ttk.Label(frm, text='')
        self.progress_lbl.grid(row=1, column=1, sticky='w', padx=10)

        self.preview_btn = ttk.Button(frm, text='Preview CSV', command=self.preview_csv, state='disabled')
        self.preview_btn.grid(row=2, column=0, sticky='ew')
        self.save_btn = ttk.Button(frm, text='Save CSV', command=self.save_csv, state='disabled')
        self.save_btn.grid(row=2, column=1, sticky='ew')

    def upload_files(self):
        files = filedialog.askopenfilenames(filetypes=[('DOCX files', '*.docx')])
        if files:
            self.files = list(files)
            self.file_count_lbl.config(text=f'Files: {len(self.files)}')
            self.run_btn.config(state='normal')
            self.results = []
            self.progress_lbl.config(text='')
            self.preview_btn.config(state='disabled')
            self.save_btn.config(state='disabled')

    def run_detection(self):
        self.results = []
        total = len(self.files)
        for idx, file in enumerate(self.files, 1):
            self.progress_lbl.config(text=f'Processing {idx}/{total}')
            self.root.update_idletasks()
            text = get_last_n_pages(file, 3)
            issues = detect_bibliography_junk(text)
            if issues:
                self.results.append({'file': os.path.basename(file), 'issue': "; ".join(issues)})
        self.progress_lbl.config(text=f'Completed. {len(self.results)} issues found.')
        if self.results:
            self.preview_btn.config(state='normal')
            self.save_btn.config(state='normal')
        else:
            self.preview_btn.config(state='disabled')
            self.save_btn.config(state='disabled')

    def preview_csv(self):
        if not self.results:
            messagebox.showinfo('No Issues', 'No issues found.')
            return
        top = tk.Toplevel(self.root)
        top.title('CSV Preview')
        tree = ttk.Treeview(top, columns=('file', 'issue'), show='headings')
        tree.heading('file', text='File Name')
        tree.heading('issue', text='Issue')
        for row in self.results:
            tree.insert('', 'end', values=(row['file'], row['issue']))
        tree.pack(fill='both', expand=True)

    def save_csv(self):
        if not self.results:
            return
        path = filedialog.asksaveasfilename(defaultextension='.csv', filetypes=[('CSV files', '*.csv')])
        if path:
            df = pd.DataFrame(self.results)
            df.to_csv(path, index=False)
            messagebox.showinfo('Saved', f'CSV saved to {path}')

if __name__ == '__main__':
    root = tk.Tk()
    app = JunkDetectorApp(root)
    root.mainloop()
