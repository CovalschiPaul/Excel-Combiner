"""Launch the GUI or use --input-dir, --template and --output for a batch run."""
import argparse
import logging
from pathlib import Path
import queue
import threading
from excel_combiner_core import combine


def gui():
    import tkinter as tk
    from tkinter import ttk, filedialog, messagebox
    root = tk.Tk()
    root.title('Excel Combiner')
    root.geometry('800x420')
    root.minsize(640, 380)
    panel = ttk.Frame(root, padding=24)
    panel.pack(fill='both', expand=True)
    panel.columnconfigure(1, weight=1)
    ttk.Label(panel, text='Excel Combiner', font=('Segoe UI', 24, 'bold')).grid(row=0, column=0, columnspan=3, sticky='w')
    ttk.Label(panel, text='Merge first-sheet values with validated headers. Originals stay untouched.').grid(row=1, column=0, columnspan=3, pady=15, sticky='w')
    fields = []
    for row, label in enumerate(['Input folder', 'Template XLSX', 'Output XLSX'], 2):
        var = tk.StringVar()
        fields.append(var)
        ttk.Label(panel, text=label).grid(row=row, column=0, pady=10, sticky='w')
        ttk.Entry(panel, textvariable=var).grid(row=row, column=1, sticky='ew', padx=12)
        def browse(v=var, index=row):
            if index == 2:
                path = filedialog.askdirectory()
            elif index == 3:
                path = filedialog.askopenfilename(filetypes=[('Excel', '*.xlsx')])
            else:
                path = filedialog.asksaveasfilename(defaultextension='.xlsx', filetypes=[('Excel', '*.xlsx')])
            if path:
                v.set(path)
        ttk.Button(panel, text='Browse', command=browse).grid(row=row, column=2)
    events = queue.Queue()
    worker = None
    closing = False
    status = tk.StringVar(value='Ready. Headers match ignoring case and surrounding/repeated spaces.')
    bar = ttk.Progressbar(panel)
    bar.grid(row=6, column=0, columnspan=3, sticky='ew', pady=15)
    ttk.Label(panel, textvariable=status, wraplength=700).grid(row=7, column=0, columnspan=3, sticky='w')
    def start():
        nonlocal worker
        paths = [v.get().strip() for v in fields]
        if not all(paths):
            messagebox.showerror('Missing paths', 'Choose the input folder, template and output.')
            return
        overwrite = Path(paths[2]).exists()
        if overwrite and not messagebox.askyesno('Replace output?', f'Replace {paths[2]}? It will be excluded from the inputs.'):
            return
        button.configure(state='disabled')
        status.set('Validating and combining…')
        def work():
            try:
                result = combine(*paths, overwrite=overwrite, progress=lambda i,n,f: events.put(('progress',(i,n,f))))
                logging.info('Combined: %s', result)
                events.put(('done',result))
            except Exception as exc:
                logging.exception('Combination failed')
                events.put(('error',str(exc)))
        worker = threading.Thread(target=work, daemon=False)
        worker.start()
    button = ttk.Button(panel, text='Combine files', command=start)
    button.grid(row=5, column=0, columnspan=3, sticky='w', pady=10)
    def poll():
        while not events.empty():
            kind, value = events.get_nowait()
            if kind == 'progress':
                i,n,f = value
                bar.configure(maximum=n, value=i)
                status.set(f'{i}/{n}: {f}')
            else:
                button.configure(state='normal')
                if kind == 'done':
                    status.set(f"Saved {value['rows']} rows from {value['files']} files: {value['output']}")
                else:
                    status.set('Failed. No new output was written; see the error details.')
                    if not closing:
                        messagebox.showerror('Combination failed',value)
        if closing and (worker is None or not worker.is_alive()):
            root.destroy()
            return
        root.after(100,poll)
    def close():
        nonlocal closing
        closing = True
        button.configure(state='disabled')
        status.set('Waiting for the current operation to finish before closing…')
    root.protocol('WM_DELETE_WINDOW',close)
    poll()
    root.mainloop()


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--input-dir')
    parser.add_argument('--template')
    parser.add_argument('--output')
    parser.add_argument('--overwrite',action='store_true')
    parser.add_argument('--log',default='excel_combiner.log')
    args = parser.parse_args()
    logging.basicConfig(filename=args.log,level=logging.INFO,format='%(asctime)s %(levelname)s %(message)s')
    paths = [args.input_dir,args.template,args.output]
    if any(paths) and not all(paths):
        parser.error('Provide --input-dir, --template and --output together.')
    try:
        if all(paths):
            result = combine(*paths,overwrite=args.overwrite)
            logging.info('Combined: %s',result)
            print(f"Saved {result['rows']} rows from {result['files']} files to {result['output']}")
        else:
            gui()
        return 0
    except Exception as exc:
        logging.exception('Failed')
        print(f'Error: {exc}')
        return 1


if __name__ == '__main__':
    raise SystemExit(main())
