"""Launch the desktop app or run a batch from the command line."""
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
    root.geometry('860x590')
    root.minsize(720, 520)

    style = ttk.Style(root)
    if 'vista' in style.theme_names():
        style.theme_use('vista')

    panel = ttk.Frame(root, padding=(28, 24))
    panel.pack(fill='both', expand=True)
    panel.columnconfigure(1, weight=1)

    ttk.Label(panel, text='Excel Combiner', font=('Segoe UI', 24, 'bold')).grid(
        row=0, column=0, columnspan=3, sticky='w'
    )
    ttk.Label(
        panel,
        text='Merge the first worksheet from multiple workbooks using a template column order.',
        wraplength=760,
    ).grid(row=1, column=0, columnspan=3, sticky='w', pady=(5, 22))

    fields = {
        'input': tk.StringVar(),
        'template': tk.StringVar(),
        'output': tk.StringVar(),
    }
    rows = [
        ('input', 'Input folder', 'Folder containing source XLSX files'),
        ('template', 'Template XLSX', 'Workbook that defines the output headers and order'),
        ('output', 'Output XLSX', 'Where the combined workbook will be saved'),
    ]

    def browse(kind):
        if kind == 'input':
            selected = filedialog.askdirectory(title='Choose folder containing source workbooks')
        elif kind == 'template':
            selected = filedialog.askopenfilename(
                title='Choose template workbook', filetypes=[('Excel workbooks', '*.xlsx')]
            )
        else:
            selected = filedialog.asksaveasfilename(
                title='Save combined workbook', defaultextension='.xlsx',
                filetypes=[('Excel workbook', '*.xlsx')],
            )
        if selected:
            fields[kind].set(selected)

    for index, (kind, label, hint) in enumerate(rows):
        row_number = 2 + index * 2
        ttk.Label(panel, text=label, font=('Segoe UI', 10, 'bold')).grid(
            row=row_number, column=0, sticky='w', pady=(8, 2)
        )
        ttk.Entry(panel, textvariable=fields[kind]).grid(
            row=row_number, column=1, sticky='ew', padx=12, pady=(8, 2), ipady=5
        )
        ttk.Button(panel, text='Browse…', command=lambda k=kind: browse(k)).grid(
            row=row_number, column=2, sticky='ew', pady=(8, 2)
        )
        ttk.Label(panel, text=hint, foreground='#66736c').grid(
            row=row_number + 1, column=1, sticky='w', padx=12
        )

    overwrite = tk.BooleanVar(value=False)
    ttk.Checkbutton(panel, text='Replace the output file if it already exists', variable=overwrite).grid(
        row=8, column=0, columnspan=3, sticky='w', pady=(20, 10)
    )

    events = queue.Queue()
    worker = None
    closing = False
    status = tk.StringVar(value='Ready. Choose an input folder, a template and an output path.')
    progress = ttk.Progressbar(panel, mode='determinate', maximum=100)
    progress.grid(row=10, column=0, columnspan=3, sticky='ew', pady=(18, 8))
    ttk.Label(panel, textvariable=status, wraplength=760).grid(
        row=11, column=0, columnspan=3, sticky='w'
    )

    log = tk.Text(panel, height=7, wrap='word', state='disabled', relief='solid', borderwidth=1)
    log.grid(row=12, column=0, columnspan=3, sticky='nsew', pady=(12, 0))
    panel.rowconfigure(12, weight=1)

    def append_log(message):
        log.configure(state='normal')
        log.insert('end', message + '\n')
        log.see('end')
        log.configure(state='disabled')

    def start():
        nonlocal worker
        if worker is not None and worker.is_alive():
            return
        paths = {kind: value.get().strip() for kind, value in fields.items()}
        if not all(paths.values()):
            messagebox.showerror('Missing information', 'Choose the input folder, template XLSX and output XLSX.')
            return
        if not Path(paths['input']).is_dir():
            messagebox.showerror('Invalid input folder', 'The selected input folder does not exist.')
            return
        if not Path(paths['template']).is_file():
            messagebox.showerror('Invalid template', 'The selected template file does not exist.')
            return
        if Path(paths['output']).suffix.lower() != '.xlsx':
            messagebox.showerror('Invalid output', 'The output filename must end in .xlsx.')
            return
        exists = Path(paths['output']).exists()
        if exists and not overwrite.get():
            messagebox.showerror(
                'Output already exists',
                'Choose a different output filename or enable the replace option.',
            )
            return
        if exists and overwrite.get() and not messagebox.askyesno(
            'Confirm replacement', f'Replace this existing workbook?\n\n{paths["output"]}'
        ):
            return
        replace_existing = overwrite.get()

        run_button.configure(state='disabled')
        progress.configure(value=0, maximum=100)
        status.set('Validating workbooks…')
        append_log('Starting a new merge.')

        def work():
            try:
                result = combine(
                    paths['input'], paths['template'], paths['output'],
                    overwrite=replace_existing,
                    progress=lambda current, total, filename: events.put(
                        ('progress', (current, total, filename))
                    ),
                )
                logging.info('Combined: %s', result)
                events.put(('done', result))
            except Exception as exc:
                logging.exception('Combination failed')
                events.put(('error', str(exc)))

        worker = threading.Thread(target=work, daemon=False)
        worker.start()

    run_button = ttk.Button(panel, text='Validate and combine', command=start)
    run_button.grid(row=9, column=0, columnspan=3, sticky='w', pady=(8, 0), ipadx=14, ipady=5)

    def poll():
        while not events.empty():
            kind, value = events.get_nowait()
            if kind == 'progress':
                current, total, filename = value
                progress.configure(maximum=total, value=current)
                status.set(f'Processing file {current} of {total}: {filename}')
                append_log(f'Processed: {filename}')
            elif kind == 'done':
                run_button.configure(state='normal')
                status.set(f"Completed: {value['rows']:,} rows from {value['files']} files.")
                append_log(f"Saved {value['output']}")
                if not closing:
                    messagebox.showinfo(
                        'Merge complete',
                        f"Combined {value['rows']:,} data rows from {value['files']} workbooks.\n\n{value['output']}",
                    )
            else:
                run_button.configure(state='normal')
                status.set('The merge failed. The destination was not partially written.')
                append_log('ERROR: ' + value)
                if not closing:
                    messagebox.showerror('Could not combine workbooks', value)
        if closing and (worker is None or not worker.is_alive()):
            root.destroy()
            return
        root.after(100, poll)

    def close():
        nonlocal closing
        if worker is not None and worker.is_alive():
            if not messagebox.askyesno(
                'Operation in progress',
                'The merge cannot be cancelled safely. Wait for it to finish and then close?',
            ):
                return
            closing = True
            run_button.configure(state='disabled')
            status.set('Finishing the current merge before closing…')
        else:
            root.destroy()

    root.protocol('WM_DELETE_WINDOW', close)
    poll()
    root.mainloop()


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--input-dir')
    parser.add_argument('--template')
    parser.add_argument('--output')
    parser.add_argument('--overwrite', action='store_true')
    parser.add_argument('--log', default='excel_combiner.log')
    args = parser.parse_args()
    logging.basicConfig(
        filename=args.log, level=logging.INFO,
        format='%(asctime)s %(levelname)s %(message)s',
    )
    paths = [args.input_dir, args.template, args.output]
    if any(paths) and not all(paths):
        parser.error('Provide --input-dir, --template and --output together.')
    try:
        if all(paths):
            result = combine(*paths, overwrite=args.overwrite)
            logging.info('Combined: %s', result)
            print(f"Saved {result['rows']:,} rows from {result['files']} files to {result['output']}")
        else:
            gui()
        return 0
    except Exception as exc:
        logging.exception('Failed')
        print(f'Error: {exc}')
        return 1


if __name__ == '__main__':
    raise SystemExit(main())
