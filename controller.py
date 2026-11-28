import os
import queue
import subprocess
import sys
import threading
import tkinter as tk
from pathlib import Path
from tkinter import messagebox, scrolledtext, ttk

ROOT = Path(__file__).resolve().parent


class Controller(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title('Bongo product scraper')
        self.geometry('760x720')
        self.minsize(640, 600)
        self.process = None
        self.closing = False
        self.stop_file = ROOT / 'bongo_export' / '.stop-requested'
        self.messages = queue.Queue()
        self.mode = tk.StringVar(value='sitemap')
        self.start_at = tk.StringVar(value='1')
        self.limit = tk.StringVar(value='0')
        self.delay = tk.StringVar(value='1.5')
        self.download_images = tk.BooleanVar(value=True)
        self.variants = tk.BooleanVar(value=True)
        self.descriptions = tk.BooleanVar(value=True)
        self.headless = tk.BooleanVar(value=False)

        box = ttk.Frame(self, padding=14)
        box.pack(fill='both', expand=True)
        ttk.Label(box, text='Choose products', font=('Segoe UI', 13, 'bold')).pack(anchor='w')
        ttk.Radiobutton(box, text='All products from the sitemap', variable=self.mode, value='sitemap').pack(anchor='w')
        ttk.Radiobutton(box, text='Specific product URLs, one per line', variable=self.mode, value='urls').pack(anchor='w')
        self.urls = scrolledtext.ScrolledText(box, height=4, wrap='word')
        self.urls.pack(fill='x', pady=(4, 10))
        nav = ttk.Frame(box)
        nav.pack(fill='x')
        for label, variable in [('Start at product #', self.start_at), ('Product limit (0 = all)', self.limit), ('Delay in seconds', self.delay)]:
            item = ttk.Frame(nav)
            item.pack(side='left', fill='x', expand=True, padx=(0, 8))
            ttk.Label(item, text=label).pack(anchor='w')
            ttk.Entry(item, textvariable=variable, width=12).pack(fill='x')
        ttk.Label(box, text='Choose what to export', font=('Segoe UI', 13, 'bold')).pack(anchor='w', pady=(14, 2))
        for label, variable in [('Descriptions in spreadsheet', self.descriptions), ('Variants in spreadsheet', self.variants), ('Download product images', self.download_images), ('Run browser headless', self.headless)]:
            ttk.Checkbutton(box, text=label, variable=variable).pack(anchor='w')
        ttk.Label(box, text='Product details and image URLs are always recorded. Complete API responses are saved as JSON.').pack(anchor='w', pady=(4, 10))
        controls = ttk.Frame(box)
        controls.pack(fill='x')
        self.run_button = ttk.Button(controls, text='Start scraping', command=self.start_scraper)
        self.run_button.pack(side='left')
        self.stop_button = ttk.Button(controls, text='Stop', command=self.stop_scraper, state='disabled')
        self.stop_button.pack(side='left', padx=8)
        ttk.Button(controls, text='Open export folder', command=self.open_folder).pack(side='left')
        self.status = ttk.Label(box, text='Ready')
        self.status.pack(anchor='w', pady=(10, 4))
        self.log = scrolledtext.ScrolledText(box, height=12, state='disabled', wrap='word')
        self.log.pack(fill='both', expand=True)
        self.protocol('WM_DELETE_WINDOW', self.close)
        self.after(150, self.poll)

    def start_scraper(self):
        try:
            start, limit, delay = int(self.start_at.get()), int(self.limit.get()), float(self.delay.get())
            if start < 1 or limit < 0 or not 0 <= delay < float('inf'):
                raise ValueError
        except ValueError:
            messagebox.showerror('Invalid settings', 'Start must be at least 1, limit at least 0, and delay a non-negative number.')
            return
        urls = [line.strip() for line in self.urls.get('1.0', 'end').splitlines() if line.strip()]
        if self.mode.get() == 'urls' and not urls:
            messagebox.showerror('Missing URLs', 'Enter at least one product URL.')
            return
        self.stop_file.parent.mkdir(exist_ok=True)
        self.stop_file.unlink(missing_ok=True)
        cmd = [sys.executable, '-u', str(ROOT / 'bongo_scraper.py'), '--start', str(start), '--limit', str(limit), '--delay', str(delay), '--stop-file', str(self.stop_file)]
        if self.mode.get() == 'urls':
            for url in urls:
                cmd += ['--url', url]
        for enabled, option in [(self.headless.get(), '--headless'), (not self.download_images.get(), '--no-images'), (not self.variants.get(), '--no-variants'), (not self.descriptions.get(), '--no-description')]:
            if enabled:
                cmd.append(option)
        env = os.environ.copy()
        env['PYTHONIOENCODING'] = 'utf-8'
        try:
            self.process = subprocess.Popen(cmd, cwd=ROOT, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, text=True, encoding='utf-8', errors='replace', env=env, creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0))
        except OSError as exc:
            messagebox.showerror('Could not start scraper', str(exc))
            return
        self.run_button.config(state='disabled')
        self.stop_button.config(state='normal')
        self.status.config(text='Running — progress is saved after each product')
        threading.Thread(target=self.read_output, args=(self.process,), daemon=True).start()

    def read_output(self, process):
        for line in process.stdout:
            self.messages.put(('log', line))
        self.messages.put(('done', process.wait()))

    def poll(self):
        try:
            while True:
                kind, value = self.messages.get_nowait()
                if kind == 'log':
                    self.log.config(state='normal')
                    self.log.insert('end', value)
                    self.log.see('end')
                    self.log.config(state='disabled')
                else:
                    self.process = None
                    self.run_button.config(state='normal')
                    self.stop_button.config(state='disabled')
                    self.status.config(text='Finished' if value == 0 else f'Stopped or failed (exit {value}); see log')
                    if self.closing:
                        self.destroy()
                        return
        except queue.Empty:
            pass
        self.after(150, self.poll)

    def stop_scraper(self):
        if self.process and self.process.poll() is None:
            self.stop_file.touch()
            self.stop_button.config(state='disabled')
            self.status.config(text='Stopping after the current product is saved')

    def open_folder(self):
        folder = ROOT / 'bongo_export'
        folder.mkdir(exist_ok=True)
        if sys.platform == 'win32':
            os.startfile(folder)
        elif sys.platform == 'darwin':
            subprocess.Popen(['open', str(folder)])
        else:
            subprocess.Popen(['xdg-open', str(folder)])

    def close(self):
        if self.process and self.process.poll() is None:
            if not messagebox.askyesno('Scraper running', 'Stop the scraper and close the controller?'):
                return
            self.closing = True
            self.stop_scraper()
        else:
            self.destroy()


if __name__ == '__main__':
    app = Controller()
    if '--run' in sys.argv:
        app.after(500, app.start_scraper)
    app.mainloop()
