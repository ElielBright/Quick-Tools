import threading
import os
from pathlib import Path

import customtkinter as ctk
from tkinter import filedialog, messagebox

from core.converters import (
    pdf_to_docx,
    images_to_pdf,
    pptx_to_pdf,
    pptx_to_docx,
    remove_background,
)


class _BaseTab:
    def __init__(self, parent, title='', desc='', btn_text='Convert', note=''):
        self.parent = parent
        self.btn_text = btn_text
        self.status_var = ctk.StringVar(value='Ready')
        self._build(title, desc, note)

    def _build(self, title, desc, note):
        if title:
            ctk.CTkLabel(
                self.parent, text=title,
                font=ctk.CTkFont(size=18, weight='bold')
            ).pack(anchor='w', pady=(0, 2))
        if desc:
            ctk.CTkLabel(
                self.parent, text=desc,
                text_color='gray', font=ctk.CTkFont(size=12)
            ).pack(anchor='w', pady=(0, 8))

        sep = ctk.CTkFrame(self.parent, height=2, fg_color='gray30')
        sep.pack(fill='x', pady=(0, 12))

        self.content = ctk.CTkFrame(self.parent, fg_color='transparent')
        self.content.pack(fill='both', expand=True)
        self._build_content()

        bar = ctk.CTkFrame(self.parent, fg_color='transparent')
        bar.pack(fill='x', pady=(10, 0))

        self.convert_btn = ctk.CTkButton(
            bar, text=self.btn_text,
            command=self._do_convert,
            height=36, font=ctk.CTkFont(size=14, weight='bold'),
        )
        self.convert_btn.pack(side='left', padx=(0, 12))

        ctk.CTkLabel(
            bar, textvariable=self.status_var,
            font=ctk.CTkFont(size=12)
        ).pack(side='left')

        self.progress = ctk.CTkProgressBar(self.parent, mode='indeterminate')

        if note:
            ctk.CTkLabel(
                self.parent, text=note,
                text_color='gray', font=ctk.CTkFont(size=11)
            ).pack(anchor='w', pady=(8, 0))

    def _build_content(self):
        raise NotImplementedError

    def _do_convert(self):
        raise NotImplementedError

    def _run(self, target, kwargs):
        self.convert_btn.configure(state='disabled')
        self.status_var.set('Converting...')
        self.progress.pack(fill='x', pady=(8, 0))
        self.progress.start()

        def task():
            try:
                result = target(**kwargs)
                self.parent.after(0, self._on_success, result)
            except Exception as e:
                self.parent.after(0, self._on_error, str(e))

        threading.Thread(target=task, daemon=True).start()

    def _on_success(self, result):
        self.progress.stop()
        self.progress.pack_forget()
        self.status_var.set('Done')
        self.convert_btn.configure(state='normal')
        messagebox.showinfo('Success', f'Saved to:\n{result}')

    def _on_error(self, msg):
        self.progress.stop()
        self.progress.pack_forget()
        self.status_var.set('Failed')
        self.convert_btn.configure(state='normal')
        messagebox.showerror('Error', msg)

    def _row(self, grid_row, label_text, var, browse_cmd, readonly=True):
        ctk.CTkLabel(self.content, text=label_text).grid(
            row=grid_row, column=0, sticky='w', pady=(6, 2)
        )
        f = ctk.CTkFrame(self.content, fg_color='transparent')
        f.grid(row=grid_row + 1, column=0, sticky='ew', pady=(0, 6))
        f.columnconfigure(0, weight=1)
        e = ctk.CTkEntry(f, textvariable=var)
        if readonly:
            e.configure(state='readonly')
        e.grid(row=0, column=0, sticky='ew', padx=(0, 6))
        ctk.CTkButton(f, text='Browse', command=browse_cmd, width=90).grid(row=0, column=1)
        return grid_row + 2

    def _pick_file(self, var, title, types):
        p = filedialog.askopenfilename(title=title, filetypes=types)
        if p:
            var.set(p)

    def _pick_output(self, var, title, ext, types):
        p = filedialog.asksaveasfilename(
            title=title, defaultextension=ext, filetypes=types
        )
        if p:
            var.set(p)


class PDFtoDocxTab(_BaseTab):
    def __init__(self, parent):
        self.input_var = ctk.StringVar()
        self.output_var = ctk.StringVar()
        super().__init__(
            parent,
            title='PDF to Word',
            desc='Convert PDF documents to editable DOCX files',
            btn_text='Convert to DOCX',
            note='Complex layouts (tables, images) may lose some formatting.',
        )

    def _build_content(self):
        self.content.columnconfigure(0, weight=1)
        r = self._row(0, 'PDF File:', self.input_var,
                       lambda: self._pick_file(self.input_var, 'Select PDF',
                                               [('PDF files', '*.pdf')]))
        self._row(r, 'Output DOCX:', self.output_var,
                  lambda: self._pick_output(self.output_var, 'Save DOCX as',
                                            '.docx', [('Word Document', '*.docx')]),
                  readonly=False)

        def auto(*_):
            inp = self.input_var.get()
            if inp and not self.output_var.get():
                self.output_var.set(str(Path(inp).with_suffix('.docx')))
        self.input_var.trace('w', auto)

    def _do_convert(self):
        inp = self.input_var.get()
        if not inp:
            return messagebox.showwarning('No file', 'Select a PDF file first.')
        if not os.path.isfile(inp):
            return messagebox.showerror('Error', 'PDF file not found.')
        self._run(pdf_to_docx, {
            'pdf_path': inp,
            'output_path': self.output_var.get() or None,
        })


class ImageToPDFTab(_BaseTab):
    def __init__(self, parent):
        self.image_paths = []
        super().__init__(
            parent,
            title='Image to PDF',
            desc='Combine one or more images into a single PDF file',
            btn_text='Convert to PDF',
            note='Supports JPG, PNG, BMP, and TIFF formats.',
        )

    def _build_content(self):
        self.content.columnconfigure(0, weight=1)
        self.content.rowconfigure(1, weight=1)

        ctk.CTkLabel(self.content, text='Images:').grid(
            row=0, column=0, sticky='w', pady=(6, 2))

        self.list_frame = ctk.CTkScrollableFrame(self.content)
        self.list_frame.grid(row=1, column=0, sticky='nsew', pady=(0, 8))

        self._render_list()

        btn_row = ctk.CTkFrame(self.content, fg_color='transparent')
        btn_row.grid(row=2, column=0, sticky='w', pady=(0, 8))
        ctk.CTkButton(btn_row, text='+ Add Images',
                      command=self._add_images).pack(side='left', padx=(0, 6))
        ctk.CTkButton(btn_row, text='Clear All',
                      command=self._clear_images).pack(side='left')

        self.output_var = ctk.StringVar()
        self._row(3, 'Output PDF:', self.output_var,
                  lambda: self._pick_output(self.output_var, 'Save PDF as',
                                            '.pdf', [('PDF files', '*.pdf')]),
                  readonly=False)

    def _render_list(self):
        for w in self.list_frame.winfo_children():
            w.destroy()

        if not self.image_paths:
            ctk.CTkLabel(
                self.list_frame, text='No images selected',
                text_color='gray'
            ).pack(pady=30)
            return

        for i, path in enumerate(self.image_paths):
            row = ctk.CTkFrame(self.list_frame, fg_color='transparent')
            row.pack(fill='x', pady=1)
            ctk.CTkLabel(
                row, text=os.path.basename(path),
                anchor='w'
            ).pack(side='left', fill='x', expand=True)
            ctk.CTkButton(
                row, text='\u00d7', width=28, height=24,
                fg_color='transparent', hover_color='red',
                font=ctk.CTkFont(size=16),
                command=lambda idx=i: self._remove_image(idx)
            ).pack(side='right')

    def _add_images(self):
        paths = filedialog.askopenfilenames(
            title='Select Images',
            filetypes=[('Image files', '*.jpg *.jpeg *.png *.bmp *.tiff *.tif')],
        )
        if not paths:
            return
        self.image_paths.extend(paths)
        self._render_list()
        if not self.output_var.get():
            self.output_var.set(str(Path(paths[0]).with_suffix('.pdf')))

    def _remove_image(self, idx):
        if 0 <= idx < len(self.image_paths):
            del self.image_paths[idx]
            self._render_list()

    def _clear_images(self):
        self.image_paths.clear()
        self._render_list()

    def _do_convert(self):
        if not self.image_paths:
            return messagebox.showwarning('No images', 'Add images first.')
        self._run(images_to_pdf, {
            'image_paths': self.image_paths,
            'output_path': self.output_var.get() or None,
        })


class PPTXtoPDFTab(_BaseTab):
    def __init__(self, parent):
        self.input_var = ctk.StringVar()
        self.output_var = ctk.StringVar()
        super().__init__(
            parent,
            title='PPTX to PDF',
            desc='Convert PowerPoint presentations to PDF',
            btn_text='Convert to PDF',
            note='Requires Microsoft PowerPoint installed on this PC.',
        )

    def _build_content(self):
        self.content.columnconfigure(0, weight=1)
        r = self._row(0, 'PPTX File:', self.input_var,
                       lambda: self._pick_file(self.input_var, 'Select PPTX',
                                               [('PowerPoint', '*.pptx')]))
        self._row(r, 'Output PDF:', self.output_var,
                  lambda: self._pick_output(self.output_var, 'Save PDF as',
                                            '.pdf', [('PDF files', '*.pdf')]),
                  readonly=False)

        def auto(*_):
            inp = self.input_var.get()
            if inp and not self.output_var.get():
                self.output_var.set(str(Path(inp).with_suffix('.pdf')))
        self.input_var.trace('w', auto)

    def _do_convert(self):
        inp = self.input_var.get()
        if not inp:
            return messagebox.showwarning('No file', 'Select a PPTX file first.')
        if not os.path.isfile(inp):
            return messagebox.showerror('Error', 'PPTX file not found.')
        self._run(pptx_to_pdf, {
            'pptx_path': inp,
            'output_path': self.output_var.get() or None,
        })


class PPTXtoDocxTab(_BaseTab):
    def __init__(self, parent):
        self.input_var = ctk.StringVar()
        self.output_var = ctk.StringVar()
        super().__init__(
            parent,
            title='PPTX to Word',
            desc='Extract text from PowerPoint slides into a DOCX document',
            btn_text='Convert to DOCX',
            note='Text only — slide images, tables, and complex layouts are not preserved.',
        )

    def _build_content(self):
        self.content.columnconfigure(0, weight=1)
        r = self._row(0, 'PPTX File:', self.input_var,
                       lambda: self._pick_file(self.input_var, 'Select PPTX',
                                               [('PowerPoint', '*.pptx')]))
        self._row(r, 'Output DOCX:', self.output_var,
                  lambda: self._pick_output(self.output_var, 'Save DOCX as',
                                            '.docx', [('Word Document', '*.docx')]),
                  readonly=False)

        def auto(*_):
            inp = self.input_var.get()
            if inp and not self.output_var.get():
                self.output_var.set(str(Path(inp).with_suffix('.docx')))
        self.input_var.trace('w', auto)

    def _do_convert(self):
        inp = self.input_var.get()
        if not inp:
            return messagebox.showwarning('No file', 'Select a PPTX file first.')
        if not os.path.isfile(inp):
            return messagebox.showerror('Error', 'PPTX file not found.')
        self._run(pptx_to_docx, {
            'pptx_path': inp,
            'output_path': self.output_var.get() or None,
        })


class BackgroundRemoverTab(_BaseTab):
    def __init__(self, parent):
        self.input_var = ctk.StringVar()
        self.output_var = ctk.StringVar()
        super().__init__(
            parent,
            title='Background Remover',
            desc='Remove background from images while keeping the subject intact',
            btn_text='Remove Background',
            note='Output is saved as PNG with transparency. Supported: JPG, PNG, BMP, WEBP.',
        )

    def _build_content(self):
        self.content.columnconfigure(0, weight=1)
        self._row(0, 'Image:', self.input_var,
                  lambda: self._pick_file(self.input_var, 'Select Image',
                                          [('Images', '*.jpg *.jpeg *.png *.bmp *.webp')]))

        r = 2

        ctk.CTkLabel(self.content, text='Output PNG:').grid(
            row=r, column=0, sticky='w', pady=(6, 2))
        r += 1

        f = ctk.CTkFrame(self.content, fg_color='transparent')
        f.grid(row=r, column=0, sticky='ew', pady=(0, 6))
        f.columnconfigure(0, weight=1)
        self.output_entry = ctk.CTkEntry(f, textvariable=self.output_var)
        self.output_entry.grid(row=0, column=0, sticky='ew', padx=(0, 6))
        ctk.CTkButton(f, text='Browse', command=self._pick_output_dir,
                      width=90).grid(row=0, column=1)
        r += 1

        def auto(*_):
            inp = self.input_var.get()
            if inp and not self.output_var.get():
                stem = Path(inp).stem
                self.output_var.set(str(Path(inp).with_name(f'{stem}_nobg.png')))
        self.input_var.trace('w', auto)

    def _pick_output_dir(self, var=None):
        p = filedialog.asksaveasfilename(
            title='Save PNG as',
            defaultextension='.png',
            filetypes=[('PNG image', '*.png')],
        )
        if p:
            self.output_var.set(p)

    def _do_convert(self):
        inp = self.input_var.get()
        if not inp:
            return messagebox.showwarning('No file', 'Select an image first.')
        if not os.path.isfile(inp):
            return messagebox.showerror('Error', 'Image file not found.')
        self._run(remove_background, {
            'image_path': inp,
            'output_path': self.output_var.get() or None,
        })
