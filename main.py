import sys
import os

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import customtkinter as ctk

from ui.tabs import (
    PDFtoDocxTab,
    ImageToPDFTab,
    PPTXtoPDFTab,
    PPTXtoDocxTab,
    BackgroundRemoverTab,
)


class QuickToolsApp:
    def __init__(self):
        ctk.set_appearance_mode("System")
        ctk.set_default_color_theme("blue")

        self.root = ctk.CTk()
        self.root.title("Quick Tools - File Converter")
        self.root.geometry("820x620")
        self.root.minsize(700, 500)

        self._build_ui()

    def _build_ui(self):
        header = ctk.CTkFrame(self.root, height=56, corner_radius=0)
        header.pack(fill='x')
        header.pack_propagate(False)

        ctk.CTkLabel(
            header,
            text="Quick Tools",
            font=ctk.CTkFont(size=22, weight='bold'),
        ).pack(side='left', padx=(20, 4), pady=12)

        ctk.CTkLabel(
            header,
            text="File Tools",
            font=ctk.CTkFont(size=13),
            text_color='gray',
        ).pack(side='left', pady=12)

        self.tabview = ctk.CTkTabview(self.root)
        self.tabview.pack(fill='both', expand=True, padx=12, pady=(6, 10))

        tabs = [
            ("PDF \u2192 DOCX", PDFtoDocxTab),
            ("Image \u2192 PDF", ImageToPDFTab),
            ("PPTX \u2192 PDF", PPTXtoPDFTab),
            ("PPTX \u2192 DOCX", PPTXtoDocxTab),
            ("Bg Remover", BackgroundRemoverTab),
        ]

        for label, cls in tabs:
            self.tabview.add(label)
            cls(self.tabview.tab(label))

        footer = ctk.CTkFrame(self.root, height=28, corner_radius=0)
        footer.pack(fill='x')
        footer.pack_propagate(False)

        ctk.CTkLabel(
            footer,
            text="Quick Tools v1.0  |  Free & Open Source",
            font=ctk.CTkFont(size=11),
            text_color='gray',
        ).pack(side='left', padx=14)

    def run(self):
        self.root.mainloop()


if __name__ == '__main__':
    app = QuickToolsApp()
    app.run()
