import os
import shutil
import pandas as pd
import customtkinter as ctk
from tkinter import filedialog, messagebox, Listbox
import fitz  # PyMuPDF
from docx import Document
from datetime import datetime
import logging
import getpass
from openpyxl.styles import Alignment
from openpyxl.utils import get_column_letter

# --- CONFIGURATION SYSTÈME ---
STORAGE_DIR = "storage"
EXCEL_REPORT = "Rapport_Audit_Global.xlsx"

if not os.path.exists(STORAGE_DIR):
    os.makedirs(STORAGE_DIR)

# LOGGING SYSTEM
LOG_FILENAME = f"audit_log_{datetime.now().strftime('%Y-%m-%d')}.log"
logger = logging.getLogger()
logger.setLevel(logging.INFO)
file_handler = logging.FileHandler(LOG_FILENAME, encoding='utf-8')
file_handler.setFormatter(logging.Formatter('%(asctime)s | %(levelname)s | %(message)s', '%H:%M:%S'))
logger.addHandler(file_handler)

SUSPECT_WORDS = {
    "Paiement": ["virement", "cash", "espèces", "western union", "compte personnel", "rib", "banque"],
    "Urgence": ["urgent", "immédiat", "immédiatement", "purgatoire", "rapidement"],
    "Légal": ["faux", "modifié", "annule et remplace", "rectifié", "frauduleux"]
}

# --- FENÊTRES SECONDAIRES ---

class SecondaryWindow(ctk.CTkToplevel):
    def __init__(self, parent, title, size, *args, **kwargs):
        super().__init__(parent, *args, **kwargs)
        self.title(title)
        self.geometry(size)
        self.grab_set() 
        self.attributes("-topmost", True)
        ctk.CTkLabel(self, text=title, font=ctk.CTkFont(size=20, weight="bold")).pack(pady=15)

    def add_close_button(self):
        ctk.CTkButton(self, text="RETOUR", fg_color="#C0392B", 
                      hover_color="#A93226", command=self.destroy).pack(pady=20)

class LogWindow(SecondaryWindow):
    def __init__(self, parent):
        super().__init__(parent, "📜 Journal des Logs", "850x650")
        self.log_display = ctk.CTkTextbox(self, width=800, height=450, font=("Consolas", 11))
        self.log_display.pack(pady=10, padx=20)
        for h in logger.handlers: h.flush()
        if os.path.exists(LOG_FILENAME):
            with open(LOG_FILENAME, "r", encoding="utf-8") as f:
                self.log_display.insert("0.0", f.read())
        self.add_close_button()

class ArchiveWindow(SecondaryWindow):
    def __init__(self, parent):
        super().__init__(parent, "📦 Archives", "650x600")
        self.listbox = Listbox(self, bg="#242424", fg="white", borderwidth=0, font=("Arial", 11))
        self.listbox.pack(pady=10, padx=20, fill="both", expand=True)
        for f in os.listdir(STORAGE_DIR): self.listbox.insert('end', f)
        ctk.CTkButton(self, text="SÉLECTIONNÉ", command=self.open_file).pack(pady=5)
        self.add_close_button()

    def open_file(self):
        selection = self.listbox.curselection()
        if selection: os.startfile(os.path.join(STORAGE_DIR, self.listbox.get(selection[0])))

# --- APPLICATION PRINCIPALE ---

class ProAuditor(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title("scan")
        self.geometry("900x900")
        ctk.set_appearance_mode("dark")
        self.agent = getpass.getuser()

        # Header
        self.header = ctk.CTkFrame(self, height=100, corner_radius=0)
        self.header.pack(fill="x")
        ctk.CTkLabel(self.header, text="TP AUDIT SCAN", font=ctk.CTkFont(size=26, weight="bold")).pack(pady=20)

        # Menu
        self.menu = ctk.CTkFrame(self, fg_color="transparent")
        self.menu.pack(pady=20, padx=60, fill="both", expand=True)

        ctk.CTkButton(self.menu, text="📥 ANALYSER", height=60, command=self.run_audit).pack(pady=10, fill="x")
        ctk.CTkButton(self.menu, text="📊 OUVRIR RAPPORT EXCEL", fg_color="#27AE60", command=self.open_excel).pack(pady=10, fill="x")
        ctk.CTkButton(self.menu, text="📜 LES LOGS", fg_color="#D35400", command=lambda: LogWindow(self)).pack(pady=10, fill="x")
        ctk.CTkButton(self.menu, text="📂 ARCHIVES", fg_color="#34495E", command=lambda: ArchiveWindow(self)).pack(pady=10, fill="x")

        # Console
        self.progress = ctk.CTkProgressBar(self.menu)
        self.progress.set(0)
        self.progress.pack(pady=20, fill="x")
        self.console = ctk.CTkTextbox(self.menu, height=120)
        self.console.pack(fill="both", expand=True, pady=10)

        # Bouton Quitter Global
        ctk.CTkButton(self, text="❌ QUITTER L'APPLICATION", fg_color="#7B241C", 
                      hover_color="#641E16", height=45, command=self.quit_app).pack(pady=20)
        
        self.log_ui("Système prêt. Formatage automatique 120 unités activé.")

    def log_ui(self, message, is_warn=False):
        t = datetime.now().strftime("%H:%M:%S")
        self.console.insert("end", f"[{t}] {message}\n")
        self.console.see("end")
        if is_warn: logger.warning(message)
        else: logger.info(message)

    def run_audit(self):
        files = filedialog.askopenfilenames()
        if not files: return
        results = []
        for i, f in enumerate(files):
            fname = os.path.basename(f)
            dest = os.path.join(STORAGE_DIR, fname)
            shutil.copy(f, dest)
            text = self.get_text_content(dest)
            results.append(self.analyze_document(text, fname))
            self.progress.set((i+1)/len(files))
            self.update_idletasks()
        self.save_to_standardized_excel(results)
        messagebox.showinfo("Succès", "Audit fini. TOUTES les colonnes font 120 unités.")

    def analyze_document(self, text, fname):
        res = {
            "Date": datetime.now().strftime("%Y-%m-%d %H:%M"),
            "Fichier": fname,
            "Statut": "SAIN",
            "Type_Fraude": "Aucun",
            "Para_Suspect": "R.A.S",
            "Context_Detecte": "R.A.S",
            "Alerte_G": "R.A.S",
            "Alerte_H": "R.A.S",
            "Alerte_I": "R.A.S"
        }
        paras = [p.strip() for p in text.split('\n') if len(p.strip()) > 10]
        hits = []
        for cat, words in SUSPECT_WORDS.items():
            for w in words:
                if w in text.lower():
                    res["Statut"] = "SUSPECT"
                    for p in paras:
                        if w in p.lower(): hits.append(f"[{w.upper()}] : {p}")
        
        if hits:
            ctx = "\n\n".join(list(set(hits)))
            res.update({"Para_Suspect": ctx, "Context_Detecte": ctx, "Alerte_G": ctx, "Alerte_H": ctx, "Alerte_I": ctx})
        return res

    def save_to_standardized_excel(self, data):
        df = pd.DataFrame(data)
        if os.path.exists(EXCEL_REPORT):
            df = pd.concat([pd.read_excel(EXCEL_REPORT), df], ignore_index=True)
        
        with pd.ExcelWriter(EXCEL_REPORT, engine='openpyxl') as writer:
            df.to_excel(writer, index=False, sheet_name='Audit_Report')
            ws = writer.sheets['Audit_Report']
            
            # FORMATAGE DE TOUTES LES COLONNES SANS EXCEPTION
            for i in range(1, ws.max_column + 1):
                col_letter = get_column_letter(i)
                ws.column_dimensions[col_letter].width = 120
            
            # ALIGNEMENT ET RENVOI À LA LIGNE POUR TOUTES LES CELLULES
            for row in ws.iter_rows():
                for cell in row:
                    cell.alignment = Alignment(wrap_text=True, vertical='top', horizontal='left')

    def get_text_content(self, path):
        ext = os.path.splitext(path)[1].lower()
        try:
            if ext == ".pdf":
                with fitz.open(path) as d: return "".join([page.get_text() for page in d])
            elif ext == ".docx":
                return "\n".join([p.text for p in Document(path).paragraphs])
            return open(path, 'r', encoding='utf-8').read()
        except: return ""

    def open_excel(self):
        if os.path.exists(EXCEL_REPORT): os.startfile(EXCEL_REPORT)

    def quit_app(self):
        if messagebox.askokcancel("Quitter", "Fermer l'application ?"): self.destroy()

if __name__ == "__main__":
    app = ProAuditor()
    app.mainloop()