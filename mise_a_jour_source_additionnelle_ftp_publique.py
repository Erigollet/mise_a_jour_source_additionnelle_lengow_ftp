# -*- coding: utf-8 -*-
import os
import sys
import winreg
import logging
import traceback
import builtins
from pathlib import Path
from datetime import datetime
from logging.handlers import TimedRotatingFileHandler

import tkinter as tk
from tkinter import ttk, messagebox, filedialog

import pandas as pd
from ftplib import FTP

# =========================
# DOSSIER DE BASE
# =========================
def app_dir() -> Path:
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent

BASE_DIR = app_dir()

# =========================
# LOGS
# =========================
LOGS_ROOT = Path(os.getenv("LOCALAPPDATA", os.getenv("TEMP", str(BASE_DIR))))
LOGS_DIR  = LOGS_ROOT / "source_add_logs"
LOGS_DIR.mkdir(parents=True, exist_ok=True)
LAST_RUN_LOG = LOGS_DIR / "last_run.log"

with builtins.open(LAST_RUN_LOG, "a", encoding="utf-8", newline="") as f:
    f.write(f"\n--- Nouvelle exécution {datetime.now().strftime('%Y-%m-%d %H-%M-%S')} ---\n")

def setup_logging() -> logging.Logger:
    log_file = LOGS_DIR / "source_add_global.log"
    logger = logging.getLogger("source_add")
    logger.setLevel(logging.INFO)
    logger.handlers.clear()
    fmt = logging.Formatter("%(asctime)s | %(levelname)s | %(message)s")
    ch = logging.StreamHandler(sys.stdout)
    ch.setFormatter(fmt)
    logger.addHandler(ch)
    fh = TimedRotatingFileHandler(str(log_file), when="midnight", backupCount=14, encoding="utf-8")
    fh.setFormatter(fmt)
    logger.addHandler(fh)
    logger.info("---- Nouvelle exécution ----")
    return logger

logger = setup_logging()

# =========================
# REGISTRE WINDOWS
# =========================

# Clé de registre — à adapter selon votre organisation
REG_KEY = r"Software\MyApp\SourceAddGlobal"

# Nom du fichier Excel source et de la feuille à lire
EXCEL_FILENAME = "source additionnelle global.xlsm"
SHEET_NAME     = "source add global"

# Nom du fichier CSV généré
CSV_FILENAME   = "Source_Add_Global_Lengow.csv"


def reg_load() -> dict:
    """
    Charge la configuration depuis le registre Windows.
    Les chemins sont vides par défaut : l'utilisateur les renseigne
    au premier lancement via l'onglet Paramètres.
    """
    defaults = {
        "DATA_DIR":      "",   # Dossier contenant le fichier Excel
        "OUT_DIR":       "",   # Dossier de sortie du CSV principal
        "OUT_DIR_EXTRA": "",   # Dossier de sortie supplémentaire (optionnel)
        "SAVE_DIR":      "",   # Dossier de sauvegarde horodatée (optionnel)
        "FTP_HOST":      "",
        "FTP_USER":      "",
        "FTP_PASS":      "",
        "FTP_PATH":      f"/{CSV_FILENAME}",
    }
    try:
        key = winreg.OpenKey(winreg.HKEY_CURRENT_USER, REG_KEY, 0, winreg.KEY_READ)
        for k in defaults:
            try:
                val, _ = winreg.QueryValueEx(key, k)
                if val.strip() or k in ("OUT_DIR_EXTRA", "SAVE_DIR"):
                    defaults[k] = val
            except FileNotFoundError:
                pass
        winreg.CloseKey(key)
    except FileNotFoundError:
        pass
    return defaults

def reg_save(config: dict):
    """Sauvegarde la configuration dans le registre Windows."""
    key = winreg.CreateKey(winreg.HKEY_CURRENT_USER, REG_KEY)
    for k, v in config.items():
        winreg.SetValueEx(key, k, 0, winreg.REG_SZ, str(v))
    winreg.CloseKey(key)

def reg_is_configured(config: dict) -> bool:
    """Vérifie que les paramètres minimaux sont renseignés."""
    required = ["DATA_DIR", "OUT_DIR", "FTP_HOST", "FTP_USER", "FTP_PASS"]
    return all(config.get(k, "").strip() for k in required)

CONFIG = reg_load()

# =========================
# HELPERS
# =========================
def env(name: str, default: str = None, required: bool = False) -> str:
    v = CONFIG.get(name) or os.getenv(name, default)
    if required and not v:
        raise RuntimeError(f"Paramètre manquant : {name}")
    return v

def file_info(path: Path) -> str:
    """Retourne la date de modification et la taille d'un fichier."""
    if not path.exists():
        return "Fichier inexistant — sera créé lors de cet export"
    stat = path.stat()
    date_modif = datetime.fromtimestamp(stat.st_mtime).strftime("%d/%m/%Y à %H:%M:%S")
    taille_ko  = stat.st_size / 1024
    taille_str = f"{taille_ko:.1f} Ko" if taille_ko < 1024 else f"{taille_ko/1024:.2f} Mo"
    return f"Dernière modif : {date_modif}  |  Taille : {taille_str}"

def confirmer_mise_a_jour(out_csv: Path) -> bool:
    """Fenêtre de confirmation avec infos sur le fichier existant."""
    win = tk.Toplevel(root)
    win.title("Confirmer la mise à jour")
    win.resizable(False, False)
    win.grab_set()

    tk.Label(win, text="Vous êtes sur le point de mettre à jour :",
             font=("Helvetica", 10, "bold")).pack(padx=24, pady=(18, 4))
    tk.Label(win, text=str(out_csv), fg="#555", wraplength=480).pack(padx=24)

    info  = file_info(out_csv)
    color = "#c0392b" if out_csv.exists() else "#27ae60"
    tk.Label(win, text=info, fg=color, font=("Helvetica", 9)).pack(padx=24, pady=(6, 16))

    tk.Label(win, text="Souhaitez-vous continuer ?").pack(padx=24, pady=(0, 10))

    result = tk.BooleanVar(value=False)

    def on_oui():
        result.set(True)
        win.destroy()

    def on_non():
        result.set(False)
        win.destroy()

    frame_btn = tk.Frame(win)
    frame_btn.pack(pady=(0, 18))
    tk.Button(frame_btn, text="✅  Oui, mettre à jour", command=on_oui,
              bg="#2ecc71", fg="white", font=("Helvetica", 10, "bold"), padx=10).pack(side="left", padx=8)
    tk.Button(frame_btn, text="❌  Annuler", command=on_non,
              bg="#e74c3c", fg="white", font=("Helvetica", 10, "bold"), padx=10).pack(side="left", padx=8)

    win.wait_window()
    return result.get()

# =========================
# LOGIQUE PRINCIPALE
# =========================
def run_export():
    global CONFIG
    CONFIG = reg_load()

    if not reg_is_configured(CONFIG):
        messagebox.showwarning("Paramètres manquants",
                               "Configure d'abord les chemins et le FTP dans l'onglet Paramètres.")
        notebook.select(tab_params)
        return

    date_today    = datetime.now().strftime("%Y-%m-%d")
    data_dir      = Path(CONFIG["DATA_DIR"])
    out_dir       = Path(CONFIG["OUT_DIR"])
    out_dir_extra = Path(CONFIG["OUT_DIR_EXTRA"]) if CONFIG.get("OUT_DIR_EXTRA", "").strip() else None
    save_dir      = Path(CONFIG["SAVE_DIR"])       if CONFIG.get("SAVE_DIR", "").strip()       else None

    excel_file    = data_dir / EXCEL_FILENAME
    out_csv       = out_dir  / CSV_FILENAME
    out_csv_extra = out_dir_extra / CSV_FILENAME if out_dir_extra else None
    out_csv_save  = save_dir / f"{Path(CSV_FILENAME).stem}_sauvegarde_{date_today}.csv" if save_dir else None

    # --- Confirmation avant écrasement ---
    if not confirmer_mise_a_jour(out_csv):
        lbl_status.config(text="⛔ Mise à jour annulée.", fg="gray")
        return

    try:
        lbl_status.config(text="⏳ Lecture de l'Excel...", fg="blue")
        root.update()

        if not excel_file.exists():
            raise FileNotFoundError(f"Excel introuvable : {excel_file}")

        out_dir.mkdir(parents=True, exist_ok=True)
        if out_dir_extra:
            out_dir_extra.mkdir(parents=True, exist_ok=True)
        if save_dir:
            save_dir.mkdir(parents=True, exist_ok=True)

        # Lecture Excel
        logger.info(f"Lecture Excel : {excel_file} | Feuille : {SHEET_NAME}")
        try:
            df = pd.read_excel(excel_file, sheet_name=SHEET_NAME, dtype=str, engine="openpyxl")
        except Exception as e:
            logger.warning(f"openpyxl échoué ({e}), tentative sans engine…")
            df = pd.read_excel(excel_file, sheet_name=SHEET_NAME, dtype=str)

        if df.empty:
            raise ValueError("La feuille Excel est vide.")
        logger.info(f"Lignes lues : {len(df):,}")

        lbl_status.config(text="⏳ Nettoyage des données...", fg="blue")
        root.update()

        # Nettoyage des retours à la ligne
        problem_cells = []
        for col in df.columns:
            if df[col].dtype == object:
                mask_real = df[col].str.contains(r"[\r\n]", na=False)
                mask_esc  = df[col].str.contains(r"(\\r\\n|\\n|\\r)", na=False)
                mask_any  = mask_real | mask_esc
                if mask_any.any():
                    for idx, val in df.loc[mask_any, col].head(5).items():
                        logger.warning(f"Ligne {idx+2}, col {col} : {repr(val)}")
                        problem_cells.append((idx, col))
                df[col] = df[col].str.replace(r"[\r\n]+", " ", regex=True)
                df[col] = df[col].str.replace(r"\\r\\n|\\n|\\r", " ", regex=True)
                df[col] = df[col].str.replace(r"\s{2,}", " ", regex=True).str.strip()

        if problem_cells:
            logger.warning(f"{len(problem_cells)} cellule(s) nettoyées.")

        lbl_status.config(text="⏳ Export CSV...", fg="blue")
        root.update()

        # Export CSV
        df.to_csv(out_csv, index=False, sep="|", encoding="utf-8-sig")
        logger.info(f"CSV : {out_csv}")

        if out_csv_extra:
            df.to_csv(out_csv_extra, index=False, sep="|", encoding="utf-8-sig")
            logger.info(f"CSV extra : {out_csv_extra}")

        if out_csv_save:
            df.to_csv(out_csv_save, index=False, sep="|", encoding="utf-8-sig")
            logger.info(f"Sauvegarde : {out_csv_save}")

        if out_csv.stat().st_size == 0:
            raise ValueError("CSV généré vide (taille 0)")

        lbl_status.config(text="⏳ Upload FTP...", fg="blue")
        root.update()

        # Upload FTP
        ftp_host    = env("FTP_HOST", required=True)
        ftp_user    = env("FTP_USER", required=True)
        ftp_pass    = env("FTP_PASS", required=True)
        ftp_path    = env("FTP_PATH", f"/{CSV_FILENAME}")
        remote_dir  = str(Path(ftp_path).parent).replace("\\", "/")
        remote_name = Path(ftp_path).name

        logger.info(f"Connexion FTP : {ftp_host}")
        with FTP(ftp_host, timeout=300) as ftp:
            ftp.login(user=ftp_user, passwd=ftp_pass)
            if remote_dir not in ("", "/", "."):
                ftp.cwd(remote_dir)
            logger.info(f"Upload → {remote_name}")
            with open(out_csv, "rb") as f:
                ftp.storbinary(f"STOR {remote_name}", f)
            try:
                files = ftp.nlst()
                if remote_name in files:
                    logger.info("FTP : fichier présent ✓")
                else:
                    logger.warning("FTP : fichier non listé.")
            except Exception as e:
                logger.warning(f"Impossible de lister le dossier distant : {e}")

        with builtins.open(LAST_RUN_LOG, "a", encoding="utf-8") as f:
            f.write("Succès\n")

        lbl_status.config(
            text=f"✅ Terminé avec succès — {datetime.now().strftime('%H:%M:%S')}", fg="green"
        )
        messagebox.showinfo("Succès", f"Export et upload FTP terminés.\n\nFichier : {out_csv}")

    except Exception as e:
        logger.error(traceback.format_exc())
        lbl_status.config(text=f"❌ Erreur : {e}", fg="red")
        messagebox.showerror("Erreur", str(e))

# =========================
# UI TKINTER
# =========================
root = tk.Tk()
root.title("Source Add Global — Export FTP")
root.resizable(False, False)

notebook = ttk.Notebook(root)
notebook.pack(fill="both", expand=True, padx=10, pady=10)

# ─────────────────────────────────────────────
# ONGLET 1 : Export
# ─────────────────────────────────────────────
tab_export = tk.Frame(notebook)
notebook.add(tab_export, text="  Export  ")

tk.Label(tab_export, text="Source Add Global — Export FTP",
         font=("Helvetica", 12, "bold")).pack(pady=(20, 4))
tk.Label(tab_export, text="Lit le fichier Excel, génère le CSV et l'upload sur le FTP.",
         fg="#555").pack(pady=(0, 16))

lbl_status = tk.Label(tab_export, text="En attente…", fg="gray")
lbl_status.pack(pady=(0, 10))

tk.Button(
    tab_export, text="▶  Lancer l'export",
    command=run_export,
    bg="#2ecc71", fg="white",
    font=("Helvetica", 11, "bold"),
    padx=14, pady=8
).pack(pady=(0, 24))

# ─────────────────────────────────────────────
# ONGLET 2 : Paramètres
# ─────────────────────────────────────────────
tab_params = tk.Frame(notebook)
notebook.add(tab_params, text="  ⚙ Paramètres  ")

entries_params = {}

def make_browse(entry):
    def browse():
        path = filedialog.askdirectory(initialdir=entry.get() or str(Path.home()))
        if path:
            entry.delete(0, tk.END)
            entry.insert(0, path)
    return browse

# --- Section Chemins ---
tk.Label(tab_params, text="📁  Chemins", font=("Helvetica", 10, "bold"), anchor="w").grid(
    row=0, column=0, columnspan=3, sticky="w", padx=12, pady=(12, 4)
)

folder_fields = [
    ("DATA_DIR",      "Dossier contenant l'Excel"),
    ("OUT_DIR",       "Dossier de sortie principal"),
    ("OUT_DIR_EXTRA", "Dossier de sortie supplémentaire (optionnel)"),
    ("SAVE_DIR",      "Dossier de sauvegarde (optionnel)"),
]

for i, (key, label) in enumerate(folder_fields, start=1):
    tk.Label(tab_params, text=label, anchor="w").grid(row=i, column=0, sticky="w", padx=12, pady=4)
    e = tk.Entry(tab_params, width=44)
    e.insert(0, CONFIG.get(key, ""))
    e.grid(row=i, column=1, padx=6, pady=4)
    tk.Button(tab_params, text="📁", command=make_browse(e)).grid(row=i, column=2, padx=(0, 12))
    entries_params[key] = e

# --- Section FTP ---
sep_row = len(folder_fields) + 1
ttk.Separator(tab_params, orient="horizontal").grid(
    row=sep_row, column=0, columnspan=3, sticky="ew", padx=12, pady=8
)
tk.Label(tab_params, text="🌐  FTP", font=("Helvetica", 10, "bold"), anchor="w").grid(
    row=sep_row + 1, column=0, columnspan=3, sticky="w", padx=12, pady=(0, 4)
)

ftp_fields = [
    ("FTP_HOST", "Hôte FTP"),
    ("FTP_USER", "Utilisateur FTP"),
    ("FTP_PASS", "Mot de passe FTP"),
    ("FTP_PATH", "Chemin distant (ex: /fichier.csv)"),
]

for j, (key, label) in enumerate(ftp_fields):
    row = sep_row + 2 + j
    tk.Label(tab_params, text=label, anchor="w").grid(row=row, column=0, sticky="w", padx=12, pady=4)
    show = "*" if key == "FTP_PASS" else ""
    e = tk.Entry(tab_params, width=44, show=show)
    e.insert(0, CONFIG.get(key, ""))
    e.grid(row=row, column=1, padx=6, pady=4, columnspan=2, sticky="w")
    entries_params[key] = e

def afficher_pass():
    e = entries_params["FTP_PASS"]
    e.config(show="" if e.cget("show") == "*" else "*")

btn_row = sep_row + 2 + len(ftp_fields)

tk.Button(tab_params, text="👁  Afficher/Masquer mot de passe", command=afficher_pass).grid(
    row=btn_row, column=0, columnspan=3, pady=(6, 0)
)

def sauvegarder_params():
    new_config = {k: e.get().strip() for k, e in entries_params.items()}
    reg_save(new_config)
    global CONFIG
    CONFIG = new_config
    messagebox.showinfo("Sauvegardé", "Paramètres enregistrés dans le registre Windows.")

tk.Button(
    tab_params, text="💾  Sauvegarder",
    command=sauvegarder_params,
    bg="#3498db", fg="white",
    font=("Helvetica", 10, "bold"), padx=10
).grid(row=btn_row + 1, column=0, columnspan=3, pady=14)

# Ouvre automatiquement l'onglet Paramètres si non configuré
if not reg_is_configured(CONFIG):
    notebook.select(tab_params)

root.mainloop()