"""
Dofus Pricer - Capture automatique de prix d'equipements multi-serveurs
Appuie sur F9 quand tu vois un equipement dans Dofus.
L'app prend un screenshot, analyse l'image avec Google Gemini (GRATUIT)
et sauvegarde le nom + prix dans un fichier Excel.

Multi-serveur : choisis ton serveur actif dans l'UI, chaque capture est
attribuee au serveur en cours. Une feuille "Comparaison" calcule la marge
optimale (achat sur serveur A, revente sur serveur B) avec taxe HDV, benefice
net et rentabilite %.

100% passif : lit uniquement les pixels de l'ecran,
ne touche JAMAIS aux fichiers du jeu.

Cle API gratuite sur : https://aistudio.google.com/app/apikey
"""

import sys
import os
import json
import time
import threading
import tkinter as tk
from tkinter import scrolledtext, messagebox, simpledialog, ttk
from datetime import datetime
from pathlib import Path

try:
    from PIL import ImageGrab, Image
except ImportError:
    print("Pillow manquant. Lance install.bat d'abord.")
    sys.exit(1)

try:
    import pynput.keyboard as kb
except ImportError:
    print("pynput manquant. Lance install.bat d'abord.")
    sys.exit(1)

try:
    import google.generativeai as genai
except ImportError:
    print("google-generativeai manquant. Lance install.bat d'abord.")
    sys.exit(1)

try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter
except ImportError:
    print("openpyxl manquant. Lance install.bat d'abord.")
    sys.exit(1)

CONFIG_FILE = Path(__file__).parent / "config.json"
DATA_FILE   = Path(__file__).parent / "dofus_prix.xlsx"

DEFAULT_CONFIG = {
    "api_key":         "",
    "hotkey":          "f9",
    "save_screenshot": False,
    "serveur_actif":   "Mikhal",
    "serveurs":        ["Mikhal", "Draconiros"],
    "buy_server":      "Mikhal",
    "sell_server":     "Draconiros",
    "taxe_hdv":        0.02,
    "model_gemini":    "gemini-2.5-flash"
}

def load_config():
    if CONFIG_FILE.exists():
        with open(CONFIG_FILE, "r", encoding="utf-8") as f:
            cfg = json.load(f)
        for k, v in DEFAULT_CONFIG.items():
            cfg.setdefault(k, v)
        if cfg["serveur_actif"] not in cfg["serveurs"]:
            cfg["serveurs"].append(cfg["serveur_actif"])
        if cfg["buy_server"] not in cfg["serveurs"]:
            cfg["buy_server"] = cfg["serveurs"][0]
        if cfg["sell_server"] not in cfg["serveurs"]:
            cfg["sell_server"] = cfg["serveurs"][-1] if len(cfg["serveurs"]) > 1 else cfg["serveurs"][0]
        return cfg
    return {k: (list(v) if isinstance(v, list) else v) for k, v in DEFAULT_CONFIG.items()}

def save_config(cfg):
    with open(CONFIG_FILE, "w", encoding="utf-8") as f:
        json.dump(cfg, f, indent=2, ensure_ascii=False)

HEADERS = ["Date", "Heure", "Serveur", "Nom equipement", "Niveau", "Type", "Prix moyen", "Prix min (HDV)"]
HEADER_FILL = PatternFill("solid", fgColor="2C2C3E")
HEADER_FONT = Font(color="F5A623", bold=True, size=11)

def parse_price(s):
    if s is None:
        return None
    digits = "".join(c for c in str(s) if c.isdigit())
    return int(digits) if digits else None

def _style_header_row(ws, headers, row=1):
    for col, h in enumerate(headers, 1):
        cell = ws.cell(row=row, column=col, value=h)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center")

def init_excel():
    if DATA_FILE.exists():
        wb = openpyxl.load_workbook(DATA_FILE)
        if "Prix Dofus" not in wb.sheetnames:
            ws = wb.active
            ws.title = "Prix Dofus"
        ws = wb["Prix Dofus"]
        current_headers = [c.value for c in ws[1]]
        if "Serveur" not in current_headers:
            ws.insert_cols(3)
            for row in range(2, ws.max_row + 1):
                if ws.cell(row=row, column=3).value is None:
                    ws.cell(row=row, column=3, value="?")
            _style_header_row(ws, HEADERS)
            widths = [12, 10, 14, 35, 10, 15, 20, 20]
            for col, w in enumerate(widths, 1):
                ws.column_dimensions[ws.cell(row=1, column=col).column_letter].width = w
        if "Comparaison" not in wb.sheetnames:
            wb.create_sheet("Comparaison")
        wb.save(DATA_FILE)
        return wb

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Prix Dofus"
    _style_header_row(ws, HEADERS)
    widths = [12, 10, 14, 35, 10, 15, 20, 20]
    for col, w in enumerate(widths, 1):
        ws.column_dimensions[ws.cell(row=1, column=col).column_letter].width = w
    wb.create_sheet("Comparaison")
    wb.save(DATA_FILE)
    return wb

def append_row(serveur, nom, niveau, type_eq, prix_moyen, prix_min, buy_server, sell_server, taxe_hdv):
    wb = init_excel()
    ws = wb["Prix Dofus"]
    now = datetime.now()
    row = [now.strftime("%Y-%m-%d"), now.strftime("%H:%M:%S"), serveur,
           nom, niveau, type_eq, prix_moyen, prix_min]
    next_row = ws.max_row + 1
    fill_color = "1E1E2E" if next_row % 2 == 0 else "28283C"
    fill        = PatternFill("solid", fgColor=fill_color)
    font_normal = Font(color="E0E0E0")
    font_server = Font(color="4A9EFF", bold=True)
    font_price  = Font(color="F5A623", bold=True)
    for col, val in enumerate(row, 1):
        cell = ws.cell(row=next_row, column=col, value=val)
        cell.fill = fill
        if col == 3:
            cell.font = font_server
        elif col >= 7:
            cell.font = font_price
        else:
            cell.font = font_normal
        cell.alignment = Alignment(horizontal="left" if col == 4 else "center")
    rebuild_comparison(wb, buy_server, sell_server, taxe_hdv)
    wb.save(DATA_FILE)

def _read_existing_quantities(ws_comp):
    quantities = {}
    if ws_comp.max_row < 5:
        return quantities
    h_row = [ws_comp.cell(row=4, column=c).value for c in range(1, 6)]
    if h_row[0] != "Nom item" or h_row[3] != "Quantite":
        return quantities
    for r in range(5, ws_comp.max_row + 1):
        nom = ws_comp.cell(row=r, column=1).value
        qty = ws_comp.cell(row=r, column=4).value
        if nom and isinstance(qty, (int, float)) and qty > 0:
            quantities[nom] = int(qty)
    return quantities

def rebuild_comparison(wb, buy_server, sell_server, taxe_hdv):
    if "Comparaison" not in wb.sheetnames:
        wb.create_sheet("Comparaison")
    ws_data = wb["Prix Dofus"]
    ws_comp = wb["Comparaison"]

    saved_quantities = _read_existing_quantities(ws_comp)

    items = {}
    for row in ws_data.iter_rows(min_row=2, values_only=True):
        if not row:
            continue
        date, heure, serveur, nom, niveau, type_eq, prix_moyen, prix_min = (list(row) + [None]*8)[:8]
        if not nom or nom in ("", "?") or not serveur or serveur in ("", "?"):
            continue
        prix_int = parse_price(prix_min)
        if prix_int is None or prix_int <= 0:
            continue
        ts = "{} {}".format(date or "", heure or "")
        entry = items.setdefault(nom, {"niveau": niveau, "type": type_eq, "serveurs": {}})
        entry["niveau"] = niveau or entry["niveau"]
        entry["type"]   = type_eq or entry["type"]
        srv_entry = entry["serveurs"].setdefault(serveur, {"prix": prix_int, "raw": str(prix_min), "ts": ts, "count": 0})
        srv_entry["count"] += 1
        if ts >= srv_entry["ts"]:
            srv_entry["prix"] = prix_int
            srv_entry["raw"]  = str(prix_min)
            srv_entry["ts"]   = ts

    ws_comp.delete_rows(1, ws_comp.max_row + 1)

    title_fill = PatternFill("solid", fgColor="1A1A2E")
    title_font = Font(color="F5A623", bold=True, size=13)
    param_font = Font(color="E0E0E0", bold=True)
    note_font  = Font(color="888888", italic=True)
    font_normal = Font(color="E0E0E0")
    font_qty    = Font(color="4A9EFF", bold=True)
    font_buy    = Font(color="3A7D44", bold=True)
    font_sell   = Font(color="C0392B", bold=True)
    font_diff   = Font(color="F5A623", bold=True)
    fill_alt1   = PatternFill("solid", fgColor="1E1E2E")
    fill_alt2   = PatternFill("solid", fgColor="28283C")
    fill_param  = PatternFill("solid", fgColor="2C2C3E")
    fill_green  = PatternFill("solid", fgColor="1F4D2B")
    fill_yellow = PatternFill("solid", fgColor="5C4A1A")
    fill_gray   = PatternFill("solid", fgColor="2A2A3A")
    align_l = Alignment(horizontal="left", vertical="center")
    align_c = Alignment(horizontal="center", vertical="center")

    ws_comp.cell(row=1, column=1, value="Calcul de marge : {} -> {}".format(buy_server, sell_server))
    ws_comp.cell(row=1, column=1).font = title_font
    ws_comp.cell(row=1, column=1).fill = title_fill
    ws_comp.cell(row=1, column=1).alignment = align_l
    ws_comp.merge_cells(start_row=1, start_column=1, end_row=1, end_column=13)

    ws_comp.cell(row=2, column=1, value="Parametre").font = param_font
    ws_comp.cell(row=2, column=2, value="Taxe HDV").font = param_font
    cell_taxe = ws_comp.cell(row=2, column=3, value=float(taxe_hdv))
    cell_taxe.number_format = "0.00%"
    cell_taxe.font = Font(color="F5A623", bold=True)
    cell_taxe.fill = fill_param
    cell_taxe.alignment = align_c
    ws_comp.cell(row=2, column=4, value="<- modifie cette cellule pour changer la taxe").font = note_font

    ws_comp.cell(row=3, column=1, value="Modifie uniquement la colonne Quantite et la Taxe HDV. Le reste se calcule auto.").font = note_font
    ws_comp.merge_cells(start_row=3, start_column=1, end_row=3, end_column=13)

    headers = [
        "Nom item", "Niveau", "Type", "Quantite",
        "Prix " + buy_server, "Cout total",
        "Prix " + sell_server, "Revente brute",
        "Taxe HDV", "Benefice net", "Renta %",
        "Maj " + buy_server, "Maj " + sell_server
    ]
    _style_header_row(ws_comp, headers, row=4)

    widths = [32, 8, 14, 10, 18, 18, 18, 18, 16, 18, 12, 18, 18]
    for col, w in enumerate(widths, 1):
        ws_comp.column_dimensions[get_column_letter(col)].width = w

    rows_to_write = []
    for nom, entry in items.items():
        srv = entry["serveurs"]
        if buy_server not in srv or sell_server not in srv:
            continue
        prix_buy  = srv[buy_server]["prix"]
        prix_sell = srv[sell_server]["prix"]
        qty       = saved_quantities.get(nom, 1)
        cout      = qty * prix_buy
        revente   = qty * prix_sell
        taxe      = revente * float(taxe_hdv)
        benefice  = revente - taxe - cout
        renta     = ((benefice / cout) + 1) if cout > 0 else 0
        rows_to_write.append({
            "nom": nom, "niveau": entry["niveau"], "type": entry["type"],
            "qty": qty, "prix_buy": prix_buy, "prix_sell": prix_sell,
            "renta_sort": renta,
            "ts_buy": srv[buy_server]["ts"], "ts_sell": srv[sell_server]["ts"],
        })

    rows_to_write.sort(key=lambda x: x["renta_sort"], reverse=True)

    start_row = 5
    for i, item in enumerate(rows_to_write):
        r = start_row + i
        base_fill = fill_alt1 if (r % 2 == 0) else fill_alt2

        c = ws_comp.cell(row=r, column=1, value=item["nom"]); c.font = font_normal; c.fill = base_fill; c.alignment = align_l
        c = ws_comp.cell(row=r, column=2, value=item["niveau"]); c.font = font_normal; c.fill = base_fill; c.alignment = align_c
        c = ws_comp.cell(row=r, column=3, value=item["type"]); c.font = font_normal; c.fill = base_fill; c.alignment = align_c
        c = ws_comp.cell(row=r, column=4, value=item["qty"]); c.font = font_qty; c.fill = base_fill; c.alignment = align_c
        c = ws_comp.cell(row=r, column=5, value=item["prix_buy"]); c.font = font_buy; c.fill = base_fill; c.alignment = align_c; c.number_format = "# ### ### ###"
        c = ws_comp.cell(row=r, column=6, value="=D{r}*E{r}".format(r=r)); c.font = font_normal; c.fill = base_fill; c.alignment = align_c; c.number_format = "# ### ### ###"
        c = ws_comp.cell(row=r, column=7, value=item["prix_sell"]); c.font = font_sell; c.fill = base_fill; c.alignment = align_c; c.number_format = "# ### ### ###"
        c = ws_comp.cell(row=r, column=8, value="=D{r}*G{r}".format(r=r)); c.font = font_normal; c.fill = base_fill; c.alignment = align_c; c.number_format = "# ### ### ###"
        c = ws_comp.cell(row=r, column=9, value="=H{r}*$C$2".format(r=r)); c.font = font_normal; c.fill = base_fill; c.alignment = align_c; c.number_format = "# ### ### ###"
        c = ws_comp.cell(row=r, column=10, value="=H{r}-I{r}-F{r}".format(r=r)); c.font = font_diff; c.fill = base_fill; c.alignment = align_c; c.number_format = "# ### ### ###"
        renta_fill = fill_green if item["renta_sort"] >= 2.0 else (fill_yellow if item["renta_sort"] >= 1.3 else fill_gray)
        c = ws_comp.cell(row=r, column=11, value="=IF(F{r}>0,(J{r}/F{r})+1,0)".format(r=r)); c.font = font_diff; c.fill = renta_fill; c.alignment = align_c; c.number_format = "0%"
        c = ws_comp.cell(row=r, column=12, value=item["ts_buy"].strip()); c.font = Font(color="888888"); c.fill = base_fill; c.alignment = align_c
        c = ws_comp.cell(row=r, column=13, value=item["ts_sell"].strip()); c.font = Font(color="888888"); c.fill = base_fill; c.alignment = align_c

    ws_comp.freeze_panes = "A5"

PROMPT = """Tu analyses un screenshot du jeu Dofus (MMORPG).
Cherche les informations d'UN objet visible a l'ecran. L'objet peut etre :
- un equipement (Bottes, Anneau, Coiffe, Cape, Bouclier, Arme, Ceinture, etc.)
- une ressource (Ressource diverse, Mineraie, Plante, Os, Poil, etc.)
- un consommable (Potion, Pain, Pierre d'ame, etc.)
- une carte, une rune, n'importe quel objet ayant un nom et un prix.

Les prix sont visibles dans :
- une infobulle d'objet qui affiche "Prix moyen : XXX"
- la liste de l'Hotel de Vente (colonnes Nom / Niveau / Prix moyen)
- les lots a acheter en bas (Lot 1 = prix unitaire = prix_min_hdv le plus pertinent)

Reponds UNIQUEMENT avec un JSON valide, sans markdown, sans explication, sans backticks.

Format attendu si tu trouves un objet :
{"trouve": true, "nom": "Nom exact", "niveau": "200", "type": "Bottes ou Ressource diverse ou Coiffe ou ...", "prix_moyen": "488 307", "prix_min_hdv": "433 898"}

Le champ prix_min_hdv = le prix du Lot 1 (le moins cher en quantite 1) si visible, sinon le prix moyen.

Si tu ne vois VRAIMENT aucun objet avec son nom et son prix, reponds exactement :
{"trouve": false}
"""

def analyse_screenshot(image, api_key, model_name="gemini-2.5-flash"):
    genai.configure(api_key=api_key)
    model    = genai.GenerativeModel(model_name)
    response = model.generate_content([PROMPT, image])
    raw = response.text.strip()
    if raw.startswith("```"):
        parts = raw.split("```")
        raw = parts[1] if len(parts) > 1 else raw
        if raw.startswith("json"):
            raw = raw[4:]
    return json.loads(raw.strip())

class DofusPricerApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Dofus Pricer")
        self.geometry("680x720")
        self.configure(bg="#1E1E2E")
        self.resizable(False, False)
        self.config_data  = load_config()
        self.listener     = None
        self.running      = False
        self.capture_lock = threading.Lock()
        self.last_capture = ("", "", 0.0)
        self._build_ui()
        self._load_config_into_ui()
        self.protocol("WM_DELETE_WINDOW", self._on_close)

    def _build_ui(self):
        PAD = 14
        BG  = "#1E1E2E"
        BG2 = "#2C2C3E"
        ACC = "#F5A623"
        FG  = "#E0E0E0"

        tk.Label(self, text="Dofus Pricer", font=("Segoe UI", 18, "bold"), bg=BG, fg=ACC).pack(pady=(PAD, 2))
        tk.Label(self, text="Appuie sur la touche configuree pour capturer un prix", font=("Segoe UI", 9), bg=BG, fg="#888").pack()
        tk.Label(self, text="Cle API GRATUITE : aistudio.google.com/app/apikey", font=("Segoe UI", 8), bg=BG, fg="#4A9EFF").pack()

        srv_frame = tk.LabelFrame(self, text=" Capture - serveur actif ", font=("Segoe UI", 9, "bold"), bg=BG2, fg=ACC, bd=1, padx=10, pady=8)
        srv_frame.pack(fill="x", padx=PAD, pady=(8, 4))

        tk.Label(srv_frame, text="Les captures vont sur :", bg=BG2, fg=FG, font=("Segoe UI", 9)).grid(row=0, column=0, sticky="w", pady=4)
        self.server_var = tk.StringVar()
        self.server_combo = ttk.Combobox(srv_frame, textvariable=self.server_var, state="readonly", width=22, font=("Segoe UI", 10, "bold"))
        self.server_combo.grid(row=0, column=1, padx=(8, 4), pady=4)
        self.server_combo.bind("<<ComboboxSelected>>", self._on_server_change)

        tk.Button(srv_frame, text="+ Ajouter", command=self._add_server, bg="#3A3A5C", fg=FG, relief="flat", cursor="hand2", font=("Segoe UI", 8), padx=8).grid(row=0, column=2, padx=2)
        tk.Button(srv_frame, text="Renommer", command=self._rename_server, bg="#3A3A5C", fg=FG, relief="flat", cursor="hand2", font=("Segoe UI", 8), padx=6).grid(row=0, column=3, padx=2)
        tk.Button(srv_frame, text="Supprimer", command=self._remove_server, bg="#5C3A3A", fg=FG, relief="flat", cursor="hand2", font=("Segoe UI", 8), padx=6).grid(row=0, column=4, padx=2)

        marge_frame = tk.LabelFrame(self, text=" Calcul de marge (feuille Comparaison) ", font=("Segoe UI", 9, "bold"), bg=BG2, fg=ACC, bd=1, padx=10, pady=8)
        marge_frame.pack(fill="x", padx=PAD, pady=4)

        tk.Label(marge_frame, text="Acheter sur :", bg=BG2, fg=FG, font=("Segoe UI", 9)).grid(row=0, column=0, sticky="w", pady=4)
        self.buy_var = tk.StringVar()
        self.buy_combo = ttk.Combobox(marge_frame, textvariable=self.buy_var, state="readonly", width=15, font=("Segoe UI", 9, "bold"))
        self.buy_combo.grid(row=0, column=1, padx=(8, 12), pady=4)
        self.buy_combo.bind("<<ComboboxSelected>>", self._on_marge_change)

        tk.Label(marge_frame, text="Vendre sur :", bg=BG2, fg=FG, font=("Segoe UI", 9)).grid(row=0, column=2, sticky="w", pady=4)
        self.sell_var = tk.StringVar()
        self.sell_combo = ttk.Combobox(marge_frame, textvariable=self.sell_var, state="readonly", width=15, font=("Segoe UI", 9, "bold"))
        self.sell_combo.grid(row=0, column=3, padx=(8, 0), pady=4)
        self.sell_combo.bind("<<ComboboxSelected>>", self._on_marge_change)

        tk.Label(marge_frame, text="Taxe HDV (%) :", bg=BG2, fg=FG, font=("Segoe UI", 9)).grid(row=1, column=0, sticky="w", pady=4)
        self.entry_taxe = tk.Entry(marge_frame, width=8, bg="#13131F", fg=ACC, insertbackground=FG, relief="flat", font=("Consolas", 10, "bold"))
        self.entry_taxe.grid(row=1, column=1, sticky="w", padx=(8, 0), pady=4)

        tk.Button(marge_frame, text="Recalculer Excel", command=self._recompute_comparison, bg="#3A7D44", fg="white", relief="flat", cursor="hand2", font=("Segoe UI", 9, "bold"), padx=10).grid(row=1, column=2, columnspan=2, sticky="w", padx=(8,0), pady=4)

        frm = tk.LabelFrame(self, text=" Configuration ", font=("Segoe UI", 9, "bold"), bg=BG2, fg=ACC, bd=1, padx=10, pady=8)
        frm.pack(fill="x", padx=PAD, pady=4)

        tk.Label(frm, text="Cle API Google Gemini :", bg=BG2, fg=FG, font=("Segoe UI", 9)).grid(row=0, column=0, sticky="w", pady=4)
        self.entry_api = tk.Entry(frm, width=44, show="*", bg="#13131F", fg=FG, insertbackground=FG, relief="flat", font=("Consolas", 9))
        self.entry_api.grid(row=0, column=1, columnspan=2, sticky="w", padx=(8,0), pady=4)

        tk.Label(frm, text="Touche hotkey :", bg=BG2, fg=FG, font=("Segoe UI", 9)).grid(row=1, column=0, sticky="w", pady=4)
        self.entry_hotkey = tk.Entry(frm, width=10, bg="#13131F", fg=ACC, insertbackground=FG, relief="flat", font=("Consolas", 10, "bold"))
        self.entry_hotkey.grid(row=1, column=1, sticky="w", padx=(8,0), pady=4)

        self.var_screenshot = tk.BooleanVar()
        tk.Checkbutton(frm, text="Sauvegarder les screenshots", variable=self.var_screenshot, bg=BG2, fg=FG, selectcolor="#13131F", activebackground=BG2, font=("Segoe UI", 9)).grid(row=2, column=0, columnspan=3, sticky="w", pady=2)

        tk.Button(frm, text="Sauvegarder config", command=self._save_config, bg="#3A3A5C", fg=FG, relief="flat", cursor="hand2", font=("Segoe UI", 9), padx=10).grid(row=3, column=0, columnspan=3, sticky="w", pady=(6,0))

        btn_frame = tk.Frame(self, bg=BG)
        btn_frame.pack(pady=10)

        self.btn_start = tk.Button(btn_frame, text="Demarrer l'ecoute", command=self._start_listening, bg="#3A7D44", fg="white", relief="flat", font=("Segoe UI", 10, "bold"), padx=18, pady=6, cursor="hand2")
        self.btn_start.pack(side="left", padx=6)

        self.btn_stop = tk.Button(btn_frame, text="Arreter", command=self._stop_listening, bg="#C0392B", fg="white", relief="flat", font=("Segoe UI", 10, "bold"), padx=18, pady=6, cursor="hand2", state="disabled")
        self.btn_stop.pack(side="left", padx=6)

        tk.Button(btn_frame, text="Ouvrir Excel", command=self._open_excel, bg="#3A3A5C", fg=FG, relief="flat", font=("Segoe UI", 10), padx=12, pady=6, cursor="hand2").pack(side="left", padx=6)

        self.lbl_status = tk.Label(self, text="En attente...", font=("Segoe UI", 10, "bold"), bg=BG, fg="#888")
        self.lbl_status.pack()

        log_frame = tk.LabelFrame(self, text=" Historique des captures ", font=("Segoe UI", 9, "bold"), bg=BG2, fg=ACC, bd=1)
        log_frame.pack(fill="both", expand=True, padx=PAD, pady=(6, PAD))

        self.log_box = scrolledtext.ScrolledText(log_frame, height=8, bg="#13131F", fg=FG, font=("Consolas", 9), relief="flat", state="disabled", insertbackground=FG)
        self.log_box.pack(fill="both", expand=True, padx=4, pady=4)

    def _refresh_server_combo(self):
        servers = self.config_data.get("serveurs", [])
        self.server_combo["values"] = servers
        self.buy_combo["values"]   = servers
        self.sell_combo["values"]  = servers
        cur = self.config_data.get("serveur_actif", "")
        if cur in servers:
            self.server_var.set(cur)
        elif servers:
            self.server_var.set(servers[0])
            self.config_data["serveur_actif"] = servers[0]
        buy = self.config_data.get("buy_server", "")
        if buy not in servers and servers:
            buy = servers[0]
            self.config_data["buy_server"] = buy
        self.buy_var.set(buy)
        sell = self.config_data.get("sell_server", "")
        if sell not in servers and servers:
            sell = servers[-1] if len(servers) > 1 else servers[0]
            self.config_data["sell_server"] = sell
        self.sell_var.set(sell)

    def _on_server_change(self, _evt=None):
        new_srv = self.server_var.get()
        self.config_data["serveur_actif"] = new_srv
        save_config(self.config_data)
        self._log("Serveur actif : " + new_srv)
        if self.running:
            self._set_status("Ecoute active  |  " + new_srv + "  |  touche : " + self.config_data["hotkey"].upper(), "#3A7D44")

    def _on_marge_change(self, _evt=None):
        self.config_data["buy_server"]  = self.buy_var.get()
        self.config_data["sell_server"] = self.sell_var.get()
        save_config(self.config_data)
        self._log("Calcul de marge : " + self.buy_var.get() + " -> " + self.sell_var.get())

    def _recompute_comparison(self):
        try:
            taxe_str = self.entry_taxe.get().strip().replace(",", ".").rstrip("%")
            taxe = float(taxe_str) / 100 if taxe_str else 0.02
        except ValueError:
            messagebox.showwarning("Taxe invalide", "La taxe doit etre un nombre (exemple : 2 pour 2%).")
            return
        self.config_data["taxe_hdv"] = taxe
        self.config_data["buy_server"]  = self.buy_var.get()
        self.config_data["sell_server"] = self.sell_var.get()
        save_config(self.config_data)
        if not DATA_FILE.exists():
            init_excel()
        try:
            wb = openpyxl.load_workbook(DATA_FILE)
            rebuild_comparison(wb, self.config_data["buy_server"], self.config_data["sell_server"], taxe)
            wb.save(DATA_FILE)
            self._log("Feuille Comparaison recalculee : {} -> {} (taxe {:.1%})".format(
                self.config_data["buy_server"], self.config_data["sell_server"], taxe))
        except Exception as e:
            self._log("Erreur recalcul : " + str(e))

    def _add_server(self):
        name = simpledialog.askstring("Ajouter un serveur", "Nom du nouveau serveur :", parent=self)
        if not name:
            return
        name = name.strip()
        if not name:
            return
        if name in self.config_data["serveurs"]:
            messagebox.showinfo("Deja existant", "Ce serveur est deja dans la liste.")
            return
        self.config_data["serveurs"].append(name)
        self.config_data["serveur_actif"] = name
        save_config(self.config_data)
        self._refresh_server_combo()
        self._log("Serveur ajoute : " + name)

    def _rename_server(self):
        old = self.server_var.get()
        if not old:
            return
        new = simpledialog.askstring("Renommer le serveur", "Nouveau nom pour '" + old + "' :", parent=self, initialvalue=old)
        if not new:
            return
        new = new.strip()
        if not new or new == old:
            return
        self.config_data["serveurs"] = [new if s == old else s for s in self.config_data["serveurs"]]
        if self.config_data["serveur_actif"] == old:
            self.config_data["serveur_actif"] = new
        if self.config_data.get("buy_server") == old:
            self.config_data["buy_server"] = new
        if self.config_data.get("sell_server") == old:
            self.config_data["sell_server"] = new
        save_config(self.config_data)
        try:
            if DATA_FILE.exists():
                wb = openpyxl.load_workbook(DATA_FILE)
                ws = wb["Prix Dofus"]
                for row in range(2, ws.max_row + 1):
                    if ws.cell(row=row, column=3).value == old:
                        ws.cell(row=row, column=3, value=new)
                rebuild_comparison(wb, self.config_data["buy_server"], self.config_data["sell_server"], self.config_data["taxe_hdv"])
                wb.save(DATA_FILE)
        except Exception as e:
            self._log("Erreur renommage Excel : " + str(e))
        self._refresh_server_combo()
        self._log("Serveur renomme : " + old + " -> " + new)

    def _remove_server(self):
        srv = self.server_var.get()
        if not srv:
            return
        if len(self.config_data["serveurs"]) <= 1:
            messagebox.showwarning("Impossible", "Tu dois garder au moins un serveur dans la liste.")
            return
        ok = messagebox.askyesno("Supprimer le serveur ?",
            "Supprimer '" + srv + "' de la liste ?\n(les donnees Excel existantes ne sont PAS effacees, elles restent dans l'historique avec le nom du serveur)")
        if not ok:
            return
        self.config_data["serveurs"] = [s for s in self.config_data["serveurs"] if s != srv]
        if self.config_data["serveur_actif"] == srv:
            self.config_data["serveur_actif"] = self.config_data["serveurs"][0]
        if self.config_data.get("buy_server") == srv:
            self.config_data["buy_server"] = self.config_data["serveurs"][0]
        if self.config_data.get("sell_server") == srv:
            self.config_data["sell_server"] = self.config_data["serveurs"][-1]
        save_config(self.config_data)
        self._refresh_server_combo()
        self._log("Serveur supprime : " + srv)

    def _load_config_into_ui(self):
        self.entry_api.insert(0, self.config_data.get("api_key", ""))
        self.entry_hotkey.insert(0, self.config_data.get("hotkey", "f9"))
        self.var_screenshot.set(self.config_data.get("save_screenshot", False))
        self.entry_taxe.insert(0, str(round(self.config_data.get("taxe_hdv", 0.02) * 100, 2)))
        self._refresh_server_combo()

    def _save_config(self):
        self.config_data["api_key"]         = self.entry_api.get().strip()
        self.config_data["hotkey"]          = self.entry_hotkey.get().strip().lower() or "f9"
        self.config_data["save_screenshot"] = self.var_screenshot.get()
        try:
            taxe_str = self.entry_taxe.get().strip().replace(",", ".").rstrip("%")
            self.config_data["taxe_hdv"] = float(taxe_str) / 100 if taxe_str else 0.02
        except ValueError:
            pass
        save_config(self.config_data)
        self._log("Configuration sauvegardee.")

    def _start_listening(self):
        api_key = self.entry_api.get().strip()
        if not api_key:
            messagebox.showwarning("Cle API manquante",
                "Entre ta cle API Google Gemini (gratuite).\n\naistudio.google.com/app/apikey\nConnecte-toi avec Google > Get API Key > Create API Key")
            return
        self._save_config()
        hotkey_str = self.config_data["hotkey"]
        self.running = True
        self.btn_start.config(state="disabled")
        self.btn_stop.config(state="normal")
        self._set_status("Ecoute active  |  " + self.config_data["serveur_actif"] + "  |  touche : " + hotkey_str.upper(), "#3A7D44")

        SPECIAL = {
            "f1": kb.Key.f1, "f2": kb.Key.f2, "f3": kb.Key.f3, "f4": kb.Key.f4,
            "f5": kb.Key.f5, "f6": kb.Key.f6, "f7": kb.Key.f7, "f8": kb.Key.f8,
            "f9": kb.Key.f9, "f10": kb.Key.f10, "f11": kb.Key.f11, "f12": kb.Key.f12,
        }
        target_key  = SPECIAL.get(hotkey_str)
        target_char = None if target_key else hotkey_str

        def on_press(key):
            if not self.running:
                return False
            triggered = False
            if target_key and key == target_key:
                triggered = True
            elif target_char:
                try:
                    if key.char == target_char:
                        triggered = True
                except AttributeError:
                    pass
            if triggered:
                threading.Thread(target=self._do_capture, daemon=True).start()

        self.listener = kb.Listener(on_press=on_press)
        self.listener.start()

    def _stop_listening(self):
        self.running = False
        if self.listener:
            self.listener.stop()
            self.listener = None
        self.btn_start.config(state="normal")
        self.btn_stop.config(state="disabled")
        self._set_status("En attente...", "#888")
        self._log("Ecoute arretee.")

    def _do_capture(self):
        if not self.capture_lock.acquire(blocking=False):
            return
        try:
            serveur = self.config_data.get("serveur_actif", "?")
            self._set_status("Screenshot en cours...", "#F5A623")
            self._log("Capture pour " + serveur + "...")
            img = ImageGrab.grab()

            if self.config_data.get("save_screenshot"):
                shots_dir = Path(__file__).parent / "screenshots"
                shots_dir.mkdir(exist_ok=True)
                fname = shots_dir / ("cap_" + datetime.now().strftime("%Y%m%d_%H%M%S") + ".jpg")
                img.save(str(fname), "JPEG", quality=85)

            self._set_status("Analyse IA (Gemini)...", "#F5A623")
            result = analyse_screenshot(img, self.config_data["api_key"], self.config_data.get("model_gemini", "gemini-2.5-flash"))

            if not result.get("trouve"):
                self._set_status("Aucun equipement detecte", "#C0392B")
                self._log("Aucun equipement visible dans le screenshot.")
                time.sleep(2)
                self._set_status("Ecoute active  |  " + serveur + "  |  touche : " + self.config_data["hotkey"].upper(), "#3A7D44")
                return

            nom        = result.get("nom",         "?")
            niveau     = result.get("niveau",       "")
            type_eq    = result.get("type",         "")
            prix_moyen = result.get("prix_moyen",   "")
            prix_min   = result.get("prix_min_hdv", "")

            last_key, last_prix, last_ts = self.last_capture
            current_key = serveur + "||" + nom
            if current_key == last_key and prix_moyen == last_prix and (time.time() - last_ts) < 8:
                self._log("Doublon ignore : " + nom)
                self._set_status("Doublon ignore", "#F5A623")
                time.sleep(1.5)
                self._set_status("Ecoute active  |  " + serveur + "  |  touche : " + self.config_data["hotkey"].upper(), "#3A7D44")
                return

            self.last_capture = (current_key, prix_moyen, time.time())
            append_row(serveur, nom, niveau, type_eq, prix_moyen, prix_min,
                       self.config_data["buy_server"], self.config_data["sell_server"],
                       self.config_data["taxe_hdv"])

            self._log("OK  [" + serveur + "]  " + nom + "  |  Niv." + str(niveau) + " " + type_eq +
                      "  |  Moy: " + str(prix_moyen) + "  |  Min HDV: " + str(prix_min))
            self._set_status("Capture OK : " + nom + " (" + serveur + ")", "#3A7D44")
            time.sleep(2)
            self._set_status("Ecoute active  |  " + serveur + "  |  touche : " + self.config_data["hotkey"].upper(), "#3A7D44")

        except Exception as e:
            err = str(e).lower()
            if any(x in err for x in ("api_key", "invalid", "permission", "403", "api key")):
                self._set_status("Cle API invalide", "#C0392B")
                self._log("Cle API invalide. Va sur aistudio.google.com/app/apikey")
            else:
                self._set_status("Erreur", "#C0392B")
                self._log("Erreur : " + str(e))
        finally:
            self.capture_lock.release()

    def _set_status(self, text, color="#E0E0E0"):
        self.lbl_status.config(text=text, fg=color)

    def _log(self, msg):
        ts = datetime.now().strftime("%H:%M:%S")
        self.log_box.config(state="normal")
        self.log_box.insert("end", "[" + ts + "] " + msg + "\n")
        self.log_box.see("end")
        self.log_box.config(state="disabled")

    def _open_excel(self):
        init_excel()
        os.startfile(str(DATA_FILE))

    def _on_close(self):
        self._stop_listening()
        self.destroy()

if __name__ == "__main__":
    init_excel()
    app = DofusPricerApp()
    app.mainloop()
