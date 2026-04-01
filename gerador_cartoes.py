"""
╔══════════════════════════════════════════════════════════════════╗
║         Gerador de Cartões de Aniversário Corporativo            ║
║         Versão 3.0                                               ║
║         Autor: Gio                                               ║
╚══════════════════════════════════════════════════════════════════╝

Dependências:
  pip install pillow pandas openpyxl reportlab
"""

import os
import re
import tkinter as tk
from tkinter import colorchooser, filedialog, messagebox, ttk
from dataclasses import dataclass

import pandas as pd
from PIL import Image, ImageDraw, ImageFont, ImageTk

try:
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.lib.utils import ImageReader
    from reportlab.pdfgen import canvas as rl_canvas
    REPORTLAB_OK = True
except ImportError:
    REPORTLAB_OK = False

# ─────────────────────────────────────────────────────────────────
#  CONSTANTES
# ─────────────────────────────────────────────────────────────────

MESES_PT = {
    0:  "Todos os meses",
    1:  "Janeiro",  2: "Fevereiro", 3:  "Marco",    4:  "Abril",
    5:  "Maio",     6: "Junho",     7:  "Julho",     8:  "Agosto",
    9:  "Setembro", 10: "Outubro",  11: "Novembro",  12: "Dezembro",
}
MESES_PT_LOWER = {
    1:"janeiro",2:"fevereiro",3:"março",4:"abril",5:"maio",6:"junho",
    7:"julho",8:"agosto",9:"setembro",10:"outubro",11:"novembro",12:"dezembro",
}

FONT_OPTIONS = [
    "Arial", "Arial Bold", "Arial Italic", "Arial Bold Italic",
    "Times New Roman", "Times New Roman Bold",
    "Courier New", "Trebuchet MS", "Verdana", "Georgia",
    "DejaVu Sans", "DejaVu Sans Bold",
    "Calibri", "Segoe UI", "Tahoma",
]

FONT_FILES = {
    "Arial":                ["arial.ttf",   "LiberationSans-Regular.ttf",  "DejaVuSans.ttf"],
    "Arial Bold":           ["arialbd.ttf", "LiberationSans-Bold.ttf",     "DejaVuSans-Bold.ttf"],
    "Arial Italic":         ["ariali.ttf",  "LiberationSans-Italic.ttf",   "DejaVuSans-Oblique.ttf"],
    "Arial Bold Italic":    ["arialbi.ttf", "LiberationSans-BoldItalic.ttf"],
    "Times New Roman":      ["times.ttf",   "LiberationSerif-Regular.ttf", "DejaVuSerif.ttf"],
    "Times New Roman Bold": ["timesbd.ttf", "LiberationSerif-Bold.ttf",    "DejaVuSerif-Bold.ttf"],
    "Courier New":          ["cour.ttf",    "LiberationMono-Regular.ttf",  "DejaVuSansMono.ttf"],
    "Trebuchet MS":         ["trebuc.ttf",  "DejaVuSans.ttf"],
    "Verdana":              ["verdana.ttf", "DejaVuSans.ttf"],
    "Georgia":              ["georgia.ttf", "DejaVuSerif.ttf"],
    "DejaVu Sans":          ["DejaVuSans.ttf",
                             "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"],
    "DejaVu Sans Bold":     ["DejaVuSans-Bold.ttf",
                             "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"],
    "Calibri":              ["calibri.ttf", "arial.ttf"],
    "Segoe UI":             ["segoeui.ttf", "arial.ttf"],
    "Tahoma":               ["tahoma.ttf",  "arial.ttf"],
}

COLORS = {
    "bg":          "#F0F4FA",
    "topbar":      "#0D1B2A",
    "topbar_sub":  "#8DA4BF",
    "sidebar_bg":  "#FFFFFF",
    "content_bg":  "#FFFFFF",
    "panel_bg":    "#F5F7FA",
    "border":      "#DDE3ED",
    "text_dark":   "#0D1B2A",
    "text_mid":    "#3D5166",
    "text_muted":  "#7A90A6",
    "accent":      "#1A56DB",
    "accent_dark": "#1344B5",
    "badge_bg":    "#E0EAFF",
    "badge_fg":    "#1A56DB",
    "danger":      "#DC2626",
}


# ─────────────────────────────────────────────────────────────────
#  ESTILO DE TEXTO
# ─────────────────────────────────────────────────────────────────

@dataclass
class TextStyle:
    font_name: str = "Arial Bold"
    size:      int = 48
    color:     str = "#FFFFFF"

    def describe(self) -> str:
        return f"{self.font_name}  •  {self.size}px  •  {self.color}"


# ─────────────────────────────────────────────────────────────────
#  CARD RENDERER
# ─────────────────────────────────────────────────────────────────

class CardRenderer:

    _font_cache: dict = {}

    DEFAULT_BLOCKS = {
        "pg":   (0.5, 0.78),
        "nome": (0.5, 0.88),
    }

    @classmethod
    def default_positions(cls, width: int, height: int) -> dict:
        return {
            k: (int(fx * width), int(fy * height))
            for k, (fx, fy) in cls.DEFAULT_BLOCKS.items()
        }

    @classmethod
    def get_font(cls, font_name: str, size: int) -> ImageFont.FreeTypeFont:
        key = (font_name, size)
        if key in cls._font_cache:
            return cls._font_cache[key]
        candidates = FONT_FILES.get(font_name, []) + ["arial.ttf", "DejaVuSans.ttf"]
        font = ImageFont.load_default()
        for path in candidates:
            try:
                font = ImageFont.truetype(path, size=size)
                break
            except Exception:
                continue
        cls._font_cache[key] = font
        return font

    @staticmethod
    def format_date_pt(valor) -> str:
        if pd.isna(valor):
            return ""
        data = pd.to_datetime(valor, errors="coerce", dayfirst=True)
        if pd.isna(data):
            return str(valor)
        return f"{data.day} de {MESES_PT_LOWER[data.month]}"

    @classmethod
    def render(
        cls,
        image_path: str,
        nome: str,
        posto: str,
        positions: dict,
        style_pg:   TextStyle,
        style_nome: TextStyle,
    ) -> tuple:
        base = Image.open(image_path).convert("RGBA")
        nome_completo = f"{posto} {nome}".strip() if posto else nome

        card = base.copy()
        draw = ImageDraw.Draw(card)

        def draw_centered(text: str, style: TextStyle, key: str):
            if not text:
                return
            font = cls.get_font(style.font_name, style.size)
            x_center, y = positions[key]
            bb = draw.textbbox((0, 0), text, font=font)
            tw = bb[2] - bb[0]
            th = bb[3] - bb[1]
            draw.text((x_center - tw // 2, y - th // 2), text,
                      font=font, fill=style.color)

        if posto:
            draw_centered(posto, style_pg, "pg")
        draw_centered(nome, style_nome, "nome")

        return card.convert("RGB"), nome_completo


# ─────────────────────────────────────────────────────────────────
#  UTILITÁRIOS DE DADOS
# ─────────────────────────────────────────────────────────────────

def normalize_col(value: str) -> str:
    texto = str(value).strip().lower()
    for k, v in {"a":"a","a":"a","a":"a","a":"a","e":"e","e":"e",
                 "i":"i","o":"o","o":"o","o":"o","u":"u","c":"c",
                 "á":"a","à":"a","â":"a","ã":"a","é":"e","ê":"e",
                 "í":"i","ó":"o","ô":"o","õ":"o","ú":"u","ç":"c"}.items():
        texto = texto.replace(k, v)
    return re.sub(r"\s+", " ", texto)


def load_dataframe(path: str) -> pd.DataFrame:
    ext = os.path.splitext(path)[1].lower()
    if ext == ".csv":
        df = None
        for enc in ("utf-8", "utf-8-sig", "latin1"):
            try:
                df = pd.read_csv(path, encoding=enc)
                break
            except UnicodeDecodeError:
                continue
        if df is None:
            raise ValueError("Não foi possível decodificar o CSV.")
    elif ext in (".xlsx", ".xls"):
        df = pd.read_excel(path)
    else:
        raise ValueError("Formato não suportado. Use .xlsx, .xls ou .csv")

    if df.empty:
        raise ValueError("A planilha está vazia.")

    normalized = {normalize_col(c): c for c in df.columns}
    col_nome = normalized.get("nome")
    col_data = normalized.get("data de aniversario")
    col_pg   = normalized.get("p/g") or normalized.get("pg")

    if not col_nome or not col_data:
        raise ValueError(
            "Colunas obrigatórias não encontradas.\n"
            "Use exatamente: P/G | Nome | Data de Aniversario"
        )

    df = df.copy()
    df["_col_nome"] = col_nome
    df["_col_data"] = col_data
    df["_col_pg"]   = col_pg
    df = df[df[col_nome].notna()].reset_index(drop=True)

    if df.empty:
        raise ValueError("Nenhum registro válido na coluna 'Nome'.")

    df["_mes"] = pd.to_datetime(
        df[col_data], errors="coerce", dayfirst=True
    ).dt.month

    return df


# ─────────────────────────────────────────────────────────────────
#  WIDGET: PAINEL DE FORMATAÇÃO
# ─────────────────────────────────────────────────────────────────

class TextFormatPanel(tk.Frame):
    """
    Painel compacto: fonte (combobox) + tamanho (spinbox) + cor (botão).
    Chama on_change() em cada alteração para atualizar o preview em tempo real.
    """

    def __init__(self, parent, style: TextStyle, on_change, bg: str, **kwargs):
        super().__init__(parent, bg=bg, **kwargs)
        self._style     = style
        self._on_change = on_change
        self._bg        = bg

        # Row 0 — labels
        tk.Label(self, text="Fonte", bg=bg, fg=COLORS["text_muted"],
                 font=("Segoe UI", 8)).grid(row=0, column=0, sticky="w")
        tk.Label(self, text="Tamanho", bg=bg, fg=COLORS["text_muted"],
                 font=("Segoe UI", 8)).grid(row=0, column=1, sticky="w", padx=(10, 0))
        tk.Label(self, text="Cor", bg=bg, fg=COLORS["text_muted"],
                 font=("Segoe UI", 8)).grid(row=0, column=2, sticky="w", padx=(10, 0))

        # Row 1 — controls
        self._font_var = tk.StringVar(value=style.font_name)
        font_cb = ttk.Combobox(self, textvariable=self._font_var,
                               values=FONT_OPTIONS, state="readonly", width=16)
        font_cb.grid(row=1, column=0, sticky="ew", pady=(2, 6))
        font_cb.bind("<<ComboboxSelected>>", self._on_font)

        self._size_var = tk.IntVar(value=style.size)
        size_sp = tk.Spinbox(
            self, from_=8, to=300, textvariable=self._size_var, width=5,
            font=("Segoe UI", 10), command=self._on_size,
            bg="#FFFFFF", relief="flat",
            highlightthickness=1, highlightbackground=COLORS["border"]
        )
        size_sp.grid(row=1, column=1, sticky="w", padx=(10, 0), pady=(2, 6))
        size_sp.bind("<FocusOut>", self._on_size)
        size_sp.bind("<Return>",   self._on_size)

        self._color_btn = tk.Button(
            self, width=4, relief="flat", cursor="hand2",
            bg=style.color, activebackground=style.color,
            command=self._pick_color,
            highlightthickness=1, highlightbackground=COLORS["border"]
        )
        self._color_btn.grid(row=1, column=2, sticky="w", padx=(10, 0), pady=(2, 6))

        # Row 2 — descrição
        self._desc_var = tk.StringVar(value=style.describe())
        tk.Label(self, textvariable=self._desc_var, bg=bg,
                 fg=COLORS["text_muted"], font=("Segoe UI", 7),
                 wraplength=270).grid(row=2, column=0, columnspan=3, sticky="w")

        self.columnconfigure(0, weight=1)

    def _on_font(self, _=None):
        self._style.font_name = self._font_var.get()
        self._refresh(); self._on_change()

    def _on_size(self, _=None):
        try:
            self._style.size = max(8, min(int(self._size_var.get()), 300))
        except (ValueError, tk.TclError):
            pass
        self._refresh(); self._on_change()

    def _pick_color(self):
        result = colorchooser.askcolor(color=self._style.color,
                                       title="Escolher cor do texto")
        if result and result[1]:
            self._style.color = result[1]
            self._color_btn.configure(bg=result[1], activebackground=result[1])
            self._refresh(); self._on_change()

    def _refresh(self):
        self._desc_var.set(self._style.describe())


# ─────────────────────────────────────────────────────────────────
#  APLICAÇÃO PRINCIPAL
# ─────────────────────────────────────────────────────────────────

class BirthdayApp:

    PREVIEW_MAX = (820, 560)

    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("Gerador de Cartões de Aniversário — v3.0")
        self.root.geometry("1380x820")
        self.root.minsize(1150, 700)
        self.root.configure(bg=COLORS["bg"])

        # Dados
        self.image_path:    str | None          = None
        self.excel_path:    str | None          = None
        self.df_full:       pd.DataFrame | None = None
        self.df_view:       pd.DataFrame | None = None
        self.preview_index: int                 = 0
        self.preview_photo: ImageTk.PhotoImage | None = None

        # Estilos de texto (mutados pelos painéis)
        self.style_pg   = TextStyle(font_name="Arial Bold", size=36, color="#FFFFFF")
        self.style_nome = TextStyle(font_name="Arial Bold", size=52, color="#FFFFFF")

        # Drag & drop
        self._drag_start:    tuple | None = None
        self._drag_block:    str | None   = None
        self._positions:     dict | None  = None
        self._preview_scale: float        = 1.0
        self._preview_origin: tuple       = (0, 0)
        self._img_size:       tuple       = (1, 1)

        self._setup_styles()
        self._build_ui()

    # ── ESTILOS TTK ──────────────────────────────────────────────

    def _setup_styles(self):
        s = ttk.Style()
        s.theme_use("clam")

        def cfg(name, **kw): s.configure(name, **kw)

        cfg("Primary.TButton",   font=("Segoe UI", 10, "bold"), padding=(14, 10),
            background=COLORS["accent"], foreground="#FFFFFF", borderwidth=0, relief="flat")
        s.map("Primary.TButton",
              background=[("active", COLORS["accent_dark"]), ("pressed", COLORS["accent_dark"])])

        cfg("Secondary.TButton", font=("Segoe UI", 10), padding=(12, 9),
            background="#E4EBF5", foreground=COLORS["text_dark"], borderwidth=0, relief="flat")
        s.map("Secondary.TButton",
              background=[("active", "#D0DAF0"), ("pressed", "#C4D0E8")])

        cfg("Ghost.TButton", font=("Segoe UI", 10), padding=(10, 8),
            background=COLORS["panel_bg"], foreground=COLORS["text_dark"],
            borderwidth=0, relief="flat")
        s.map("Ghost.TButton",
              background=[("active", COLORS["border"]), ("pressed", COLORS["border"])])

        cfg("Danger.TButton", font=("Segoe UI", 10), padding=(12, 9),
            background="#FEE2E2", foreground=COLORS["danger"], borderwidth=0, relief="flat")
        s.map("Danger.TButton",
              background=[("active", "#FECACA"), ("pressed", "#FECACA")])

        cfg("TCombobox", fieldbackground="#FFFFFF", background="#FFFFFF",
            foreground=COLORS["text_dark"], selectbackground=COLORS["accent"],
            font=("Segoe UI", 10))

    # ── BUILD UI ─────────────────────────────────────────────────

    def _build_ui(self):
        shell = tk.Frame(self.root, bg=COLORS["bg"])
        shell.pack(fill="both", expand=True)

        self._build_topbar(shell)

        body = tk.Frame(shell, bg=COLORS["bg"])
        body.pack(fill="both", expand=True, padx=18, pady=18)
        body.columnconfigure(1, weight=1)
        body.rowconfigure(0, weight=1)

        # Sidebar scrollável
        sb_outer = tk.Frame(body, bg=COLORS["sidebar_bg"],
                            highlightthickness=1, highlightbackground=COLORS["border"])
        sb_outer.grid(row=0, column=0, sticky="ns", padx=(0, 16))
        self._build_sidebar_scrollable(sb_outer)

        # Área de preview
        content = tk.Frame(body, bg=COLORS["content_bg"],
                           highlightthickness=1, highlightbackground=COLORS["border"])
        content.grid(row=0, column=1, sticky="nsew")
        self._build_content(content)

    def _build_topbar(self, parent):
        bar = tk.Frame(parent, bg=COLORS["topbar"])
        bar.pack(fill="x")
        inner = tk.Frame(bar, bg=COLORS["topbar"])
        inner.pack(side="left", padx=28, pady=16)
        tk.Label(inner, text="Gerador de Cartões de Aniversário",
                 bg=COLORS["topbar"], fg="#FFFFFF",
                 font=("Georgia", 17, "bold")).pack(anchor="w")
        tk.Label(inner,
                 text="Arraste P/G e Nome livremente • Configure cor, fonte e tamanho de cada campo",
                 bg=COLORS["topbar"], fg=COLORS["topbar_sub"],
                 font=("Segoe UI", 10)).pack(anchor="w", pady=(3, 0))

    def _build_sidebar_scrollable(self, outer):
        canvas = tk.Canvas(outer, bg=COLORS["sidebar_bg"],
                           highlightthickness=0, width=310)
        sb = ttk.Scrollbar(outer, orient="vertical", command=canvas.yview)
        canvas.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        canvas.pack(side="left", fill="both", expand=True)

        frame = tk.Frame(canvas, bg=COLORS["sidebar_bg"])
        win   = canvas.create_window((0, 0), window=frame, anchor="nw")

        def on_frame(_=None):
            canvas.configure(scrollregion=canvas.bbox("all"))
        def on_canvas(e):
            canvas.itemconfig(win, width=e.width)

        frame.bind("<Configure>", on_frame)
        canvas.bind("<Configure>", on_canvas)
        canvas.bind_all("<MouseWheel>",
                        lambda e: canvas.yview_scroll(int(-1*(e.delta/120)), "units"))

        self._build_sidebar(frame)

    def _build_sidebar(self, pad):
        bg = COLORS["sidebar_bg"]
        P  = 16  # padding lateral padrão

        def section(label: str):
            tk.Frame(pad, bg=COLORS["border"], height=1).pack(fill="x", pady=10)
            tk.Label(pad, text=label, bg=COLORS["badge_bg"], fg=COLORS["badge_fg"],
                     font=("Segoe UI", 8, "bold"), padx=7, pady=3).pack(anchor="w", padx=P)
            tk.Frame(pad, bg=bg, height=6).pack()

        def row_frame():
            f = tk.Frame(pad, bg=bg)
            f.pack(fill="x", padx=P)
            return f

        # ── Cabeçalho
        tk.Frame(pad, bg=bg, height=6).pack()
        tk.Label(pad, text="Operações", bg=bg, fg=COLORS["text_dark"],
                 font=("Georgia", 12, "bold")).pack(anchor="w", padx=P)
        tk.Label(pad, text="Carregue os arquivos, configure\nos textos e exporte.",
                 bg=bg, fg=COLORS["text_mid"], font=("Segoe UI", 10),
                 justify="left").pack(anchor="w", padx=P, pady=(4, 0))

        # ── Arquivos
        section("ARQUIVOS")
        r = row_frame()
        ttk.Button(r, text="Imagem base",
                   command=self.load_image, style="Primary.TButton").pack(fill="x", pady=(0, 6))
        ttk.Button(r, text="Planilha",
                   command=self.load_excel, style="Secondary.TButton").pack(fill="x")
        tk.Frame(pad, bg=bg, height=4).pack()
        self.image_name_var = tk.StringVar(value="Imagem: não selecionada")
        self.excel_name_var = tk.StringVar(value="Planilha: não selecionada")
        tk.Label(pad, textvariable=self.image_name_var, bg=bg, fg=COLORS["text_mid"],
                 font=("Segoe UI", 8), wraplength=280, justify="left").pack(anchor="w", padx=P)
        tk.Label(pad, textvariable=self.excel_name_var, bg=bg, fg=COLORS["text_mid"],
                 font=("Segoe UI", 8), wraplength=280, justify="left").pack(anchor="w", padx=P, pady=(3, 0))

        # ── Formatação P/G
        section("FORMATAÇÃO — P/G")
        TextFormatPanel(pad, style=self.style_pg,
                        on_change=self.refresh_preview, bg=bg).pack(fill="x", padx=P)

        # ── Formatação Nome
        section("FORMATAÇÃO — NOME")
        TextFormatPanel(pad, style=self.style_nome,
                        on_change=self.refresh_preview, bg=bg).pack(fill="x", padx=P)

        # ── Filtro por mês
        section("FILTRO POR MÊS")
        r2 = row_frame()
        self.month_var = tk.StringVar(value="Todos os meses")
        cb = ttk.Combobox(r2, textvariable=self.month_var,
                          values=list(MESES_PT.values()),
                          state="readonly", style="TCombobox")
        cb.pack(fill="x")
        cb.bind("<<ComboboxSelected>>", self._on_month_filter)
        self.filter_count_var = tk.StringVar(value="")
        tk.Label(pad, textvariable=self.filter_count_var, bg=bg,
                 fg=COLORS["text_muted"], font=("Segoe UI", 9)).pack(anchor="w", padx=P, pady=(4, 0))

        # ── Navegação
        section("NAVEGAÇÃO")
        r3 = row_frame()
        ttk.Button(r3, text="◀  Anterior",
                   command=self.preview_previous, style="Ghost.TButton").pack(
            side="left", expand=True, fill="x", padx=(0, 4))
        ttk.Button(r3, text="Próximo  ▶",
                   command=self.preview_next, style="Ghost.TButton").pack(
            side="left", expand=True, fill="x")
        tk.Frame(pad, bg=bg, height=6).pack()
        row_frame2 = row_frame()
        ttk.Button(row_frame2, text="Resetar posições",
                   command=self._reset_offset, style="Danger.TButton").pack(fill="x")

        # ── Exportar
        section("EXPORTAR")
        r5 = row_frame()
        ttk.Button(r5, text="Gerar PNGs",
                   command=self.generate_pngs, style="Primary.TButton").pack(fill="x", pady=(0, 8))
        if REPORTLAB_OK:
            ttk.Button(r5, text="Exportar PDF multipágina",
                       command=self.generate_pdf, style="Secondary.TButton").pack(fill="x")
        else:
            tk.Label(r5, text="PDF indisponível\npip install reportlab",
                     bg="#FEF9C3", fg="#92400E",
                     font=("Segoe UI", 8), justify="center",
                     padx=8, pady=6).pack(fill="x")

        tk.Frame(pad, bg=bg, height=24).pack()  # padding inferior

    def _build_content(self, parent):
        inner = tk.Frame(parent, bg=COLORS["content_bg"])
        inner.pack(fill="both", expand=True, padx=18, pady=18)
        inner.rowconfigure(1, weight=1)
        inner.columnconfigure(0, weight=1)

        # Header
        header = tk.Frame(inner, bg=COLORS["content_bg"])
        header.grid(row=0, column=0, sticky="ew", pady=(0, 12))
        header.columnconfigure(0, weight=1)

        left = tk.Frame(header, bg=COLORS["content_bg"])
        left.grid(row=0, column=0, sticky="w")
        tk.Label(left, text="Pré-visualização do cartão",
                 bg=COLORS["content_bg"], fg=COLORS["text_dark"],
                 font=("Georgia", 13, "bold")).pack(anchor="w")
        tk.Label(left,
                 text="Clique e arraste P/G ou Nome para reposicionar livremente.",
                 bg=COLORS["content_bg"], fg=COLORS["text_muted"],
                 font=("Segoe UI", 10)).pack(anchor="w", pady=(3, 0))

        right = tk.Frame(header, bg=COLORS["content_bg"])
        right.grid(row=0, column=1, sticky="e")
        self.counter_var = tk.StringVar(value="Registro: -- / --")
        self.status_var  = tk.StringVar(value="Sistema pronto")
        tk.Label(right, textvariable=self.counter_var,
                 bg=COLORS["content_bg"], fg=COLORS["text_dark"],
                 font=("Segoe UI", 10, "bold")).pack(anchor="e")
        tk.Label(right, textvariable=self.status_var,
                 bg=COLORS["content_bg"], fg=COLORS["text_muted"],
                 font=("Segoe UI", 9)).pack(anchor="e", pady=(3, 0))

        # Canvas
        cf = tk.Frame(inner, bg=COLORS["panel_bg"],
                      highlightthickness=1, highlightbackground=COLORS["border"])
        cf.grid(row=1, column=0, sticky="nsew")
        cf.rowconfigure(0, weight=1)
        cf.columnconfigure(0, weight=1)

        self.canvas = tk.Canvas(cf, bg=COLORS["panel_bg"],
                                cursor="arrow", highlightthickness=0)
        self.canvas.grid(row=0, column=0, sticky="nsew")
        self._canvas_img_id = None

        self.canvas.bind("<ButtonPress-1>",  self._drag_start_cb)
        self.canvas.bind("<B1-Motion>",       self._drag_move_cb)
        self.canvas.bind("<ButtonRelease-1>", self._drag_end_cb)
        self.canvas.bind("<Motion>",          self._hover_cb)

    # ── CARREGAMENTO ─────────────────────────────────────────────

    def load_image(self):
        path = filedialog.askopenfilename(
            title="Selecionar imagem base",
            filetypes=[("Imagens", "*.png *.jpg *.jpeg *.webp")]
        )
        if not path:
            return
        self.image_path = path
        with Image.open(path) as img:
            self._img_size = img.size
        self._init_positions()
        self.image_name_var.set(f"Imagem: {os.path.basename(path)}")
        self.status_var.set("Imagem base carregada")
        self.refresh_preview()

    def load_excel(self):
        path = filedialog.askopenfilename(
            title="Selecionar planilha",
            filetypes=[("Planilhas", "*.xlsx *.xls *.csv")]
        )
        if not path:
            return
        try:
            self.df_full       = load_dataframe(path)
            self.df_view       = self.df_full.copy()
            self.excel_path    = path
            self.preview_index = 0
            self.month_var.set("Todos os meses")
            self.excel_name_var.set(f"Planilha: {os.path.basename(path)}")
            self._update_filter_count()
            self.status_var.set(f"{len(self.df_full)} registro(s) carregado(s)")
            self.refresh_preview()
        except Exception as e:
            self.excel_path = None
            self.df_full = self.df_view = None
            self.excel_name_var.set("Planilha: não selecionada")
            self.status_var.set("Falha ao carregar a planilha")
            messagebox.showerror("Erro ao carregar planilha", str(e))

    # ── FILTRO ───────────────────────────────────────────────────

    def _on_month_filter(self, _=None):
        if self.df_full is None:
            return
        sel     = self.month_var.get()
        mes_num = next((k for k, v in MESES_PT.items() if v == sel), 0)
        self.df_view = (
            self.df_full.copy() if mes_num == 0
            else self.df_full[self.df_full["_mes"] == mes_num].reset_index(drop=True)
        )
        self.preview_index = 0
        self._update_filter_count()
        self.refresh_preview()

    def _update_filter_count(self):
        if self.df_full is None:
            self.filter_count_var.set(""); return
        total   = len(self.df_full)
        visible = len(self.df_view) if self.df_view is not None else total
        self.filter_count_var.set(
            f"{total} registro(s) no total" if visible == total
            else f"{visible} de {total} registro(s)"
        )

    # ── DRAG & DROP ──────────────────────────────────────────────

    def _init_positions(self):
        w, h = self._img_size
        self._positions = {
            k: list(pos)
            for k, pos in CardRenderer.default_positions(w, h).items()
        }

    def _canvas_to_image(self, cx, cy):
        ox, oy = self._preview_origin
        s = self._preview_scale or 1.0
        return int((cx - ox) / s), int((cy - oy) / s)

    def _hit_block(self, ix, iy):
        if not self._positions:
            return None
        best, best_d = None, 60
        for key, (bx, by) in self._positions.items():
            d = ((ix - bx) ** 2 + (iy - by) ** 2) ** 0.5
            if d < best_d:
                best, best_d = key, d
        return best

    def _drag_start_cb(self, event):
        ix, iy = self._canvas_to_image(event.x, event.y)
        self._drag_block = self._hit_block(ix, iy)
        self._drag_start = (event.x, event.y)

    def _drag_move_cb(self, event):
        if not self._drag_start or not self._drag_block:
            return
        sx, sy = self._drag_start
        s = self._preview_scale or 1.0
        pos = self._positions[self._drag_block]
        pos[0] += int((event.x - sx) / s)
        pos[1] += int((event.y - sy) / s)
        self._drag_start = (event.x, event.y)
        self._render_preview_fast()

    def _drag_end_cb(self, _=None):
        self._drag_start = self._drag_block = None

    def _hover_cb(self, event):
        if not self._positions:
            return
        ix, iy = self._canvas_to_image(event.x, event.y)
        self.canvas.configure(cursor="hand2" if self._hit_block(ix, iy) else "arrow")

    def _reset_offset(self):
        if self._img_size == (1, 1) and self.image_path:
            with Image.open(self.image_path) as img:
                self._img_size = img.size
        self._init_positions()
        self.refresh_preview()
        self.status_var.set("Posições resetadas")

    # ── PREVIEW ──────────────────────────────────────────────────

    def _current_row(self):
        if self.df_view is None or self.df_view.empty:
            return None
        return self.df_view.iloc[self.preview_index]

    def _build_card_for_row(self, row=None):
        if not self.image_path:
            raise ValueError("Selecione uma imagem base.")

        if row is not None:
            nome  = str(row[row["_col_nome"]]).strip()
            posto = ""
            if row["_col_pg"]:
                val = row[row["_col_pg"]]
                posto = "" if pd.isna(val) else str(val).strip()
        else:
            nome, posto = "Nome Exemplo", "P/G"

        if self._positions is None:
            if self._img_size == (1, 1):
                with Image.open(self.image_path) as img:
                    self._img_size = img.size
            self._init_positions()

        return CardRenderer.render(
            self.image_path, nome, posto,
            positions={k: tuple(v) for k, v in self._positions.items()},
            style_pg=self.style_pg,
            style_nome=self.style_nome,
        )

    def _render_preview_fast(self):
        try:
            card, _ = self._build_card_for_row(self._current_row())
            self._display_card_on_canvas(card)
        except Exception:
            pass

    def refresh_preview(self):
        if not self.image_path:
            self._clear_canvas()
            self.counter_var.set("Registro: -- / --")
            return
        try:
            row = self._current_row()
            card, nome_completo = self._build_card_for_row(row)
            self._display_card_on_canvas(card)
            if row is not None and self.df_view is not None:
                self.counter_var.set(f"Registro: {self.preview_index + 1} / {len(self.df_view)}")
                self.status_var.set(f"Preview: {nome_completo}")
            else:
                self.counter_var.set("Registro: modelo")
                self.status_var.set("Preview de exemplo")
        except Exception as e:
            self._clear_canvas()
            self.status_var.set("Erro no preview")
            messagebox.showerror("Erro", str(e))

    def _display_card_on_canvas(self, card):
        cw = self.canvas.winfo_width()  or self.PREVIEW_MAX[0]
        ch = self.canvas.winfo_height() or self.PREVIEW_MAX[1]
        img = card.copy()
        img.thumbnail((cw - 4, ch - 4), Image.LANCZOS)
        ow, _ = card.size
        pw, ph = img.size
        self._preview_scale = pw / ow
        x_c, y_c = cw // 2, ch // 2
        self._preview_origin = (x_c - pw // 2, y_c - ph // 2)
        self.preview_photo = ImageTk.PhotoImage(img)
        self.canvas.delete("all")
        self._canvas_img_id = self.canvas.create_image(
            x_c, y_c, image=self.preview_photo, anchor="center"
        )

    def _clear_canvas(self):
        self.canvas.delete("all")
        cw = self.canvas.winfo_width()  or 820
        ch = self.canvas.winfo_height() or 560
        self.canvas.create_text(cw // 2, ch // 2,
                                text="Aguardando imagem base e planilha…",
                                fill=COLORS["text_muted"], font=("Segoe UI", 14))

    # ── NAVEGAÇÃO ────────────────────────────────────────────────

    def _check_loaded(self):
        if self.df_view is None or self.df_view.empty:
            messagebox.showwarning("Aviso", "Carregue a planilha para navegar.")
            return False
        return True

    def preview_next(self):
        if not self._check_loaded(): return
        self.preview_index = (self.preview_index + 1) % len(self.df_view)
        self.refresh_preview()

    def preview_previous(self):
        if not self._check_loaded(): return
        self.preview_index = (self.preview_index - 1) % len(self.df_view)
        self.refresh_preview()

    # ── EXPORTAÇÃO ───────────────────────────────────────────────

    def _validate_export(self):
        if not self.image_path or self.df_view is None or self.df_view.empty:
            messagebox.showerror("Exportação indisponível",
                                 "Selecione a imagem base e uma planilha válida.")
            return False
        return True

    def _iter_cards(self):
        for _, row in self.df_view.iterrows():
            yield self._build_card_for_row(row)

    def _safe_filename(self, nome_completo, index):
        safe = re.sub(r"[^A-Za-z0-9_\-]", "", "_".join(nome_completo.split()))
        return safe or f"cartao_{index + 1}"

    def generate_pngs(self):
        if not self._validate_export(): return
        output_dir = filedialog.askdirectory(title="Selecionar pasta de saída")
        if not output_dir: return
        try:
            total = 0
            for i, (card, nome) in enumerate(self._iter_cards()):
                card.save(os.path.join(output_dir,
                          self._safe_filename(nome, i) + ".png"), format="PNG")
                total += 1
            self.status_var.set(f"{total} PNG(s) gerado(s)")
            messagebox.showinfo("Concluído",
                                f"{total} cartão(ões) PNG gerado(s) em:\n{output_dir}")
        except Exception as e:
            self.status_var.set("Erro ao gerar PNGs")
            messagebox.showerror("Erro", str(e))

    def generate_pdf(self):
        if not REPORTLAB_OK:
            messagebox.showerror("Erro", "ReportLab não instalado.\npip install reportlab")
            return
        if not self._validate_export(): return
        out_path = filedialog.asksaveasfilename(
            title="Salvar PDF", defaultextension=".pdf",
            filetypes=[("PDF", "*.pdf")], initialfile="cartoes_aniversario.pdf"
        )
        if not out_path: return
        try:
            import io
            page_w, page_h = landscape(A4)
            c = rl_canvas.Canvas(out_path, pagesize=(page_w, page_h))
            total = 0
            for card, _ in self._iter_cards():
                margin = 30
                iw, ih = card.size
                scale  = min((page_w - 2*margin) / iw, (page_h - 2*margin) / ih)
                dw, dh = iw * scale, ih * scale
                buf = io.BytesIO()
                card.save(buf, format="PNG"); buf.seek(0)
                c.drawImage(ImageReader(buf),
                            (page_w - dw) / 2, (page_h - dh) / 2,
                            width=dw, height=dh)
                c.showPage(); total += 1
            c.save()
            self.status_var.set(f"PDF com {total} página(s) gerado")
            messagebox.showinfo("Concluído",
                                f"PDF com {total} cartão(ões) salvo em:\n{out_path}")
        except Exception as e:
            self.status_var.set("Erro ao gerar PDF")
            messagebox.showerror("Erro", str(e))


# ─────────────────────────────────────────────────────────────────
#  ENTRY POINT
# ─────────────────────────────────────────────────────────────────

if __name__ == "__main__":
    root = tk.Tk()
    app = BirthdayApp(root)
    root.mainloop()
    