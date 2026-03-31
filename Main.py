"""
Faturas de Cartão – Registro e Histórico (Tkinter + CSV + Matplotlib + PDF)

FUNCIONALIDADES (tudo que você pediu):
- Vários cartões
- Faturas separadas por mês/competência (mm/aaaa) com histórico completo
- Adicionar movimentações (compras) com: CARTÃO; RESPONSÁVEL; DATA; VALOR; PARCELADA?; Nº PARCELAS; COMPETÊNCIA INÍCIO
  - À vista: entra na competência escolhida (por padrão, a competência do topo)
  - Parcelada: deriva parcelas mês a mês a partir da competência escolhida
- Editar movimentação (compra original)
- Excluir movimentação (compra original) — remove todas as parcelas derivadas
- Filtros em tempo real:
  - Busca livre (nome/cartão/descrição/tudo)
  - Responsável
  - Descrição
  - Parceladas / À vista / Todos
  - Faixa de datas (data da compra): de–até (dd/mm/aaaa)
  - Cartão (Todos ou um cartão específico)
- Gráfico: R$ por responsável (competência + filtros atuais)
- Relatório mensal: exportar CSV e PDF (competência + filtros atuais)
- Tabela centralizada (colunas alinhadas ao centro; descrição à esquerda)

Dependências:
  pip install matplotlib reportlab
"""

import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import csv
import os
from datetime import datetime
import matplotlib.pyplot as plt

from reportlab.lib.pagesizes import A4, landscape
from reportlab.pdfgen import canvas

ARQ_COMPRAS = "compras_cartao.csv"
DATE_FMT = "%d/%m/%Y"       # data da compra
COMP_FMT = "%m/%Y"          # competência exibida


# =========================
# Helpers
# =========================
def safe_lower(x) -> str:
    return (x or "").strip().lower()


def parse_date_br(s: str) -> datetime:
    return datetime.strptime(s.strip(), DATE_FMT)


def fmt_date_br(dt: datetime) -> str:
    return dt.strftime(DATE_FMT)


def parse_comp(s: str) -> tuple[int, int]:
    """Aceita 'mm/aaaa' e retorna (mes, ano)."""
    s = s.strip()
    dt = datetime.strptime(s, COMP_FMT)
    return dt.month, dt.year


def fmt_comp(m: int, y: int) -> str:
    return f"{m:02d}/{y}"


def comp_to_key(m: int, y: int) -> str:
    """Chave interna: 'YYYY-MM'."""
    return f"{y:04d}-{m:02d}"


def key_to_comp(k: str) -> tuple[int, int]:
    """'YYYY-MM' -> (mes, ano)."""
    y, m = k.split("-")
    return int(m), int(y)


def add_months(year: int, month: int, delta: int) -> tuple[int, int]:
    """
    Soma delta meses a (year, month) e retorna (new_year, new_month).
    month: 1..12
    """
    idx = (year * 12 + (month - 1)) + delta
    new_year = idx // 12
    new_month = (idx % 12) + 1
    return new_year, new_month


def parse_money(s: str) -> float:
    """
    Aceita: '1234.56', '1.234,56', '1234,56', 'R$ 1.234,56'
    """
    s = s.strip().replace("R$", "").replace(" ", "")
    if not s:
        raise ValueError("Valor vazio.")
    if "," in s and "." in s:
        s = s.replace(".", "").replace(",", ".")
    elif "," in s and "." not in s:
        s = s.replace(",", ".")
    return float(s)


def fmt_money(v: float) -> str:
    s = f"{v:,.2f}"
    s = s.replace(",", "X").replace(".", ",").replace("X", ".")
    return f"R$ {s}"


def today_comp() -> str:
    now = datetime.now()
    return fmt_comp(now.month, now.year)


# >>> NOVO: helper para identificar compras PAGAS pelo texto da descrição
def is_paid_desc(desc: str | None) -> bool:
    """
    Considera a compra 'paga' se a descrição contiver a palavra 'pago'
    (ex.: 'PORTO SEGURO (PAGO)'). Case-insensitive.
    """
    return "pago" in safe_lower(desc or "")


# =========================
# Persistência (compras originais)
# =========================
"""
Armazenamos "compras" (originais) e o app deriva lançamentos por competência.

Campos em compras_cartao.csv:
id, cartao, responsavel, data_compra, valor_total, parcelada(0/1),
parcelas_total, competencia_inicio(YYYY-MM), descricao
"""


def ensure_csv():
    if not os.path.exists(ARQ_COMPRAS):
        with open(ARQ_COMPRAS, "w", newline="", encoding="utf-8") as f:
            w = csv.writer(f)
            w.writerow([
                "id", "cartao", "responsavel", "data_compra",
                "valor_total", "parcelada",
                "parcelas_total", "competencia_inicio",
                "descricao"
            ])


def read_purchases():
    ensure_csv()
    compras = []
    with open(ARQ_COMPRAS, "r", newline="", encoding="utf-8") as f:
        r = csv.DictReader(f)
        for row in r:
            row["valor_total"] = float(row["valor_total"])
            row["parcelada"] = row["parcelada"].strip().lower() in ("1", "true", "sim", "s", "yes", "y")
            row["parcelas_total"] = int(row["parcelas_total"])
            compras.append(row)
    return compras


def write_purchases(compras):
    with open(ARQ_COMPRAS, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow([
            "id", "cartao", "responsavel", "data_compra",
            "valor_total", "parcelada",
            "parcelas_total", "competencia_inicio",
            "descricao"
        ])
        for c in compras:
            w.writerow([
                c["id"],
                c["cartao"],
                c["responsavel"],
                c["data_compra"],
                f"{float(c['valor_total']):.2f}",
                "1" if c["parcelada"] else "0",
                str(int(c["parcelas_total"])),
                c["competencia_inicio"],
                c.get("descricao", ""),
            ])


def next_id(compras):
    if not compras:
        return "1"
    return str(max(int(c["id"]) for c in compras) + 1)


# =========================
# Derivação (lançamentos por competência)
# =========================
def derive_entries_for_comp(compras, comp_key: str, card_filter: str | None = None):
    """
    Retorna lançamentos já na competência:
    dict:
      id_compra, cartao, responsavel, data_compra,
      competencia, valor, tipo, parcela_label, descricao
    """
    entries = []

    for c in compras:
        if card_filter and c["cartao"] != card_filter:
            continue

        cartao = c["cartao"]
        resp = c["responsavel"]
        data_compra = c["data_compra"]
        valor_total = float(c["valor_total"])
        parcelada = bool(c["parcelada"])
        parcelas_total = int(c["parcelas_total"])
        comp_inicio = c["competencia_inicio"]  # YYYY-MM
        desc = c.get("descricao", "")

        if not parcelada:
            # À vista: cai na competência de inicio informada
            if comp_inicio == comp_key:
                entries.append({
                    "id_compra": c["id"],
                    "cartao": cartao,
                    "responsavel": resp,
                    "data_compra": data_compra,
                    "competencia": comp_key,
                    "valor": valor_total,
                    "tipo": "À vista",
                    "parcela_label": "1/1",
                    "descricao": desc,
                })
        else:
            # Parcelada: gera parcelas mês a mês a partir de comp_inicio
            m0, y0 = key_to_comp(comp_inicio)

            # valor da parcela com ajuste na última (arredondamento)
            base = round(valor_total / parcelas_total, 2)
            soma = round(base * parcelas_total, 2)
            ajuste = round(valor_total - soma, 2)

            for i in range(parcelas_total):
                yy, mm = add_months(y0, m0, i)
                ck = comp_to_key(mm, yy)
                if ck != comp_key:
                    continue

                valor_parcela = base
                if i == parcelas_total - 1:
                    valor_parcela = round(base + ajuste, 2)

                entries.append({
                    "id_compra": c["id"],
                    "cartao": cartao,
                    "responsavel": resp,
                    "data_compra": data_compra,
                    "competencia": comp_key,
                    "valor": valor_parcela,
                    "tipo": "Parcelada",
                    "parcela_label": f"{i+1}/{parcelas_total}",
                    "descricao": desc,
                })

    def key_sort(e):
        try:
            return (parse_date_br(e["data_compra"]), int(e["id_compra"]))
        except Exception:
            return (datetime.min, 0)

    entries.sort(key=key_sort)
    return entries


# =========================
# Relatórios
# =========================
def export_csv(path: str, entries: list[dict], comp_str: str, card: str):
    with open(path, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f, delimiter=";")
        w.writerow(["Relatório Mensal", f"Competência: {comp_str}", f"Cartão: {card or 'Todos'}"])
        w.writerow([])
        w.writerow(["ID Compra", "Cartão", "Responsável", "Data compra", "Competência", "Tipo", "Parcela", "Valor", "Descrição"])

        total_aberto = 0.0
        for e in entries:
            w.writerow([
                e["id_compra"], e["cartao"], e["responsavel"], e["data_compra"],
                comp_str, e["tipo"], e["parcela_label"], f"{float(e['valor']):.2f}", e["descricao"]
            ])
            # soma apenas NÃO PAGAS
            if not is_paid_desc(e.get("descricao", "")):
                total_aberto += float(e["valor"])

        w.writerow([])
        w.writerow(["TOTAL EM ABERTO", "", "", "", "", "", "", f"{total_aberto:.2f}", ""])


def export_pdf(path: str, entries: list[dict], comp_str: str, card: str):
    c = canvas.Canvas(path, pagesize=landscape(A4))
    width, height = landscape(A4)

    title = f"Relatório Mensal – Competência {comp_str} – Cartão: {card or 'Todos'}"
    c.setFont("Helvetica-Bold", 14)
    c.drawString(30, height - 35, title)

    c.setFont("Helvetica", 9)
    y = height - 60

    headers = ["ID", "Cartão", "Responsável", "Data", "Tipo", "Parcela", "Valor", "Descrição"]
    col_x = [30, 80, 200, 340, 430, 500, 570, 650]

    c.setFont("Helvetica-Bold", 9)
    for i, h in enumerate(headers):
        c.drawString(col_x[i], y, h)
    y -= 14
    c.setFont("Helvetica", 9)

    def new_page():
        nonlocal y
        c.showPage()
        c.setFont("Helvetica-Bold", 14)
        c.drawString(30, height - 35, title)
        c.setFont("Helvetica-Bold", 9)
        y = height - 60
        for i, h in enumerate(headers):
            c.drawString(col_x[i], y, h)
        y -= 14
        c.setFont("Helvetica", 9)

    total_aberto = 0.0

    for e in entries:
        if y < 40:
            new_page()

        desc = (e["descricao"] or "")
        if len(desc) > 60:
            desc = desc[:60] + "…"

        row = [
            e["id_compra"],
            e["cartao"],
            e["responsavel"],
            e["data_compra"],
            e["tipo"],
            e["parcela_label"],
            fmt_money(float(e["valor"])),
            desc,
        ]
        for i, val in enumerate(row):
            c.drawString(col_x[i], y, str(val))
        # soma apenas NÃO PAGAS
        if not is_paid_desc(e.get("descricao", "")):
            total_aberto += float(e["valor"])
        y -= 12

    y -= 8
    c.setFont("Helvetica-Bold", 11)
    c.drawString(30, y, f"TOTAL EM ABERTO: {fmt_money(total_aberto)}")

    c.save()


# =========================
# App
# =========================
class AppCartao:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("Faturas de Cartão – Registro e Histórico")
        self.root.geometry("1300x700")

        ensure_csv()

        # debounce filtro
        self._after_id = None
        self._delay_ms = 160

        self.compras = []
        self.entries_view = []  # lançamentos filtrados
        self.entries_base = []  # lançamentos por competência+cartão (sem filtros)

        # ====== Topo
        top = ttk.Frame(root)
        top.pack(fill="x", padx=10, pady=10)

        ttk.Label(top, text="Competência (mm/aaaa):").pack(side="left")
        self.var_comp = tk.StringVar(value=today_comp())
        ttk.Entry(top, textvariable=self.var_comp, width=10).pack(side="left", padx=6)

        ttk.Label(top, text="Cartão:").pack(side="left")
        self.var_card = tk.StringVar(value="Todos")
        self.cbo_card = ttk.Combobox(top, textvariable=self.var_card, width=22, state="readonly", values=["Todos"])
        self.cbo_card.pack(side="left", padx=6)

        ttk.Separator(top, orient="vertical").pack(side="left", fill="y", padx=10)

        ttk.Button(top, text="Adicionar compra", command=self.open_add).pack(side="left", padx=4)
        ttk.Button(top, text="Editar compra", command=self.open_edit).pack(side="left", padx=4)
        ttk.Button(top, text="Excluir compra", command=self.delete_purchase).pack(side="left", padx=4)

        ttk.Separator(top, orient="vertical").pack(side="left", fill="y", padx=10)

        ttk.Button(top, text="Relatório (CSV)", command=self.report_csv).pack(side="left", padx=4)
        ttk.Button(top, text="Relatório (PDF)", command=self.report_pdf).pack(side="left", padx=4)

        ttk.Separator(top, orient="vertical").pack(side="left", fill="y", padx=10)

        ttk.Button(top, text="Gráfico por responsável", command=self.graph_by_responsible).pack(side="left", padx=4)
        ttk.Button(top, text="Recarregar", command=self.reload).pack(side="left", padx=4)

        # ====== Filtros (tempo real)
        filters = ttk.LabelFrame(root, text="Filtros em tempo real")
        filters.pack(fill="x", padx=10, pady=(0, 10))

        self.var_search = tk.StringVar()
        self.var_resp = tk.StringVar()
        self.var_desc = tk.StringVar()

        self.var_type = tk.StringVar(value="Todos")  # Todos / Parceladas / À vista
        self.var_dt_from = tk.StringVar()
        self.var_dt_to = tk.StringVar()

        row1 = ttk.Frame(filters)
        row1.pack(fill="x", padx=8, pady=6)

        ttk.Label(row1, text="Busca livre:").pack(side="left")
        ttk.Entry(row1, textvariable=self.var_search, width=38).pack(side="left", padx=6)

        ttk.Label(row1, text="Responsável:").pack(side="left")
        ttk.Entry(row1, textvariable=self.var_resp, width=18).pack(side="left", padx=6)

        ttk.Label(row1, text="Descrição:").pack(side="left")
        ttk.Entry(row1, textvariable=self.var_desc, width=25).pack(side="left", padx=6)

        row2 = ttk.Frame(filters)
        row2.pack(fill="x", padx=8, pady=(0, 8))

        ttk.Label(row2, text="Tipo:").pack(side="left")
        ttk.Combobox(
            row2,
            textvariable=self.var_type,
            width=12,
            state="readonly",
            values=["Todos", "Parceladas", "À vista"]
        ).pack(side="left", padx=6)

        ttk.Label(row2, text="Data compra de:").pack(side="left")
        ttk.Entry(row2, textvariable=self.var_dt_from, width=12).pack(side="left", padx=6)

        ttk.Label(row2, text="até:").pack(side="left")
        ttk.Entry(row2, textvariable=self.var_dt_to, width=12).pack(side="left", padx=6)

        ttk.Button(row2, text="Limpar filtros", command=self.clear_filters).pack(side="left", padx=10)

        # Qualquer mudança -> re-render (com debounce)
        for v in (
            self.var_comp, self.var_card,
            self.var_search, self.var_resp, self.var_desc,
            self.var_type, self.var_dt_from, self.var_dt_to
        ):
            v.trace_add("write", self._schedule_refresh)

        # ====== Tabela (lançamentos da competência)
        cols = ("id_compra", "cartao", "responsavel", "data_compra", "tipo", "parcela", "valor", "descricao")
        self.tree = ttk.Treeview(root, columns=cols, show="headings", height=18)
        self.tree.pack(fill="both", expand=True, padx=10, pady=(0, 10))

        headers = {
            "id_compra": "ID Compra",
            "cartao": "Cartão",
            "responsavel": "Responsável",
            "data_compra": "Data compra",
            "tipo": "Tipo",
            "parcela": "Parcela",
            "valor": "Valor",
            "descricao": "Descrição",
        }
        widths = {
            "id_compra": 90,
            "cartao": 170,
            "responsavel": 170,
            "data_compra": 120,
            "tipo": 120,
            "parcela": 90,
            "valor": 130,
            "descricao": 420,
        }

        # Centralização (como você pediu):
        CENTER_COLS = ("id_compra", "cartao", "responsavel", "data_compra", "tipo", "parcela", "valor")
        for c in cols:
            self.tree.heading(c, text=headers[c], anchor="center")
            if c in CENTER_COLS:
                self.tree.column(c, width=widths[c], anchor="center")
            else:
                self.tree.column(c, width=widths[c], anchor="w")  # descrição à esquerda (melhor leitura)

        # ====== Rodapé
        bottom = ttk.Frame(root)
        bottom.pack(fill="x", padx=10, pady=(0, 10))
        # texto atualizado para deixar claro que é total EM ABERTO
        self.lbl_total = ttk.Label(bottom, text="Total em aberto (não pago): R$ 0,00")
        self.lbl_total.pack(side="left")

        self.reload()

    # ---------------- Debounce
    def _schedule_refresh(self, *_):
        if self._after_id:
            try:
                self.root.after_cancel(self._after_id)
            except Exception:
                pass
        self._after_id = self.root.after(self._delay_ms, self.refresh_view)

    # ---------------- Load/refresh
    def reload(self):
        self.compras = read_purchases()
        self._refresh_card_list()
        self.refresh_view()

    def _refresh_card_list(self):
        cards = sorted({c["cartao"] for c in self.compras if (c.get("cartao") or "").strip()})
        values = ["Todos"] + cards
        self.cbo_card.configure(values=values)
        if self.var_card.get() not in values:
            self.var_card.set("Todos")

    def refresh_view(self):
        self._after_id = None

        comp_str = self.var_comp.get().strip()
        # enquanto digitando: só atualiza quando tiver "mm/aaaa"
        if len(comp_str) != 7:
            return
        try:
            m, y = parse_comp(comp_str)
        except Exception:
            return

        comp_key = comp_to_key(m, y)
        card = self.var_card.get().strip()
        card_filter = None if card == "Todos" else card

        base_entries = derive_entries_for_comp(self.compras, comp_key, card_filter=card_filter)
        self.entries_base = base_entries

        entries = self.apply_filters(base_entries)
        self.entries_view = entries
        self.render(entries)

    def apply_filters(self, entries: list[dict]) -> list[dict]:
        s = safe_lower(self.var_search.get())
        resp = safe_lower(self.var_resp.get())
        desc = safe_lower(self.var_desc.get())
        typ = self.var_type.get().strip()

        # faixa de datas (data da compra)
        dt_from_raw = self.var_dt_from.get().strip()
        dt_to_raw = self.var_dt_to.get().strip()

        dt_from = None
        dt_to = None

        # valida só quando completa "dd/mm/aaaa" (10 chars), pra não ficar travando enquanto digita
        if dt_from_raw and len(dt_from_raw) == 10:
            try:
                dt_from = parse_date_br(dt_from_raw)
            except Exception:
                dt_from = "__INVALID__"

        if dt_to_raw and len(dt_to_raw) == 10:
            try:
                dt_to = parse_date_br(dt_to_raw)
            except Exception:
                dt_to = "__INVALID__"

        filtered = []
        for e in entries:
            # tipo
            if typ == "Parceladas" and e["tipo"] != "Parcelada":
                continue
            if typ == "À vista" and e["tipo"] != "À vista":
                continue

            # responsável/descrição
            if resp and resp not in safe_lower(e["responsavel"]):
                continue
            if desc and desc not in safe_lower(e["descricao"]):
                continue

            # datas inválidas completas => não retorna nada (sem popup)
            if dt_from == "__INVALID__" or dt_to == "__INVALID__":
                continue

            # faixa de datas
            try:
                dcomp = parse_date_br(e["data_compra"])
            except Exception:
                dcomp = None

            if dt_from and dcomp and dcomp < dt_from:
                continue
            if dt_to and dcomp and dcomp > dt_to:
                continue

            # busca livre (em tudo)
            if s:
                blob = " ".join([
                    str(e["id_compra"]),
                    e["cartao"],
                    e["responsavel"],
                    e["data_compra"],
                    e["tipo"],
                    e["parcela_label"],
                    str(e["valor"]),
                    e["descricao"]
                ]).lower()
                if s not in blob:
                    continue

            filtered.append(e)

        return filtered

    def render(self, entries: list[dict]):
        for i in self.tree.get_children():
            self.tree.delete(i)

        total_aberto = 0.0
        for e in entries:
            # soma apenas o que NÃO está marcado como PAGO na descrição
            if not is_paid_desc(e.get("descricao", "")):
                total_aberto += float(e["valor"])

            self.tree.insert("", "end", values=(
                e["id_compra"],
                e["cartao"],
                e["responsavel"],
                e["data_compra"],
                e["tipo"],
                e["parcela_label"],
                fmt_money(float(e["valor"])),
                e["descricao"],
            ))

        self.lbl_total.config(text=f"Total em aberto (não pago): {fmt_money(total_aberto)}")

    # ---------------- Selection
    def selected_purchase_id(self):
        sel = self.tree.selection()
        if not sel:
            return None
        vals = self.tree.item(sel[0], "values")
        return str(vals[0])  # id_compra

    # ---------------- CRUD purchases
    def open_add(self):
        self.purchase_form(mode="add")

    def open_edit(self):
        pid = self.selected_purchase_id()
        if not pid:
            messagebox.showwarning("Atenção", "Selecione uma linha (lançamento) para editar a compra original.")
            return
        self.purchase_form(mode="edit", purchase_id=pid)

    def delete_purchase(self):
        pid = self.selected_purchase_id()
        if not pid:
            messagebox.showwarning("Atenção", "Selecione uma linha para excluir a compra original.")
            return
        if not messagebox.askyesno("Confirmar", "Excluir a compra original? (Remove parcelas/histórico derivados)"):
            return

        compras = read_purchases()
        compras = [c for c in compras if c["id"] != pid]
        write_purchases(compras)
        self.reload()

    def purchase_form(self, mode: str, purchase_id: str | None = None):
        compras = read_purchases()
        reg = None
        if mode == "edit":
            for c in compras:
                if c["id"] == purchase_id:
                    reg = c
                    break
            if not reg:
                messagebox.showerror("Erro", "Compra não encontrada.")
                return

        win = tk.Toplevel(self.root)
        win.title("Adicionar compra" if mode == "add" else f"Editar compra (ID {purchase_id})")
        win.resizable(False, False)

        frm = ttk.Frame(win, padding=12)
        frm.pack(fill="both", expand=True)

        var_cartao = tk.StringVar(value="" if mode == "add" else reg["cartao"])
        var_resp = tk.StringVar(value="" if mode == "add" else reg["responsavel"])
        var_data = tk.StringVar(value=datetime.now().strftime(DATE_FMT) if mode == "add" else reg["data_compra"])
        var_valor = tk.StringVar(value="" if mode == "add" else fmt_money(float(reg["valor_total"])).replace("R$ ", ""))
        var_desc = tk.StringVar(value="" if mode == "add" else reg.get("descricao", ""))

        var_parc = tk.BooleanVar(value=False if mode == "add" else bool(reg["parcelada"]))
        var_parc_total = tk.StringVar(value="1" if mode == "add" else str(int(reg["parcelas_total"])))

        # Competência de início (mm/aaaa):
        # - Add: por padrão, a competência do topo (isso evita "sumir" em outro mês)
        # - Edit: carrega a competência armazenada
        if mode == "add":
            comp_user_default = (self.var_comp.get().strip() or today_comp())
        else:
            m0, y0 = key_to_comp(reg["competencia_inicio"])
            comp_user_default = fmt_comp(m0, y0)

        var_comp_inicio = tk.StringVar(value=comp_user_default)

        r = 0
        ttk.Label(frm, text="Cartão:").grid(row=r, column=0, sticky="w", pady=4)
        ttk.Entry(frm, textvariable=var_cartao, width=34).grid(row=r, column=1, sticky="w"); r += 1

        ttk.Label(frm, text="Responsável:").grid(row=r, column=0, sticky="w", pady=4)
        ttk.Entry(frm, textvariable=var_resp, width=34).grid(row=r, column=1, sticky="w"); r += 1

        ttk.Label(frm, text="Data da compra (dd/mm/aaaa):").grid(row=r, column=0, sticky="w", pady=4)
        ttk.Entry(frm, textvariable=var_data, width=34).grid(row=r, column=1, sticky="w"); r += 1

        ttk.Label(frm, text="Valor total:").grid(row=r, column=0, sticky="w", pady=4)
        ttk.Entry(frm, textvariable=var_valor, width=34).grid(row=r, column=1, sticky="w"); r += 1

        ttk.Label(frm, text="Descrição (opcional):").grid(row=r, column=0, sticky="w", pady=4)
        ttk.Entry(frm, textvariable=var_desc, width=34).grid(row=r, column=1, sticky="w"); r += 1

        ttk.Label(frm, text="Compra parcelada?").grid(row=r, column=0, sticky="w", pady=8)
        ttk.Checkbutton(frm, variable=var_parc).grid(row=r, column=1, sticky="w"); r += 1

        ttk.Label(frm, text="Total de parcelas:").grid(row=r, column=0, sticky="w", pady=4)
        ent_parc_total = ttk.Entry(frm, textvariable=var_parc_total, width=10)
        ent_parc_total.grid(row=r, column=1, sticky="w"); r += 1

        ttk.Label(frm, text="Competência de início (mm/aaaa):").grid(row=r, column=0, sticky="w", pady=4)
        ent_comp = ttk.Entry(frm, textvariable=var_comp_inicio, width=10)
        ent_comp.grid(row=r, column=1, sticky="w"); r += 1

        # IMPORTANTE:
        # - Competência fica SEMPRE habilitada (inclusive à vista)
        # - Só "Total de parcelas" fica habilitado/desabilitado conforme parcelada
        def toggle():
            st = "normal" if var_parc.get() else "disabled"
            ent_parc_total.configure(state=st)
            ent_comp.configure(state="normal")
            if not var_parc.get():
                var_parc_total.set("1")

        var_parc.trace_add("write", lambda *_: toggle())
        toggle()

        btns = ttk.Frame(frm)
        btns.grid(row=r, column=0, columnspan=2, sticky="e", pady=(12, 0))

        def save():
            try:
                cartao = var_cartao.get().strip()
                resp = var_resp.get().strip()
                dt = parse_date_br(var_data.get())
                valor_total = parse_money(var_valor.get())
                desc = var_desc.get().strip()

                if not cartao:
                    raise ValueError("Informe o cartão.")
                if not resp:
                    raise ValueError("Informe o responsável.")
                if valor_total <= 0:
                    raise ValueError("O valor deve ser maior que 0.")

                parcelada = bool(var_parc.get())

                # Sempre usa a competência informada (mm/aaaa) — à vista também
                m0, y0 = parse_comp(var_comp_inicio.get())
                comp_inicio_key = comp_to_key(m0, y0)

                if parcelada:
                    parcelas_total = int(var_parc_total.get().strip() or "0")
                    if parcelas_total < 2:
                        raise ValueError("Se for parcelada, o total de parcelas deve ser >= 2.")
                else:
                    parcelas_total = 1

                if mode == "add":
                    novo = {
                        "id": next_id(compras),
                        "cartao": cartao,
                        "responsavel": resp,
                        "data_compra": fmt_date_br(dt),
                        "valor_total": float(valor_total),
                        "parcelada": parcelada,
                        "parcelas_total": int(parcelas_total),
                        "competencia_inicio": comp_inicio_key,
                        "descricao": desc,
                    }
                    compras.append(novo)
                else:
                    for c in compras:
                        if c["id"] == purchase_id:
                            c.update({
                                "cartao": cartao,
                                "responsavel": resp,
                                "data_compra": fmt_date_br(dt),
                                "valor_total": float(valor_total),
                                "parcelada": parcelada,
                                "parcelas_total": int(parcelas_total),
                                "competencia_inicio": comp_inicio_key,
                                "descricao": desc,
                            })
                            break

                write_purchases(compras)
                self.reload()
                win.destroy()
            except Exception as e:
                messagebox.showerror("Erro", str(e))

        ttk.Button(btns, text="Cancelar", command=win.destroy).pack(side="right", padx=6)
        ttk.Button(btns, text="Salvar", command=save).pack(side="right")
        win.bind("<Return>", lambda e: save())

    # ---------------- Reports
    def report_csv(self):
        entries = self.entries_view
        if not entries:
            messagebox.showinfo("Sem dados", "Não há lançamentos (com os filtros atuais) para exportar.")
            return

        comp_str = self.var_comp.get().strip()
        card = self.var_card.get().strip()
        default_name = f"relatorio_{comp_str.replace('/','-')}_{(card if card!='Todos' else 'todos')}.csv"

        path = filedialog.asksaveasfilename(
            defaultextension=".csv",
            initialfile=default_name,
            filetypes=[("CSV", "*.csv")]
        )
        if not path:
            return

        export_csv(path, entries, comp_str, "" if card == "Todos" else card)
        messagebox.showinfo("OK", f"CSV gerado em:\n{path}")

    def report_pdf(self):
        entries = self.entries_view
        if not entries:
            messagebox.showinfo("Sem dados", "Não há lançamentos (com os filtros atuais) para exportar.")
            return

        comp_str = self.var_comp.get().strip()
        card = self.var_card.get().strip()
        default_name = f"relatorio_{comp_str.replace('/','-')}_{(card if card!='Todos' else 'todos')}.pdf"

        path = filedialog.asksaveasfilename(
            defaultextension=".pdf",
            initialfile=default_name,
            filetypes=[("PDF", "*.pdf")]
        )
        if not path:
            return

        export_pdf(path, entries, comp_str, "" if card == "Todos" else card)
        messagebox.showinfo("OK", f"PDF gerado em:\n{path}")

    # ---------------- Graph
    def graph_by_responsible(self):
        entries = self.entries_view
        if not entries:
            messagebox.showinfo("Sem dados", "Não há lançamentos para plotar.")
            return

        soma = {}
        for e in entries:
            # soma só o que NÃO está pago
            if is_paid_desc(e.get("descricao", "")):
                continue
            r = (e["responsavel"] or "Sem responsável").strip()
            soma[r] = soma.get(r, 0.0) + float(e["valor"])

        if not soma:
            messagebox.showinfo("Sem dados", "Não há lançamentos em aberto para plotar.")
            return

        nomes = list(soma.keys())
        valores = [soma[n] for n in nomes]

        plt.figure()
        plt.bar(nomes, valores)
        plt.ylabel("R$ em aberto (competência filtrada)")
        plt.title("Total em aberto por responsável")
        plt.xticks(rotation=25, ha="right")
        plt.tight_layout()
        plt.show()

    # ---------------- Clear filters
    def clear_filters(self):
        self.var_search.set("")
        self.var_resp.set("")
        self.var_desc.set("")
        self.var_type.set("Todos")
        self.var_dt_from.set("")
        self.var_dt_to.set("")
        self.refresh_view()


if __name__ == "__main__":
    root = tk.Tk()
    style = ttk.Style() 
    try:
        style.theme_use("clam")
    except Exception:
        pass
    AppCartao(root)
    root.mainloop()
