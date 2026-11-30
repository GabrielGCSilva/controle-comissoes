# -*- coding: utf-8 -*-
"""Automação local do Controle de Comissões.

Lê os relatórios de produtos e serviços exportados do Applix, faz uma prévia,
insere lançamentos nas abas dos vendedores e gera uma cópia mensal de fechamento.
As abas Geral e Pagamentos não são editadas.
"""
from __future__ import annotations

import calendar
import copy
import os
import re
import shutil
import unicodedata
from collections import Counter, defaultdict
from datetime import datetime, date, timedelta
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from openpyxl import load_workbook
from openpyxl.formula.translate import Translator
from openpyxl.styles import PatternFill

# Estrutura observada no modelo: dados A:G e L; fórmulas H:K e M:P.
FIRST_DATA_ROW = 19
LAST_DATA_ROW = 118
TEMPLATE_ROW = 19

# Se o nome do vendedor no relatório não corresponder ao nome da aba,
# acrescente um alias aqui. As chaves são normalizadas automaticamente.
ALIASES = {
    "ANDERSON FIGUEIREDO": "ANDERSON",
    "SOLANGE": "SOLANGE",
    "ANDREY SOUZA": "ANDREY",
    "ARTHUR ANDRE": "ARTHUR",
    "GABRIEL MASTROMAURO": "GABRIEL",
    "CAIO VINICIUS": "CAIO",
    "ANE BEATRIZ": "ANE",
    "ANDREIA ANDRADE": "ANDREIA",
    "SUELEN BANQUIERI": "SUELEN",
    "GEISA SILVA": "GEISA",
    "NADGIANNY": "NADGIANNY",
    "GUSTAVO LOPES": "GUSTAVO",  # ficará pendente se a aba não existir
}


def norm(value) -> str:
    if value is None:
        return ""
    s = unicodedata.normalize("NFKD", str(value))
    s = "".join(ch for ch in s if not unicodedata.combining(ch))
    s = re.sub(r"[^A-Z0-9]+", " ", s.upper()).strip()
    return re.sub(r"\s+", " ", s)


def number(value):
    if isinstance(value, (int, float)):
        return float(value)
    if value is None:
        return None
    s = str(value).strip().replace("R$", "").replace(" ", "")
    if not s:
        return None
    # aceita 1.234,56 e 1234.56
    if "," in s:
        s = s.replace(".", "").replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return None


def parse_payment(term, issue_date):
    """Retorna (número de parcelas, primeiro vencimento, erro)."""
    raw = norm(term)
    if not raw:
        return None, None, "Condição de pagamento vazia"
    # Quitado: uma parcela considerada liquidada na data da emissão.
    if raw == "QUITADO":
        return 1, issue_date, None
    if "VISTA" in raw:
        return 1, issue_date, None
    if "CREDITO 1X" in raw or raw in {"1X", "CREDITO"}:
        return 1, issue_date + timedelta(days=30), None
    # Crédito Nx: primeira parcela em 30 dias, demais em intervalos de 30 dias.
    m = re.search(r"CREDITO\s*(\d+)X", raw)
    if m:
        count = int(m.group(1))
        if count > 0:
            return count, issue_date + timedelta(days=30), None
    # Condições parceladas escritas como 30/60/90/120 dias.
    nums = re.findall(r"\d+", raw)
    if "/" in str(term) and len(nums) >= 2:
        days = [int(n) for n in nums]
        # A planilha usa intervalo mensal por parcela; a data inicial segue o primeiro prazo.
        return len(days), issue_date + timedelta(days=days[0]), None
    # Entrada + Nx: entrada não conta como parcela.
    m = re.search(r"(\d+)X", raw)
    if "ENTRADA" in raw and m:
        count = int(m.group(1))
        return count, issue_date + timedelta(days=30), None
    # Prazo único: 10 Dias, 30 Dias, 49 Dias, 60 Dias etc.
    m = re.search(r"(\d+)\s*DIAS?", raw)
    if m:
        days = int(m.group(1))
        if days <= 0:
            return None, None, f"Prazo inválido: {term}"
        return 1, issue_date + timedelta(days=days), None
    # 28/56 dias pode vir separado por barra, já tratado acima.
    return None, None, f"Condição não reconhecida: {term}"


def paid_installments(issue_date, first_due, installment_count, report_date):
    """Conta parcelas com vencimento até a data de geração do relatório.

    Para o plano 28/56, identifica o intervalo de 28 dias pela diferença
    entre emissão e primeiro vencimento. Nos demais planos parcelados,
    aplica intervalos de 30 dias, conforme as regras atuais do controle.
    Isto representa parcelas vencidas, não comprovação de baixa bancária.
    """
    if not issue_date or not first_due or not installment_count:
        return 0
    issue = as_date(issue_date)
    due = as_date(first_due)
    if not issue or not due:
        return 0
    count = max(0, int(float(installment_count)))
    if count == 0:
        return 0
    interval = 28 if count == 2 and (due - issue).days == 28 else 30
    paid = 0
    for index in range(count):
        installment_due = due + timedelta(days=interval * index)
        if installment_due <= report_date:
            paid += 1
        else:
            break
    return paid


def seller_sheet(seller, sheetnames):
    key = norm(seller)
    if not key:
        return None
    target = ALIASES.get(key, key)
    if target in sheetnames:
        return target
    # correspondência exata após normalização, sem atribuir por aproximação parcial.
    matches = [s for s in sheetnames if norm(s) == target]
    return matches[0] if len(matches) == 1 else None


def header_map(ws, header_row=1):
    return {norm(c.value): c.column for c in ws[header_row] if c.value is not None}


def get_col(headers, *names):
    for name in names:
        col = headers.get(norm(name))
        if col:
            return col
    return None


def as_date(value):
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    return None


def read_product_rows(path):
    wb = load_workbook(path, data_only=True)
    ws = wb.active
    h = header_map(ws)
    cols = {
        "seller": get_col(h, "Vendedor"), "nf": get_col(h, "Nota", "NF"),
        "client": get_col(h, "Cliente"), "date": get_col(h, "Emissão", "Emissao"),
        "payment": get_col(h, "Cond. Pagto", "Condição de pagamento"),
        "amount": get_col(h, "Valor Total", "Valor produtos", "Valor"),
    }
    if not all(cols.values()):
        raise ValueError("Relatório de produtos: não encontrei todas as colunas necessárias (Vendedor, Nota, Cliente, Emissão, Cond. Pagto, Valor Total).")
    rows = []
    for r in range(2, ws.max_row + 1):
        issue = as_date(ws.cell(r, cols['date']).value)
        nf = ws.cell(r, cols['nf']).value
        if not issue or nf is None:
            continue
        rows.append({"source": "Produto", "seller": ws.cell(r, cols['seller']).value,
                     "nf": nf, "client": ws.cell(r, cols['client']).value,
                     "date": issue, "payment": ws.cell(r, cols['payment']).value,
                     "type": "Produto", "amount": number(ws.cell(r, cols['amount']).value),
                     "source_row": r})
    wb.close()
    return rows


def read_service_rows(path):
    wb = load_workbook(path, data_only=True)
    ws = wb.active
    h = header_map(ws)
    cols = {
        "seller": get_col(h, "Vendedor"), "nf": get_col(h, "NFSe", "NFS-e", "Nota"),
        "date": get_col(h, "Emissão", "Emissao"), "payment": get_col(h, "Cond. Pagto", "Condição de pagamento"),
        "client": get_col(h, "Cliente"), "description": get_col(h, "Desc. CNAE", "Descrição", "Atividade"),
        "amount": get_col(h, "Vl. Total Serviços", "Valor Total Serviços", "Valor"),
    }
    if not all(cols.values()):
        raise ValueError("Relatório de serviços: não encontrei todas as colunas necessárias (Vendedor, NFSe, Emissão, Cond. Pagto, Cliente, Desc. CNAE, Vl. Total Serviços).")
    rows = []
    for r in range(2, ws.max_row + 1):
        issue = as_date(ws.cell(r, cols['date']).value)
        nf = ws.cell(r, cols['nf']).value
        if not issue or nf is None:
            continue
        desc = norm(ws.cell(r, cols['description']).value)
        # Classificação textual: treinamento/instrução -> Treinamento; demais -> Outros.
        kind = "Treinamento" if any(x in desc for x in ("TREINAMENTO", "INSTRUCAO", "ORIENTACAO PEDAGOGICA")) else "Outros"
        rows.append({"source": "Serviço", "seller": ws.cell(r, cols['seller']).value,
                     "nf": nf, "client": ws.cell(r, cols['client']).value,
                     "date": issue, "payment": ws.cell(r, cols['payment']).value,
                     "type": kind, "amount": number(ws.cell(r, cols['amount']).value),
                     "source_row": r})
    wb.close()
    return rows


def row_is_sale(ws, r):
    return any(ws.cell(r, c).value not in (None, "") for c in (1, 2, 3, 4, 5, 6, 7, 12))


def existing_index(ws):
    idx = defaultdict(list)
    for r in range(FIRST_DATA_ROW, LAST_DATA_ROW + 1):
        if row_is_sale(ws, r):
            key = (norm(ws.cell(r, 3).value), as_date(ws.cell(r, 1).value), norm(ws.cell(r, 2).value))
            idx[key].append(r)
    return idx


def formula_for(template, target_cell):
    value = template.value
    if isinstance(value, str) and value.startswith("="):
        try:
            return Translator(value, origin=template.coordinate).translate_formula(target_cell.coordinate)
        except Exception:
            return value
    return value


def copy_template_row(ws, target_row):
    for col in range(1, 17):
        src = ws.cell(TEMPLATE_ROW, col)
        dst = ws.cell(target_row, col)
        if src.has_style:
            dst._style = copy.copy(src._style)
        if src.number_format:
            dst.number_format = src.number_format
        if src.alignment:
            dst.alignment = copy.copy(src.alignment)
        if src.protection:
            dst.protection = copy.copy(src.protection)
        if col in (8, 9, 10, 11, 13, 14, 15, 16):
            dst.value = formula_for(src, dst)
    if ws.row_dimensions[TEMPLATE_ROW].height:
        ws.row_dimensions[target_row].height = ws.row_dimensions[TEMPLATE_ROW].height


def append_and_sort(ws, new_records, report_date):
    # Captura dados existentes (A:G e L), preservando a quantidade de parcelas pagas.
    records = []
    for r in range(FIRST_DATA_ROW, LAST_DATA_ROW + 1):
        if row_is_sale(ws, r):
            records.append({"date": as_date(ws.cell(r,1).value), "client": ws.cell(r,2).value,
                            "nf": ws.cell(r,3).value, "type": ws.cell(r,4).value,
                            "amount": ws.cell(r,5).value, "count": ws.cell(r,6).value,
                            "due": ws.cell(r,7).value, "paid": ws.cell(r,12).value})
    records.extend(new_records)
    records.sort(key=lambda x: (x["date"] or date.min, (float(x["nf"]) if str(x["nf"]).replace('.','',1).isdigit() else 10**18), norm(x["client"])))
    if len(records) > LAST_DATA_ROW - FIRST_DATA_ROW + 1:
        raise ValueError(f"A aba {ws.title} excedeu a capacidade atual de {LAST_DATA_ROW-FIRST_DATA_ROW+1} vendas. Nenhuma alteração foi gravada nessa aba.")
    # Recria somente o bloco de vendas; linhas são padronizadas pela linha modelo 19.
    for r in range(FIRST_DATA_ROW, LAST_DATA_ROW + 1):
        for c in range(1, 17):
            cell = ws.cell(r,c)
            if c in (1,2,3,4,5,6,7,12):
                cell.value = None
            elif c in (8,9,10,11,13,14,15,16):
                cell.value = formula_for(ws.cell(TEMPLATE_ROW,c), cell)
    for offset, rec in enumerate(records):
        r = FIRST_DATA_ROW + offset
        copy_template_row(ws, r)
        values = [rec["date"], rec["client"], rec["nf"], rec["type"], rec["amount"], rec["count"], rec["due"]]
        for c, value in enumerate(values, 1):
            ws.cell(r,c).value = value
        ws.cell(r,12).value = paid_installments(
            rec["date"], rec["due"], rec["count"], report_date
        )


def sheet_signature(ws):
    cells = tuple(sorted((cell.coordinate, cell.value, cell.style_id, cell.number_format)
                         for cell in ws._cells.values()))
    merges = tuple(sorted(str(rng) for rng in ws.merged_cells.ranges))
    return cells, merges


def process(base_file, product_file, service_file, do_apply=True):
    base = Path(base_file)
    master = base.with_name(base.stem.replace("_MESTRE", "") + "_MESTRE.xlsx")
    if base.name.endswith("_MESTRE.xlsx"):
        master = base
    elif master.exists():
        # Continuidade: se já existe mestre, ele é a fonte da próxima atualização.
        base = master
    wb = load_workbook(base, data_only=False)
    original_general = sheet_signature(wb["Geral"]) if "Geral" in wb.sheetnames else None
    original_payments = sheet_signature(wb["Pagamentos"]) if "Pagamentos" in wb.sheetnames else None

    incoming = read_product_rows(product_file) + read_service_rows(service_file)
    report_date = date.today()
    report = {"incoming": len(incoming), "report_date": report_date, "added": [], "duplicates": [], "pending": [], "conflicts": [], "ignored": []}
    grouped = defaultdict(list)
    affected_sheets = set()
    seen_in_import = set()
    for item in incoming:
        # Regra explícita: Sem duplicata nunca entra na planilha.
        if "SEM DUPLICATA" in norm(item.get("payment")):
            report["ignored"].append((item, "Condição Sem duplicata: lançamento não permitido"))
            continue
        if item["amount"] is None or item["amount"] <= 0:
            report["pending"].append((item, "Valor ausente ou inválido")); continue
        target = seller_sheet(item["seller"], wb.sheetnames)
        if not target:
            report["pending"].append((item, f"Vendedor sem aba correspondente: {item['seller']!r}")); continue
        affected_sheets.add(target)
        count, due, err = parse_payment(item["payment"], item["date"])
        if err:
            report["pending"].append((item, err)); continue
        ws = wb[target]
        key = (target, norm(item["nf"]), item["date"], norm(item["client"]))
        if key in seen_in_import:
            report["duplicates"].append((item, target)); continue
        seen_in_import.add(key)
        local_key = (norm(item["nf"]), item["date"], norm(item["client"]))
        idx = existing_index(ws)
        if local_key in idx:
            report["duplicates"].append((item, target)); continue
        # Mesma NF + data, mas cliente diferente: exige conferência humana.
        same_nf_date = [(k, rows) for k, rows in idx.items() if k[0] == norm(item["nf"]) and k[1] == item["date"]]
        if same_nf_date:
            report["conflicts"].append((item, target, "Mesmo número de nota e data com cliente diferente")); continue
        grouped[target].append({"date": item["date"], "client": item["client"], "nf": item["nf"],
                                "type": item["type"], "amount": item["amount"], "count": count,
                                "due": datetime.combine(due, datetime.min.time()),
                                "paid": paid_installments(item["date"], due, count, report_date)})
        report["added"].append((item, target))

    if do_apply:
        # Todas as abas são validadas antes de gravar o arquivo final.
        for name in affected_sheets:
            records = grouped[name]
            if len([r for r in range(FIRST_DATA_ROW, LAST_DATA_ROW+1) if row_is_sale(wb[name], r)]) + len(records) > LAST_DATA_ROW-FIRST_DATA_ROW+1:
                raise ValueError(f"A aba {name} não tem espaço para todos os lançamentos. Nenhum arquivo foi salvo.")
        for name in affected_sheets:
            append_and_sort(wb[name], grouped[name], report_date)
        # Verificação explícita: as abas proibidas não podem ter sido alteradas.
        if original_general is not None and sheet_signature(wb["Geral"]) != original_general:
            raise RuntimeError("A aba Geral foi alterada inesperadamente. Operação cancelada.")
        if original_payments is not None and sheet_signature(wb["Pagamentos"]) != original_payments:
            raise RuntimeError("A aba Pagamentos foi alterada inesperadamente. Operação cancelada.")
        wb.calculation.fullCalcOnLoad = True
        wb.calculation.forceFullCalc = True
        wb.calculation.calcMode = "auto"
        wb.save(master)
        # Cópia mensal de fechamento: guarda o estado integral do mestre sem sobrescrever um fechamento anterior.
        ref = wb["Regras"]["B3"].value if "Regras" in wb.sheetnames else None
        if isinstance(ref, datetime):
            month_key = ref.strftime("%Y-%m")
        else:
            month_key = datetime.now().strftime("%Y-%m")
        archive_dir = master.parent / "Fechamentos" / month_key
        archive_dir.mkdir(parents=True, exist_ok=True)
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        archive = archive_dir / f"Controle_Comissoes_{month_key}_fechamento_{stamp}.xlsx"
        shutil.copy2(master, archive)
        report["master"] = str(master)
        report["archive"] = str(archive)
    wb.close()
    return report


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Automatizador de Comissões")
        self.geometry("820x600")
        self.minsize(760, 520)
        self.paths = {"base": tk.StringVar(), "prod": tk.StringVar(), "serv": tk.StringVar()}
        self._build()

    def _build(self):
        root = ttk.Frame(self, padding=18); root.pack(fill="both", expand=True)
        ttk.Label(root, text="Automatizador de Comissões", font=("Segoe UI", 17, "bold")).pack(anchor="w")
        ttk.Label(root, text="Selecione a planilha mestre/modelo e os dois relatórios exportados do Applix.", wraplength=760).pack(anchor="w", pady=(4,14))
        fields = [("Planilha de comissões (modelo ou mestre)", "base", ("Excel", "*.xlsx")),
                  ("Relatório de notas fiscais de produtos", "prod", ("Excel", "*.xlsx")),
                  ("Relatório de faturamento de serviços", "serv", ("Excel", "*.xlsx"))]
        for label, key, _ in fields:
            line = ttk.Frame(root); line.pack(fill="x", pady=6)
            ttk.Label(line, text=label, width=39).pack(side="left")
            ttk.Entry(line, textvariable=self.paths[key]).pack(side="left", fill="x", expand=True, padx=8)
            ttk.Button(line, text="Procurar", command=lambda k=key: self.choose(k)).pack(side="right")
        ttk.Separator(root).pack(fill="x", pady=14)
        ttk.Label(root, text="Regras de segurança", font=("Segoe UI", 11, "bold")).pack(anchor="w")
        rules = ("• Não altera as abas Geral e Pagamentos.\n"
                 "• Não atribui vendas quando o vendedor não tem aba correspondente.\n"
                 "• Ignora sempre lançamentos com condição Sem duplicata.\n"
                  "• Não inclui outras condições de pagamento que não consegue interpretar.\n"
                 "• Mantém as fórmulas das linhas e ordena por data e número da nota.\n"
                 "• Cria uma cópia mensal em Fechamentos\\AAAA-MM.")
        ttk.Label(root, text=rules, justify="left").pack(anchor="w", pady=(5,12))
        bar = ttk.Frame(root); bar.pack(fill="x")
        ttk.Button(bar, text="1. Analisar / prévia", command=self.preview).pack(side="left")
        ttk.Button(bar, text="2. Atualizar planilha", command=self.apply).pack(side="left", padx=10)
        self.output = tk.Text(root, height=15, wrap="word", font=("Consolas", 9))
        self.output.pack(fill="both", expand=True, pady=(12,0))
        self.write("Selecione os três arquivos para começar. A prévia não altera nenhum arquivo.\n")

    def choose(self, key):
        path = filedialog.askopenfilename(filetypes=[("Arquivos Excel", "*.xlsx")])
        if path: self.paths[key].set(path)

    def write(self, text):
        self.output.insert("end", text); self.output.see("end")

    def validate(self):
        missing = [k for k,v in self.paths.items() if not v.get() or not Path(v.get()).exists()]
        if missing:
            messagebox.showerror("Arquivos faltando", "Selecione todos os três arquivos válidos.")
            return False
        return True

    def preview(self):
        if not self.validate(): return
        try:
            # Simulação: processa em memória e descarta sem salvar.
            rep = process(self.paths['base'].get(), self.paths['prod'].get(), self.paths['serv'].get(), do_apply=False)
            self.show_report(rep, preview=True)
        except Exception as e:
            messagebox.showerror("Erro na análise", str(e))

    def apply(self):
        if not self.validate(): return
        if not messagebox.askyesno("Confirmar atualização", "A automação vai atualizar somente as abas dos vendedores e criar o arquivo mestre/cópia mensal. O arquivo original não será sobrescrito. Continuar?"):
            return
        try:
            rep = process(self.paths['base'].get(), self.paths['prod'].get(), self.paths['serv'].get(), do_apply=True)
            self.show_report(rep, preview=False)
            messagebox.showinfo("Concluído", f"Mestre salvo em:\n{rep['master']}\n\nFechamento mensal:\n{rep['archive']}")
        except Exception as e:
            messagebox.showerror("Erro na atualização", str(e))

    def show_report(self, rep, preview):
        self.output.delete("1.0", "end")
        title = "PRÉVIA — nenhum arquivo foi alterado\n" if preview else "RESULTADO DA ATUALIZAÇÃO\n"
        self.write(title + "="*62 + "\n")
        self.write(f"Data de referência das parcelas: {rep['report_date'].strftime('%d/%m/%Y')}\n")
        self.write(f"Linhas lidas: {rep['incoming']}\nIncluídas: {len(rep['added'])}\nDuplicadas: {len(rep['duplicates'])}\nIgnoradas: {len(rep.get('ignored', []))}\nPendências: {len(rep['pending'])}\nConflitos: {len(rep['conflicts'])}\n\n")
        for item, sheet in rep['added']:
            self.write(f"INCLUIR | {sheet} | {item['date']} | NF {item['nf']} | {item['client']} | R$ {item['amount']:,.2f}\n")
        for item, sheet in rep['duplicates']:
            self.write(f"DUPLICADA | {sheet} | NF {item['nf']} | {item['client']}\n")
        for item, reason in rep.get("ignored", []):
            self.write(f"IGNORADA | {item['source']} | NF {item['nf']} | vendedor={item['seller']!r} | {reason}\n")
        for item, reason in rep['pending']:
            self.write(f"PENDÊNCIA | {item['source']} | NF {item['nf']} | vendedor={item['seller']!r} | {reason}\n")
        for item, sheet, reason in rep['conflicts']:
            self.write(f"CONFLITO | {sheet} | NF {item['nf']} | {reason}\n")
        if not preview:
            self.write(f"\nMESTRE: {rep['master']}\nFECHAMENTO: {rep['archive']}\n")


if __name__ == "__main__":
    App().mainloop()
