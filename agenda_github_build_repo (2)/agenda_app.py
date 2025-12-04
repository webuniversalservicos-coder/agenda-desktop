import tkinter as tk
from tkinter import ttk, filedialog, messagebox, simpledialog
import pandas as pd
import datetime as dt
import os

DATA_FILE = "Agenda.xlsx"

def parse_date(s):
    if not s or pd.isna(s): return None
    if isinstance(s, (dt.date, dt.datetime)): return s
    s = str(s)
    for fmt in ("%d/%m/%Y","%Y-%m-%d","%d-%m-%Y"):
        try:
            return dt.datetime.strptime(s, fmt).date()
        except:
            pass
    try:
        return pd.to_datetime(s).date()
    except:
        return None

class AgendaApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Agenda - Desktop")
        self.geometry("1100x700")
        # load data
        if os.path.exists(DATA_FILE):
            self.df = pd.read_excel(DATA_FILE, sheet_name=0)
        else:
            self.df = pd.DataFrame()
        self.df.fillna("", inplace=True)
        self.columns = list(self.df.columns) if len(self.df.columns)>0 else ["DATA","DIA","DESCRIÇÃO","EMPRESA","VALOR","PARCELAS","TIPO","STATUS"]
        # UI
        top = ttk.Frame(self)
        top.pack(fill="x", padx=8, pady=6)
        ttk.Label(top, text="Mês (YYYY-MM):").pack(side="left")
        self.month_var = tk.StringVar(value=dt.date.today().strftime("%Y-%m"))
        ttk.Entry(top, textvariable=self.month_var, width=10).pack(side="left", padx=4)
        ttk.Button(top, text="Aplicar", command=self.render).pack(side="left", padx=6)
        ttk.Button(top, text="Adicionar evento", command=self.open_add).pack(side="left", padx=6)
        ttk.Button(top, text="Exportar XLSX", command=self.export_xlsx).pack(side="left", padx=6)
        self.hide_paid = tk.BooleanVar()
        ttk.Checkbutton(top, text="Ocultar pagos", variable=self.hide_paid, command=self.render).pack(side="left", padx=6)
        ttk.Label(top, text="Pesquisar:").pack(side="left", padx=6)
        self.search_var = tk.StringVar()
        ttk.Entry(top, textvariable=self.search_var, width=30).pack(side="left")
        ttk.Button(top, text="Buscar", command=self.render).pack(side="left", padx=4)

        # summary card
        self.summary = ttk.Label(self, text="", background="#eef5ff", anchor="w", padding=8)
        self.summary.pack(fill="x", padx=8, pady=6)

        cols = self.columns + ["DATA_PAGAMENTO"]
        self.tree = ttk.Treeview(self, columns=cols, show="headings")
        for c in cols:
            self.tree.heading(c, text=c)
            self.tree.column(c, width=130, anchor="w")
        self.tree.pack(fill="both", expand=True, padx=8, pady=6)
        self.tree.bind("<Double-1>", self.on_double)

        bottom = ttk.Frame(self)
        bottom.pack(fill="x", padx=8, pady=6)
        ttk.Button(bottom, text="Marcar pago (linha selecionada)", command=self.mark_paid).pack(side="left", padx=4)
        ttk.Button(bottom, text="Gerar parcelas (linha selecionada)", command=self.gen_parcels).pack(side="left", padx=4)
        ttk.Button(bottom, text="Gerar recorrência (linha selecionada)", command=self.gen_recurrence).pack(side="left", padx=4)
        ttk.Button(bottom, text="Salvar alterações (sobrescrever xlsx)", command=self.save_back).pack(side="right", padx=4)

        self.render()

    def render(self):
        for i in self.tree.get_children():
            self.tree.delete(i)
        month = self.month_var.get().strip()
        hide_paid = self.hide_paid.get()
        q = self.search_var.get().strip().lower()
        total = 0.0
        totals_by_company = {}
        rows = []
        for idx, row in self.df.iterrows():
            d = parse_date(row[self.columns[0]])
            if d is None: continue
            if month:
                try:
                    ym = d.strftime("%Y-%m")
                    if ym != month:
                        continue
                except:
                    continue
            status = str(row.get("STATUS",""))
            if hide_paid and status.lower()=="sim": continue
            hay = " ".join([str(row.get(c,"")) for c in self.columns]).lower()
            if q and q not in hay: continue
            rows.append((idx, row))
        rows_sorted = sorted(rows, key=lambda x: parse_date(x[1][self.columns[0]]) or dt.date.max)
        for idx, row in rows_sorted:
            values = [row.get(c,"") for c in self.columns]
            values.append(row.get("DATA_PAGAMENTO",""))
            try:
                val = float(str(row.get("VALOR","")).replace(",",".")) if row.get("VALOR","")!="" else 0.0
            except:
                val = 0.0
            total += val
            comp = row.get("EMPRESA","(sem empresa)")
            totals_by_company[comp] = totals_by_company.get(comp,0.0)+val
            tags = ()
            d = parse_date(row[self.columns[0]])
            if d and d < dt.date.today() and str(row.get("STATUS","")).lower()!="sim":
                tags = ("overdue",)
            self.tree.insert("", "end", iid=str(idx), values=values, tags=tags)
        self.tree.tag_configure("overdue", background="#ffe5e5")
        summary_text = f"Total do mês: R$ {total:.2f}    Eventos: {len(rows_sorted)}    "
        summary_text += " | ".join([f\"{k}: R$ {v:.2f}\" for k,v in list(totals_by_company.items())[:8]])
        self.summary.config(text=summary_text)

    def open_add(self):
        AddDialog(self)

    def on_double(self, event):
        item = self.tree.focus()
        if not item: return
        idx = int(item)
        EditDialog(self, idx)

    def mark_paid(self):
        item = self.tree.focus()
        if not item:
            messagebox.showwarning("Aviso","Selecione uma linha.")
            return
        idx = int(item)
        if "STATUS" in self.df.columns:
            self.df.at[idx, "STATUS"] = "Sim"
            self.df.at[idx, "DATA_PAGAMENTO"] = dt.date.today().isoformat()
            self.render()

    def gen_parcels(self):
        item = self.tree.focus()
        if not item:
            messagebox.showwarning("Aviso","Selecione uma linha.")
            return
        idx = int(item)
        parc = str(self.df.at[idx, "PARCELAS"])
        if "/" not in parc:
            messagebox.showwarning("Aviso","PARCELAS não no formato X/Y.")
            return
        parts = parc.split("/")
        cur = int(parts[0]); tot = int(parts[1])
        d0 = parse_date(self.df.at[idx, self.columns[0]])
        for i in range(1, tot-cur+1):
            new = self.df.loc[idx].copy()
            new["PARCELAS"] = f"{cur+i}/{tot}"
            dnew = d0 + pd.DateOffset(months=i)
            new[self.columns[0]] = dnew.strftime("%d/%m/%Y")
            self.df = self.df.append(new, ignore_index=True)
        self.df.reset_index(drop=True, inplace=True)
        self.render()

    def gen_recurrence(self):
        item = self.tree.focus()
        if not item:
            messagebox.showwarning("Aviso","Selecione uma linha.")
            return
        idx = int(item)
        n = simpledialog.askinteger("Recorrência","Quantos meses gerar?", initialvalue=12, minvalue=1, maxvalue=120)
        if not n: return
        d0 = parse_date(self.df.at[idx, self.columns[0]])
        for i in range(1, n+1):
            new = self.df.loc[idx].copy()
            dnew = d0 + pd.DateOffset(months=i)
            new[self.columns[0]] = dnew.strftime("%d/%m/%Y")
            self.df = self.df.append(new, ignore_index=True)
        self.df.reset_index(drop=True, inplace=True)
        self.render()

    def export_xlsx(self):
        path = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel files","*.xlsx")])
        if not path: return
        try:
            self.df.to_excel(path, index=False)
            messagebox.showinfo("Exportado", f"Exportado para {path}")
        except Exception as e:
            messagebox.showerror("Erro", str(e))

    def save_back(self):
        path = filedialog.asksaveasfilename(defaultextension=".xlsx", initialfile=DATA_FILE, filetypes=[("Excel files","*.xlsx")])
        if not path: return
        try:
            self.df.to_excel(path, index=False)
            messagebox.showinfo("Salvo", f"Salvo em {path}")
        except Exception as e:
            messagebox.showerror("Erro", str(e))

class AddDialog(tk.Toplevel):
    def __init__(self, parent):
        super().__init__(parent)
        self.title("Adicionar Evento")
        self.transient(parent)
        self.grab_set()
        nb = ttk.Notebook(self)
        nb.pack(fill="both", expand=True, padx=8, pady=8)
        frame1 = ttk.Frame(nb); frame2 = ttk.Frame(nb)
        nb.add(frame1, text="Geral"); nb.add(frame2, text="Financeiro")
        ttk.Label(frame1, text="Data (dd/mm/yyyy):").grid(row=0,column=0,sticky="w")
        self.e_data = ttk.Entry(frame1); self.e_data.grid(row=0,column=1,sticky="w")
        ttk.Label(frame1, text="Empresa:").grid(row=1,column=0,sticky="w")
        self.e_empresa = ttk.Entry(frame1); self.e_empresa.grid(row=1,column=1,sticky="w")
        ttk.Label(frame1, text="Descrição:").grid(row=2,column=0,sticky="w")
        self.e_desc = ttk.Entry(frame1); self.e_desc.grid(row=2,column=1,sticky="we")
        ttk.Label(frame2, text="Valor:").grid(row=0,column=0,sticky="w")
        self.e_valor = ttk.Entry(frame2); self.e_valor.grid(row=0,column=1,sticky="w")
        ttk.Label(frame2, text="Parcelas:").grid(row=1,column=0,sticky="w")
        self.e_parc = ttk.Entry(frame2); self.e_parc.grid(row=1,column=1,sticky="w")
        ttk.Label(frame2, text="Tipo:").grid(row=2,column=0,sticky="w")
        self.e_tipo = ttk.Combobox(frame2, values=["Recorrente","Extraordinário"]); self.e_tipo.grid(row=2,column=1,sticky="w")
        ttk.Label(frame2, text="Pago?").grid(row=3,column=0,sticky="w")
        self.e_status = ttk.Combobox(frame2, values=["Sim","Não"]); self.e_status.grid(row=3,column=1,sticky="w")
        btn_frame = ttk.Frame(self); btn_frame.pack(fill="x", pady=8)
        ttk.Button(btn_frame, text="Salvar", command=self.save).pack(side="right", padx=6)
        ttk.Button(btn_frame, text="Cancelar", command=self.destroy).pack(side="right")
    def save(self):
        parent = self.master
        new = {}
        cols = parent.columns
        new_row = {c: "" for c in cols}
        new_row[cols[0]] = self.e_data.get()
        if "EMPRESA" in cols: new_row["EMPRESA"] = self.e_empresa.get()
        if "DESCRIÇÃO" in cols: new_row["DESCRIÇÃO"] = self.e_desc.get()
        if "VALOR" in cols: new_row["VALOR"] = self.e_valor.get()
        if "PARCELAS" in cols: new_row["PARCELAS"] = self.e_parc.get()
        if "TIPO" in cols: new_row["TIPO"] = self.e_tipo.get()
        if "STATUS" in cols: new_row["STATUS"] = self.e_status.get()
        parent.df = parent.df.append(new_row, ignore_index=True)
        parent.render()
        self.destroy()

class EditDialog(tk.Toplevel):
    def __init__(self, parent, idx):
        super().__init__(parent)
        self.title("Editar Evento")
        self.transient(parent)
        self.grab_set()
        self.idx = idx
        cols = parent.columns
        self.entries = {}
        for i, c in enumerate(cols):
            ttk.Label(self, text=c).grid(row=i, column=0, sticky="w")
            e = ttk.Entry(self); e.grid(row=i, column=1, sticky="we")
            e.insert(0, parent.df.at[idx, c])
            self.entries[c] = e
        ttk.Button(self, text="Salvar", command=self.save).grid(row=len(cols), column=1, sticky="e")
    def save(self):
        for c, e in self.entries.items():
            self.master.df.at[self.idx, c] = e.get()
        self.master.render()
        self.destroy()

if __name__ == "__main__":
    app = AgendaApp()
    app.mainloop()
