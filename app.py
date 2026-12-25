from datetime import datetime
import customtkinter as ctk
from tkinter import ttk, messagebox
import database as db

ctk.set_appearance_mode("dark")
ctk.set_default_color_theme("blue")

ABAS_LANCAMENTO = ["Cartão de Crédito", "Pix / Débito", "Salários / Rendas", "Gastos Fixos"]
TODAS_ABAS = ["Visão Geral"] + ABAS_LANCAMENTO


class AppGastos(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title("Controle de Gastos Mensal")
        self.geometry("960x640")
        self.minsize(840, 560)

        db.criar_tabela()
        self.tabelas = {}
        self.labels_resumo = {}

        self.montar_interface()
        self.atualizar_tudo()

    def montar_interface(self):
        topo = ctk.CTkFrame(self)
        topo.pack(fill="x", padx=16, pady=(12, 6))

        self.combo_aba = ctk.CTkOptionMenu(topo, values=ABAS_LANCAMENTO, width=160)
        self.combo_aba.pack(side="left", padx=4, pady=8)

        self.entry_desc = ctk.CTkEntry(topo, placeholder_text="Descrição", width=190)
        self.entry_desc.pack(side="left", padx=4, pady=8)

        self.entry_cat = ctk.CTkEntry(topo, placeholder_text="Categoria", width=120)
        self.entry_cat.pack(side="left", padx=4, pady=8)

        self.combo_tipo = ctk.CTkOptionMenu(topo, values=["Saída", "Entrada"], width=95)
        self.combo_tipo.pack(side="left", padx=4, pady=8)

        self.entry_valor = ctk.CTkEntry(topo, placeholder_text="Valor", width=95)
        self.entry_valor.pack(side="left", padx=4, pady=8)

        self.entry_data = ctk.CTkEntry(topo, width=105)
        self.entry_data.insert(0, datetime.now().strftime("%d/%m/%Y"))
        self.entry_data.pack(side="left", padx=4, pady=8)

        ctk.CTkButton(topo, text="+ Adicionar", width=95, command=self.adicionar).pack(side="left", padx=6, pady=8)

        self.tabview = ctk.CTkTabview(self)
        self.tabview.pack(fill="both", expand=True, padx=16, pady=6)

        for nome_aba in TODAS_ABAS:
            tab = self.tabview.add(nome_aba)
            self._construir_aba(tab, nome_aba)

        rodape = ctk.CTkFrame(self, fg_color="transparent")
        rodape.pack(fill="x", padx=16, pady=(0, 12))

        ctk.CTkButton(
            rodape,
            text="Excluir selecionado",
            fg_color="#c0392b",
            hover_color="#96281b",
            command=self.excluir,
        ).pack(side="left")

    def _construir_aba(self, parent, nome_aba):
        cards = ctk.CTkFrame(parent)
        cards.pack(fill="x", padx=6, pady=(6, 8))

        lbl_ent = ctk.CTkLabel(cards, text="Entradas: R$ 0,00", font=("Arial", 14, "bold"), text_color="#2ecc71")
        lbl_ent.pack(side="left", padx=18, pady=8)

        lbl_sai = ctk.CTkLabel(cards, text="Saídas: R$ 0,00", font=("Arial", 14, "bold"), text_color="#e74c3c")
        lbl_sai.pack(side="left", padx=18, pady=8)

        lbl_sal = ctk.CTkLabel(cards, text="Saldo: R$ 0,00", font=("Arial", 15, "bold"))
        lbl_sal.pack(side="right", padx=18, pady=8)
        self.labels_resumo[nome_aba] = (lbl_ent, lbl_sai, lbl_sal)

        colunas = ("id", "aba", "data", "descricao", "categoria", "tipo", "valor")
        tabela = ttk.Treeview(parent, columns=colunas, show="headings", height=14)
        for col, texto, w, anc in [
            ("id", "ID", 50, "center"),
            ("aba", "Aba", 140, "center"),
            ("data", "Data", 105, "center"),
            ("descricao", "Descrição", 240, "w"),
            ("categoria", "Categoria", 130, "center"),
            ("tipo", "Tipo", 90, "center"),
            ("valor", "Valor (R$)", 120, "e"),
        ]:
            tabela.heading(col, text=texto)
            tabela.column(col, width=w, anchor=anc)
        tabela.pack(fill="both", expand=True, padx=6, pady=(0, 6))
        self.tabelas[nome_aba] = tabela

    def _brl(self, v):
        return f"R$ {v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")

    def adicionar(self):
        aba = self.combo_aba.get()
        desc = self.entry_desc.get().strip()
        cat = self.entry_cat.get().strip() or "Geral"
        tipo = self.combo_tipo.get()
        data = self.entry_data.get().strip()
        try:
            valor = float(self.entry_valor.get().strip().replace(",", "."))
        except ValueError:
            messagebox.showerror("Erro", "Valor inválido.")
            return

        if not desc or not data:
            messagebox.showwarning("Atenção", "Preencha descrição e data.")
            return

        with db.conectar() as conn:
            conn.execute(
                "INSERT INTO lancamentos (aba, data, descricao, categoria, tipo, valor) VALUES (?, ?, ?, ?, ?, ?)",
                (aba, data, desc, cat, tipo, valor),
            )
            conn.commit()

        self.entry_desc.delete(0, "end")
        self.entry_cat.delete(0, "end")
        self.entry_valor.delete(0, "end")
        self.atualizar_tudo()

    def excluir(self):
        aba_atual = self.tabview.get()
        tabela = self.tabelas[aba_atual]
        sel = tabela.selection()
        if not sel:
            return
        item_id = tabela.item(sel[0])["values"][0]
        with db.conectar() as conn:
            conn.execute("DELETE FROM lancamentos WHERE id = ?", (item_id,))
            conn.commit()
        self.atualizar_tudo()

    def atualizar_tudo(self):
        with db.conectar() as conn:
            for nome_aba in TODAS_ABAS:
                tabela = self.tabelas[nome_aba]
                tabela.delete(*tabela.get_children())

                if nome_aba == "Visão Geral":
                    rows = conn.execute(
                        "SELECT id, aba, data, descricao, categoria, tipo, valor FROM lancamentos ORDER BY id DESC"
                    ).fetchall()
                else:
                    rows = conn.execute(
                        "SELECT id, aba, data, descricao, categoria, tipo, valor FROM lancamentos WHERE aba = ? ORDER BY id DESC",
                        (nome_aba,),
                    ).fetchall()

                ent = sai = 0.0
                for r in rows:
                    ent += r[6] if r[5] == "Entrada" else 0.0
                    sai += r[6] if r[5] != "Entrada" else 0.0
                    vals = list(r)
                    vals[6] = self._brl(r[6])
                    tabela.insert("", "end", values=vals)

                saldo = ent - sai
                lbl_e, lbl_s, lbl_b = self.labels_resumo[nome_aba]
                lbl_e.configure(text=f"Entradas: {self._brl(ent)}")
                lbl_s.configure(text=f"Saídas: {self._brl(sai)}")
                lbl_b.configure(text=f"Saldo: {self._brl(saldo)}", text_color="#2ecc71" if saldo >= 0 else "#e74c3c")


if __name__ == "__main__":
    AppGastos().mainloop()
