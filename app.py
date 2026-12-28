from calendar import monthrange  # Calcula dias no mês e dia da semana inicial do calendário
from datetime import datetime  # Parsing, validação e formatação de datas/faturas
import math  # Verificação de números finitos (evita NaN/inf)
import os  # Montagem de caminhos de arquivo para exportação .xlsx
import re  # Validação de formato MM/AAAA via regex
import customtkinter as ctk  # Interface gráfica moderna em modo escuro
from tkinter import ttk, messagebox  # Tabela (Treeview) e caixas de diálogo nativas
import database as db  # Módulo de conexão e migração do SQLite (gastos.db)

# Configuração visual global da janela
ctk.set_appearance_mode("dark")
ctk.set_default_color_theme("blue")

# Abas disponíveis para registrar lançamentos
ABAS_LANCAMENTO = [
    "Bradesco",
    "PicPay",
    "Pix / Débito",
    "Salários / Rendas",
    "Gastos Fixos",
]
ABAS_CARTAO = {"Bradesco", "PicPay"}  # Abas que usam parcelamento e fechamento de fatura
TODAS_ABAS = ["Visão Geral"] + ABAS_LANCAMENTO  # Inclui a aba consolidada no início

MESES = [
    ("01", "Jan"), ("02", "Fev"), ("03", "Mar"), ("04", "Abr"),
    ("05", "Mai"), ("06", "Jun"), ("07", "Jul"), ("08", "Ago"),
    ("09", "Set"), ("10", "Out"), ("11", "Nov"), ("12", "Dez"),
]
OPCOES_PARCELAS = [f"{i}x" for i in range(1, 13)]
REGEX_MM_AAAA = re.compile(r"^(0[1-9]|1[0-2])/\d{4}$")  # Aceita apenas MM/AAAA válido


def _parse_valor_positivo(texto):
    """Converte string monetária em float positivo e finito, arredondado a 2 casas."""
    limpo = texto.strip().replace(",", ".")
    if not limpo:
        raise ValueError("Valor vazio.")
    valor = float(limpo)
    if not math.isfinite(valor) or valor <= 0:
        raise ValueError("Valor deve ser maior que zero.")
    return round(valor, 2)


def _chave_data_iso(data_str):
    """Converte DD/MM/AAAA para AAAA-MM-DD para permitir ordenação cronológica."""
    try:
        return datetime.strptime(data_str.strip(), "%d/%m/%Y").strftime("%Y-%m-%d")
    except ValueError:
        return "0000-00-00"


class ModalCalendario(ctk.CTkToplevel):
    """Mini-calendário pop-up para escolher o dia sem poluir a barra."""

    def __init__(self, parent, data_inicial_str, on_escolher):
        super().__init__(parent)
        self.title("Escolher data")
        self.geometry("300x310")
        self.resizable(False, False)
        self.transient(parent)  # Mantém a janela modal associada à principal
        self.grab_set()  # Bloqueia cliques na janela de fundo enquanto aberto
        self.protocol("WM_DELETE_WINDOW", self._fechar)  # Libera grab ao fechar no "X"

        self.on_escolher = on_escolher

        # Usa a data atual do campo como base; se inválida, cai para hoje
        try:
            base = datetime.strptime(data_inicial_str.strip(), "%d/%m/%Y")
        except ValueError:
            base = datetime.now()

        self.ano = base.year
        self.mes = base.month
        self.dia_atual = base.day

        # Cabeçalho com navegação de mês
        topo = ctk.CTkFrame(self, fg_color="#181b22", corner_radius=8)
        topo.pack(fill="x", padx=10, pady=(10, 6))

        ctk.CTkButton(
            topo, text="◀", width=34, height=28, fg_color="#2b303b", hover_color="#384152", command=self._mes_anterior
        ).pack(side="left", padx=6, pady=6)
        self.lbl_titulo = ctk.CTkLabel(topo, text="", font=("Segoe UI", 12, "bold"))
        self.lbl_titulo.pack(side="left", expand=True)
        ctk.CTkButton(
            topo, text="▶", width=34, height=28, fg_color="#2b303b", hover_color="#384152", command=self._mes_seguinte
        ).pack(side="right", padx=6, pady=6)

        # Títulos dos dias da semana
        dias_sem = ctk.CTkFrame(self, fg_color="transparent")
        dias_sem.pack(fill="x", padx=10)
        dias_sem.grid_columnconfigure(tuple(range(7)), weight=1)
        for i, nome in enumerate(["Seg", "Ter", "Qua", "Qui", "Sex", "Sáb", "Dom"]):
            ctk.CTkLabel(dias_sem, text=nome, text_color="#9aa4b2", font=("Segoe UI", 10, "bold")).grid(
                row=0, column=i, pady=(0, 4)
            )

        # Grade de botões dos dias do mês
        self.grade = ctk.CTkFrame(self, fg_color="transparent")
        self.grade.pack(fill="both", expand=True, padx=10, pady=(0, 10))
        for i in range(7):
            self.grade.grid_columnconfigure(i, weight=1)

        self._renderizar()

    def _fechar(self):
        # Solta o bloqueio modal antes de destruir a janela para evitar perda de foco
        try:
            self.grab_release()
        except Exception:
            pass
        self.destroy()

    def _mes_anterior(self):
        self.mes -= 1
        if self.mes < 1:
            self.mes, self.ano = 12, self.ano - 1
        self._renderizar()

    def _mes_seguinte(self):
        self.mes += 1
        if self.mes > 12:
            self.mes, self.ano = 1, self.ano + 1
        self._renderizar()

    def _renderizar(self):
        # Remove botões da renderização anterior
        for w in self.grade.winfo_children():
            w.destroy()

        nome_mes = dict(MESES)[f"{self.mes:02d}"]
        self.lbl_titulo.configure(text=f"{nome_mes} / {self.ano}")

        primeiro_dia_semana, total_dias = monthrange(self.ano, self.mes)
        linha = 0
        coluna = primeiro_dia_semana

        for dia in range(1, total_dias + 1):
            eh_marcado = (dia == self.dia_atual)
            btn = ctk.CTkButton(
                self.grade,
                text=f"{dia:02d}",
                width=34,
                height=30,
                fg_color="#1f6aa5" if eh_marcado else "#262b36",
                hover_color="#2d7ec0" if eh_marcado else "#384152",
                command=lambda d=dia: self._selecionar(d),
            )
            btn.grid(row=linha, column=coluna, padx=2, pady=2, sticky="nsew")
            coluna += 1
            if coluna > 6:
                coluna = 0
                linha += 1

    def _selecionar(self, dia):
        data_fmt = f"{dia:02d}/{self.mes:02d}/{self.ano}"
        self.on_escolher(data_fmt)
        self._fechar()


class ModalFechamentos(ctk.CTkToplevel):
    """Janela para registrar o dia de fechamento de cada cartão em um mês."""

    def __init__(self, parent, ano_mes_padrao):
        super().__init__(parent)
        self.title("Fechamento dos cartões")
        self.geometry("360x260")
        self.resizable(False, False)
        self.transient(parent)
        self.grab_set()
        self.protocol("WM_DELETE_WINDOW", self._fechar)

        pad = {"padx": 16, "pady": (8, 2)}

        # Cartão alvo (Bradesco ou PicPay)
        ctk.CTkLabel(self, text="Cartão", text_color="#9aa4b2").pack(anchor="w", **pad)
        self.combo_cartao = ctk.CTkOptionMenu(
            self, values=sorted(ABAS_CARTAO), fg_color="#2b303b", button_color="#384152", command=lambda _: self._carregar_atual()
        )
        self.combo_cartao.set("Bradesco")
        self.combo_cartao.pack(fill="x", padx=16)

        # Mês/ano da compra para consultar/salvar o fechamento correspondente
        ctk.CTkLabel(self, text="Mês / Ano da compra (MM/AAAA)", text_color="#9aa4b2").pack(anchor="w", **pad)
        self.entry_ano_mes = ctk.CTkEntry(self, placeholder_text="Ex.: 09/2026")
        self.entry_ano_mes.insert(0, ano_mes_padrao)
        self.entry_ano_mes.bind("<KeyRelease>", lambda _e: self._carregar_atual())
        self.entry_ano_mes.bind("<FocusOut>", lambda _e: self._carregar_atual())
        self.entry_ano_mes.pack(fill="x", padx=16)

        # Dia do mês em que a fatura fechou
        ctk.CTkLabel(self, text="Dia em que fechou", text_color="#9aa4b2").pack(anchor="w", **pad)
        self.entry_dia = ctk.CTkEntry(self, placeholder_text="Ex.: 24")
        self.entry_dia.pack(fill="x", padx=16)

        botoes = ctk.CTkFrame(self, fg_color="transparent")
        botoes.pack(fill="x", padx=16, pady=18)

        ctk.CTkButton(botoes, text="Salvar", command=self._salvar).pack(side="left", padx=(0, 8))
        ctk.CTkButton(botoes, text="Fechar", fg_color="#2b303b", hover_color="#384152", command=self._fechar).pack(
            side="left"
        )

        self._carregar_atual()

    def _fechar(self):
        try:
            self.grab_release()
        except Exception:
            pass
        self.destroy()

    def _carregar_atual(self):
        # Só consulta o banco quando o texto bate exatamente com MM/AAAA
        cartao = self.combo_cartao.get()
        ano_mes = self.entry_ano_mes.get().strip()
        if not REGEX_MM_AAAA.match(ano_mes):
            return
        with db.conectar() as conn:
            row = conn.execute(
                "SELECT dia_fechamento FROM fechamentos_cartao WHERE cartao = ? AND ano_mes = ?",
                (cartao, ano_mes),
            ).fetchone()
        self.entry_dia.delete(0, "end")
        if row:
            self.entry_dia.insert(0, str(row[0]))

    def _salvar(self):
        # Valida formato e faixa do dia, depois faz upsert na tabela fechamentos_cartao
        cartao = self.combo_cartao.get()
        ano_mes = self.entry_ano_mes.get().strip()
        if not REGEX_MM_AAAA.match(ano_mes):
            messagebox.showerror("Erro", "Use o formato MM/AAAA (ex.: 09/2026).", parent=self)
            return

        try:
            dia = int(self.entry_dia.get().strip())
            if not (1 <= dia <= 31):
                raise ValueError
        except ValueError:
            messagebox.showerror("Erro", "Dia inválido (use 1 a 31).", parent=self)
            return

        with db.conectar() as conn:
            conn.execute(
                """
                INSERT INTO fechamentos_cartao (cartao, ano_mes, dia_fechamento)
                VALUES (?, ?, ?)
                ON CONFLICT(cartao, ano_mes) DO UPDATE SET dia_fechamento = excluded.dia_fechamento
                """,
                (cartao, ano_mes, dia),
            )
            conn.commit()

        messagebox.showinfo("Salvo", f"{cartao} em {ano_mes}: fecha dia {dia}.", parent=self)
        self._fechar()


class ModalEditarLancamento(ctk.CTkToplevel):
    """Janela modal para editar um lançamento existente."""

    def __init__(self, parent, registro, on_salvar):
        super().__init__(parent)
        self.title("Editar lançamento")
        self.geometry("420x470")
        self.resizable(False, False)
        self.transient(parent)
        self.grab_set()
        self.protocol("WM_DELETE_WINDOW", self._fechar)

        self.registro_id, aba, data, desc, cat, tipo, valor, parcela, fatura_ref = registro
        self.on_salvar = on_salvar

        pad = {"padx": 16, "pady": (8, 2)}

        ctk.CTkLabel(self, text="Aba / Cartão", text_color="#9aa4b2").pack(anchor="w", **pad)
        valores_aba = list(ABAS_LANCAMENTO)
        if aba not in valores_aba:
            valores_aba.insert(0, aba)
        self.combo_aba = ctk.CTkOptionMenu(self, values=valores_aba, fg_color="#2b303b", button_color="#384152")
        self.combo_aba.set(aba if aba in valores_aba else ABAS_LANCAMENTO[0])
        self.combo_aba.pack(fill="x", padx=16)

        ctk.CTkLabel(self, text="Descrição", text_color="#9aa4b2").pack(anchor="w", **pad)
        self.entry_desc = ctk.CTkEntry(self)
        self.entry_desc.insert(0, desc)
        self.entry_desc.pack(fill="x", padx=16)

        ctk.CTkLabel(self, text="Categoria", text_color="#9aa4b2").pack(anchor="w", **pad)
        self.entry_cat = ctk.CTkEntry(self)
        self.entry_cat.insert(0, cat)
        self.entry_cat.pack(fill="x", padx=16)

        linha_tipo_parc = ctk.CTkFrame(self, fg_color="transparent")
        linha_tipo_parc.pack(fill="x", padx=16, pady=8)

        self.combo_tipo = ctk.CTkOptionMenu(
            linha_tipo_parc, values=["Saída", "Entrada"], width=180, fg_color="#2b303b", button_color="#384152"
        )
        self.combo_tipo.set(tipo)
        self.combo_tipo.pack(side="left", padx=(0, 8))

        self.combo_parcela = ctk.CTkOptionMenu(
            linha_tipo_parc, values=OPCOES_PARCELAS, width=100, fg_color="#2b303b", button_color="#384152"
        )
        self.combo_parcela.set(parcela if parcela in OPCOES_PARCELAS else "1x")
        self.combo_parcela.pack(side="left")

        linha_val_data = ctk.CTkFrame(self, fg_color="transparent")
        linha_val_data.pack(fill="x", padx=16, pady=4)

        self.entry_valor = ctk.CTkEntry(linha_val_data, placeholder_text="Valor")
        self.entry_valor.insert(0, f"{float(valor):.2f}".replace(".", ","))
        self.entry_valor.pack(side="left", fill="x", expand=True, padx=(0, 8))

        self.entry_data = ctk.CTkEntry(linha_val_data, placeholder_text="DD/MM/AAAA", width=130)
        self.entry_data.insert(0, data)
        self.entry_data.pack(side="left")

        ctk.CTkLabel(self, text="Fatura de referência (MM/AAAA)", text_color="#9aa4b2").pack(anchor="w", **pad)
        self.entry_fatura = ctk.CTkEntry(self, placeholder_text="Ex.: 11/2026 (opcional)")
        if fatura_ref:
            self.entry_fatura.insert(0, fatura_ref)
        self.entry_fatura.pack(fill="x", padx=16)

        botoes = ctk.CTkFrame(self, fg_color="transparent")
        botoes.pack(fill="x", padx=16, pady=18)

        ctk.CTkButton(botoes, text="Salvar", command=self._salvar).pack(side="left", padx=(0, 8))
        ctk.CTkButton(botoes, text="Cancelar", fg_color="#2b303b", hover_color="#384152", command=self._fechar).pack(
            side="left"
        )

    def _fechar(self):
        try:
            self.grab_release()
        except Exception:
            pass
        self.destroy()

    def _salvar(self):
        # Valida campos e limpa fatura_ref caso o usuário mude o lançamento para fora dos cartões
        aba = self.combo_aba.get()
        desc = self.entry_desc.get().strip()
        cat = self.entry_cat.get().strip() or "Geral"
        tipo = self.combo_tipo.get()
        parcela = self.combo_parcela.get()
        data = self.entry_data.get().strip()
        fatura_ref = "" if aba not in ABAS_CARTAO else self.entry_fatura.get().strip()

        try:
            valor = _parse_valor_positivo(self.entry_valor.get())
        except ValueError:
            messagebox.showerror("Erro", "Informe um valor numérico maior que zero.", parent=self)
            return

        if not desc or not data:
            messagebox.showwarning("Atenção", "Preencha descrição e data.", parent=self)
            return

        try:
            datetime.strptime(data, "%d/%m/%Y")
        except ValueError:
            messagebox.showerror("Erro", "Data inválida. Use DD/MM/AAAA.", parent=self)
            return

        if fatura_ref and not REGEX_MM_AAAA.match(fatura_ref):
            messagebox.showerror("Erro", "Fatura inválida. Use MM/AAAA (ex.: 11/2026).", parent=self)
            return

        with db.conectar() as conn:
            conn.execute(
                """
                UPDATE lancamentos
                   SET aba = ?, data = ?, descricao = ?, categoria = ?, tipo = ?, valor = ?, parcela = ?, fatura_ref = ?
                 WHERE id = ?
                """,
                (aba, data, desc, cat, tipo, valor, parcela, fatura_ref, self.registro_id),
            )
            conn.commit()

        self.on_salvar()
        self._fechar()


class AppGastos(ctk.CTk):
    """Janela principal do controle de gastos."""

    def __init__(self):
        super().__init__()
        self.title("Controle de Gastos")
        self.geometry("1260x720")
        self.minsize(1060, 580)

        db.criar_tabela()  # Cria/migra tabelas no SQLite ao iniciar

        # Dicionários indexados por nome de aba para gerenciar tabelas, resumos, filtros e dados
        self.tabelas = {}
        self.labels_resumo = {}
        self.filtros_aba = {}
        self.linhas_por_aba = {}

        hoje = datetime.now()
        self.mes_selecionado = hoje.strftime("%m")
        self.ano_selecionado = hoje.strftime("%Y")

        self._configurar_estilo_tabela()
        self.montar_interface()
        self.atualizar_tudo()

    def _configurar_estilo_tabela(self):
        # Estiliza o ttk.Treeview para harmonizar com o tema escuro do CustomTkinter
        style = ttk.Style(self)
        style.theme_use("clam")
        style.configure(
            "Dark.Treeview",
            background="#1a1d24",
            foreground="#e6e9ef",
            fieldbackground="#1a1d24",
            borderwidth=0,
            rowheight=29,
            font=("Segoe UI", 10),
        )
        style.configure(
            "Dark.Treeview.Heading",
            background="#252a34",
            foreground="#cbd5e1",
            relief="flat",
            padding=(6, 6),
            font=("Segoe UI", 10, "bold"),
        )
        style.map(
            "Dark.Treeview",
            background=[("selected", "#1f6aa5")],
            foreground=[("selected", "#ffffff")],
        )
        style.map("Dark.Treeview.Heading", background=[("active", "#323946")])

    def montar_interface(self):
        combo_neutro = {
            "fg_color": "#262b36",
            "button_color": "#343b4a",
            "button_hover_color": "#3f485a",
        }

        # Barra superior: cadastro rápido de lançamentos
        topo = ctk.CTkFrame(self, fg_color="#181b22", corner_radius=8)
        topo.pack(fill="x", padx=16, pady=(10, 5))

        self.combo_aba = ctk.CTkOptionMenu(
            topo, values=ABAS_LANCAMENTO, width=130, command=lambda _: self._alternar_parcelas(), **combo_neutro
        )
        self.combo_aba.pack(side="left", padx=(8, 3), pady=9)

        self.entry_desc = ctk.CTkEntry(topo, placeholder_text="Descrição", width=170)
        self.entry_desc.pack(side="left", padx=3, pady=9)

        self.entry_cat = ctk.CTkEntry(topo, placeholder_text="Categoria", width=95)
        self.entry_cat.pack(side="left", padx=3, pady=9)

        self.combo_tipo = ctk.CTkOptionMenu(topo, values=["Saída", "Entrada"], width=84, **combo_neutro)
        self.combo_tipo.pack(side="left", padx=3, pady=9)

        self.entry_valor = ctk.CTkEntry(topo, placeholder_text="Valor (R$)", width=88)
        self.entry_valor.pack(side="left", padx=3, pady=9)

        self.combo_parcelas = ctk.CTkOptionMenu(topo, values=OPCOES_PARCELAS, width=60, **combo_neutro)
        self.combo_parcelas.set("1x")
        self.combo_parcelas.pack(side="left", padx=3, pady=9)

        self.entry_fatura = ctk.CTkEntry(topo, placeholder_text="1ª (MM/AAAA)", width=98)
        self.entry_fatura.pack(side="left", padx=3, pady=9)

        acao_dir = ctk.CTkFrame(topo, fg_color="transparent")
        acao_dir.pack(side="right", padx=(4, 8), pady=9)

        self.entry_data = ctk.CTkEntry(acao_dir, width=98, placeholder_text="DD/MM/AAAA")
        self.entry_data.insert(0, datetime.now().strftime("%d/%m/%Y"))
        self.entry_data.pack(side="left", padx=2)

        ctk.CTkButton(
            acao_dir, text="📅", width=34, fg_color="#2b303b", hover_color="#384152", command=self._abrir_calendario
        ).pack(side="left", padx=2)
        ctk.CTkButton(
            acao_dir, text="Hoje", width=48, fg_color="#2b303b", hover_color="#384152", command=self._set_hoje
        ).pack(side="left", padx=2)
        ctk.CTkButton(acao_dir, text="+ Adicionar", width=98, command=self.adicionar).pack(side="left", padx=(6, 0))

        # Barra de período global e botão de fechamentos de cartão
        barra_filtro = ctk.CTkFrame(self, fg_color="transparent")
        barra_filtro.pack(fill="x", padx=16, pady=(0, 4))

        grupo_filtro = ctk.CTkFrame(barra_filtro, fg_color="#181b22", corner_radius=8)
        grupo_filtro.pack(side="left")

        ctk.CTkLabel(grupo_filtro, text="Período:", text_color="#9aa4b2", font=("Segoe UI", 11, "bold")).pack(
            side="left", padx=(10, 4), pady=5
        )

        opcoes_mes = ["Todos"] + [f"{num} - {nome}" for num, nome in MESES]
        self.combo_filtro_mes = ctk.CTkOptionMenu(
            grupo_filtro, values=opcoes_mes, width=118, height=26, command=self._ao_mudar_filtro_mes, **combo_neutro
        )
        mes_atual_rotulo = next((f"{n} - {nome}" for n, nome in MESES if n == self.mes_selecionado), "Todos")
        self.combo_filtro_mes.set(mes_atual_rotulo)
        self.combo_filtro_mes.pack(side="left", padx=2, pady=5)

        self.entry_ano = ctk.CTkEntry(grupo_filtro, width=62, height=26)
        self.entry_ano.insert(0, self.ano_selecionado)
        self.entry_ano.bind("<Return>", lambda _e: self.selecionar_mes(self.mes_selecionado))
        self.entry_ano.pack(side="left", padx=4, pady=5)

        ctk.CTkButton(
            grupo_filtro, text="◀", width=28, height=26, fg_color="#2b303b", hover_color="#384152", command=self._mes_anterior
        ).pack(side="left", padx=2, pady=5)
        ctk.CTkButton(
            grupo_filtro, text="▶", width=28, height=26, fg_color="#2b303b", hover_color="#384152", command=self._mes_seguinte
        ).pack(side="left", padx=2, pady=5)
        ctk.CTkButton(
            grupo_filtro,
            text="Todos",
            width=58,
            height=26,
            fg_color="#2b303b",
            hover_color="#384152",
            command=lambda: self.selecionar_mes(None),
        ).pack(side="left", padx=(4, 8), pady=5)

        ctk.CTkButton(
            barra_filtro,
            text="Fechamentos",
            width=105,
            height=28,
            fg_color="#262b36",
            hover_color="#384152",
            command=self._abrir_fechamentos,
        ).pack(side="right")

        # Abas de visualização
        self.tabview = ctk.CTkTabview(
            self, fg_color="#14171d", segmented_button_fg_color="#1e222b", segmented_button_selected_color="#2b303b"
        )
        self.tabview.pack(fill="both", expand=True, padx=16, pady=(0, 6))

        for nome_aba in TODAS_ABAS:
            tab = self.tabview.add(nome_aba)
            self._construir_aba(tab, nome_aba)

        # Rodapé de ações do registro selecionado e exportação
        rodape = ctk.CTkFrame(self, fg_color="transparent")
        rodape.pack(fill="x", padx=16, pady=(0, 10))

        ctk.CTkButton(
            rodape, text="Excluir", width=90, fg_color="#8e2c26", hover_color="#6e201b", command=self.excluir
        ).pack(side="left")
        ctk.CTkButton(
            rodape, text="Editar", width=90, fg_color="#2b303b", hover_color="#384152", command=self.editar_selecionado
        ).pack(side="left", padx=8)
        ctk.CTkButton(
            rodape, text="Exportar .xlsx", width=118, fg_color="#1f6f43", hover_color="#185734", command=self.exportar_excel
        ).pack(side="right")

        self._alternar_parcelas()

    def _abrir_fechamentos(self):
        ano_mes = f"{self.mes_selecionado or datetime.now().strftime('%m')}/{self.ano_selecionado}"
        ModalFechamentos(self, ano_mes)

    def _abrir_calendario(self):
        ModalCalendario(self, self.entry_data.get(), self._aplicar_data_calendario)

    def _aplicar_data_calendario(self, data_fmt):
        self.entry_data.delete(0, "end")
        self.entry_data.insert(0, data_fmt)

    def _alternar_parcelas(self):
        # Ativa parcelas e 1ª fatura apenas para cartões cadastrados em ABAS_CARTAO
        if self.combo_aba.get() in ABAS_CARTAO:
            self.combo_parcelas.configure(state="normal")
            self.entry_fatura.configure(state="normal")
        else:
            self.combo_parcelas.set("1x")
            self.combo_parcelas.configure(state="disabled")
            self.entry_fatura.delete(0, "end")
            self.entry_fatura.configure(state="disabled")

    def _construir_aba(self, parent, nome_aba):
        combo_neutro = {
            "fg_color": "#262b36",
            "button_color": "#343b4a",
            "button_hover_color": "#3f485a",
        }

        # Cards de resumo (Entradas, Saídas e Saldo)
        cards = ctk.CTkFrame(parent, fg_color="transparent")
        cards.pack(fill="x", padx=4, pady=(4, 6))
        cards.grid_columnconfigure((0, 1, 2), weight=1, uniform="resumo")

        def criar_card(col, titulo, cor_valor):
            box = ctk.CTkFrame(cards, fg_color="#1a1d24", corner_radius=8)
            box.grid(row=0, column=col, sticky="ew", padx=4)
            ctk.CTkLabel(box, text=titulo, text_color="#9aa4b2", font=("Segoe UI", 10)).pack(anchor="w", padx=12, pady=(5, 0))
            lbl = ctk.CTkLabel(box, text="R$ 0,00", text_color=cor_valor, font=("Segoe UI", 14, "bold"))
            lbl.pack(anchor="w", padx=12, pady=(0, 5))
            return lbl

        lbl_ent = criar_card(0, "Entradas", "#2ecc71")
        lbl_sai = criar_card(1, "Saídas", "#e74c3c")
        lbl_sal = criar_card(2, "Saldo", "#e6e9ef")
        self.labels_resumo[nome_aba] = (lbl_ent, lbl_sai, lbl_sal)

        # Barra de filtros locais da aba
        filtro_aba = ctk.CTkFrame(parent, fg_color="#181b22", corner_radius=8)
        filtro_aba.pack(fill="x", padx=4, pady=(0, 6))

        ctk.CTkLabel(filtro_aba, text="Tipo:", text_color="#9aa4b2", font=("Segoe UI", 10, "bold")).pack(
            side="left", padx=(10, 4), pady=5
        )
        combo_tipo_f = ctk.CTkOptionMenu(
            filtro_aba,
            values=["Todos", "Saída", "Entrada"],
            width=95,
            height=26,
            command=lambda v, aba=nome_aba: self._aplicar_filtro_aba(aba, tipo=v),
            **combo_neutro,
        )
        combo_tipo_f.pack(side="left", padx=2, pady=5)

        ctk.CTkLabel(filtro_aba, text="Categoria:", text_color="#9aa4b2", font=("Segoe UI", 10, "bold")).pack(
            side="left", padx=(10, 4), pady=5
        )
        combo_cat_f = ctk.CTkOptionMenu(
            filtro_aba,
            values=["Todas"],
            width=135,
            height=26,
            command=lambda v, aba=nome_aba: self._aplicar_filtro_aba(aba, categoria=v),
            **combo_neutro,
        )
        combo_cat_f.pack(side="left", padx=2, pady=5)

        entry_busca_f = ctk.CTkEntry(filtro_aba, placeholder_text="Buscar descrição...", width=180, height=26)
        entry_busca_f.bind("<KeyRelease>", lambda _e, aba=nome_aba: self._renderizar_aba(aba))
        entry_busca_f.pack(side="left", padx=(10, 4), pady=5)

        ctk.CTkButton(
            filtro_aba,
            text="Limpar",
            width=64,
            height=26,
            fg_color="#2b303b",
            hover_color="#384152",
            command=lambda aba=nome_aba: self._limpar_filtro_aba(aba),
        ).pack(side="right", padx=(4, 10), pady=5)

        self.filtros_aba[nome_aba] = {
            "tipo": combo_tipo_f,
            "categoria": combo_cat_f,
            "busca": entry_busca_f,
        }

        # Tabela principal da aba (coluna id oculta em displaycolumns)
        container_tabela = ctk.CTkFrame(parent, fg_color="#1a1d24", corner_radius=8)
        container_tabela.pack(fill="both", expand=True, padx=4, pady=(0, 4))

        scroll_y = ttk.Scrollbar(container_tabela, orient="vertical")
        scroll_x = ttk.Scrollbar(container_tabela, orient="horizontal")

        colunas = ("id", "aba", "data", "fatura_ref", "descricao", "categoria", "tipo", "parcela", "valor")
        colunas_visiveis = ("aba", "data", "fatura_ref", "descricao", "categoria", "tipo", "parcela", "valor")
        tabela = ttk.Treeview(
            container_tabela,
            style="Dark.Treeview",
            columns=colunas,
            displaycolumns=colunas_visiveis,
            show="headings",
            height=14,
            yscrollcommand=scroll_y.set,
            xscrollcommand=scroll_x.set,
        )
        scroll_y.configure(command=tabela.yview)
        scroll_x.configure(command=tabela.xview)

        for col, texto, w, anc in [
            ("aba", "Origem", 125, "center"),
            ("data", "Data compra", 100, "center"),
            ("fatura_ref", "Fatura", 85, "center"),
            ("descricao", "Descrição", 250, "w"),
            ("categoria", "Categoria", 120, "center"),
            ("tipo", "Tipo", 82, "center"),
            ("parcela", "Parcela", 72, "center"),
            ("valor", "Valor (R$)", 115, "e"),
        ]:
            tabela.heading(col, text=texto)
            tabela.column(col, width=w, anchor=anc)

        tabela.tag_configure("par", background="#1a1d24")
        tabela.tag_configure("impar", background="#20242d")
        tabela.bind("<Double-1>", lambda _e, t=tabela: self._abrir_edicao_de_tabela(t))

        scroll_y.pack(side="right", fill="y")
        scroll_x.pack(side="bottom", fill="x")
        tabela.pack(side="left", fill="both", expand=True)
        self.tabelas[nome_aba] = tabela

    def _aplicar_filtro_aba(self, nome_aba, tipo=None, categoria=None):
        ctrl = self.filtros_aba[nome_aba]
        if tipo is not None:
            ctrl["tipo"].set(tipo)
        if categoria is not None:
            ctrl["categoria"].set(categoria)
        self._renderizar_aba(nome_aba)

    def _limpar_filtro_aba(self, nome_aba):
        ctrl = self.filtros_aba[nome_aba]
        ctrl["tipo"].set("Todos")
        ctrl["categoria"].set("Todas")
        ctrl["busca"].delete(0, "end")
        self._renderizar_aba(nome_aba)

    def _linhas_filtradas_aba(self, nome_aba):
        # Aplica tipo, categoria e busca textual sobre as linhas do período carregado
        rows = self.linhas_por_aba.get(nome_aba, [])
        ctrl = self.filtros_aba[nome_aba]
        tipo_sel = ctrl["tipo"].get()
        cat_sel = ctrl["categoria"].get()
        busca = ctrl["busca"].get().strip().lower()

        filtradas = []
        for r in rows:
            if tipo_sel != "Todos" and r[6] != tipo_sel:
                continue
            if cat_sel != "Todas" and r[5] != cat_sel:
                continue
            if busca and busca not in str(r[4]).lower() and busca not in str(r[5]).lower():
                continue
            filtradas.append(r)
        return filtradas

    def _renderizar_aba(self, nome_aba):
        # Atualiza tabela e cards de resumo da aba
        tabela = self.tabelas[nome_aba]
        tabela.delete(*tabela.get_children())

        rows = self._linhas_filtradas_aba(nome_aba)
        ent = sai = 0.0
        for idx, r in enumerate(rows):
            valor_num = float(r[8])
            ent += valor_num if r[6] == "Entrada" else 0.0
            sai += valor_num if r[6] != "Entrada" else 0.0
            vals = list(r)
            vals[8] = self._brl(valor_num)
            tag = "par" if idx % 2 == 0 else "impar"
            tabela.insert("", "end", values=vals, tags=(tag,))

        saldo = ent - sai
        lbl_e, lbl_s, lbl_b = self.labels_resumo[nome_aba]
        lbl_e.configure(text=self._brl(ent))
        lbl_s.configure(text=self._brl(sai))
        lbl_b.configure(text=self._brl(saldo), text_color="#2ecc71" if saldo >= 0 else "#e74c3c")

    def _set_hoje(self):
        hoje = datetime.now().strftime("%d/%m/%Y")
        self.entry_data.delete(0, "end")
        self.entry_data.insert(0, hoje)

    def _brl(self, v):
        return f"R$ {v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")

    def _avancar_mes(self, data_base, deslocamento):
        # Avança N meses mantendo o dia válido dentro do mês de destino
        total_meses = (data_base.year * 12 + (data_base.month - 1)) + deslocamento
        ano = total_meses // 12
        mes = (total_meses % 12) + 1
        dia = min(data_base.day, monthrange(ano, mes)[1])
        return datetime(ano, mes, dia)

    def _calcular_fatura_inicial(self, conn, cartao, data_compra, fatura_manual=""):
        # Respeita 1ª fatura manual; sem ela, consulta fechamentos_cartao (padrão: dia 24)
        fatura_manual = fatura_manual.strip()
        if fatura_manual:
            fatura_dt = datetime.strptime(f"01/{fatura_manual}", "%d/%m/%Y")
            return datetime(fatura_dt.year, fatura_dt.month, 1)

        ano_mes = data_compra.strftime("%m/%Y")
        row = conn.execute(
            "SELECT dia_fechamento FROM fechamentos_cartao WHERE cartao = ? AND ano_mes = ?",
            (cartao, ano_mes),
        ).fetchone()
        dia_fechamento = row[0] if row else 24

        desloc = 2 if data_compra.day > dia_fechamento else 1
        return self._avancar_mes(datetime(data_compra.year, data_compra.month, 1), desloc)

    def _ao_mudar_filtro_mes(self, valor):
        self.selecionar_mes(None if valor == "Todos" else valor.split(" - ")[0])

    def _mes_anterior(self):
        ano = int(self.entry_ano.get().strip() or self.ano_selecionado)
        mes = int(self.mes_selecionado or datetime.now().strftime("%m")) - 1
        if mes < 1:
            mes, ano = 12, ano - 1
        self._aplicar_mes_ano(f"{mes:02d}", str(ano))

    def _mes_seguinte(self):
        ano = int(self.entry_ano.get().strip() or self.ano_selecionado)
        mes = int(self.mes_selecionado or datetime.now().strftime("%m")) + 1
        if mes > 12:
            mes, ano = 1, ano + 1
        self._aplicar_mes_ano(f"{mes:02d}", str(ano))

    def _aplicar_mes_ano(self, num_mes, ano_str):
        self.entry_ano.delete(0, "end")
        self.entry_ano.insert(0, ano_str)
        self.ano_selecionado = ano_str
        self.mes_selecionado = num_mes
        rotulo = "Todos" if num_mes is None else next(f"{n} - {nome}" for n, nome in MESES if n == num_mes)
        self.combo_filtro_mes.set(rotulo)
        self.atualizar_tudo()

    def selecionar_mes(self, num_mes):
        self._aplicar_mes_ano(num_mes, self.entry_ano.get().strip() or datetime.now().strftime("%Y"))

    def adicionar(self):
        # Valida campos, divide parcelas com ajuste de centavos na última e salva no SQLite
        aba = self.combo_aba.get()
        desc = self.entry_desc.get().strip()
        cat = self.entry_cat.get().strip() or "Geral"
        tipo = self.combo_tipo.get()
        data_str = self.entry_data.get().strip()

        try:
            valor_total = _parse_valor_positivo(self.entry_valor.get())
        except ValueError:
            messagebox.showerror("Erro", "Informe um valor numérico maior que zero.")
            return

        if not desc or not data_str:
            messagebox.showwarning("Atenção", "Preencha descrição e data.")
            return

        try:
            data_base = datetime.strptime(data_str, "%d/%m/%Y")
        except ValueError:
            messagebox.showerror("Erro", "Data inválida. Use DD/MM/AAAA.")
            return

        fatura_str = self.entry_fatura.get().strip() if aba in ABAS_CARTAO else ""
        if fatura_str and not REGEX_MM_AAAA.match(fatura_str):
            messagebox.showerror("Erro", "1ª fatura inválida. Use MM/AAAA (ex.: 11/2026).")
            return

        qtd_parcelas = int(self.combo_parcelas.get().replace("x", "")) if aba in ABAS_CARTAO else 1
        valor_parcela = round(valor_total / qtd_parcelas, 2)
        valor_ultima = round(valor_total - round(valor_parcela * (qtd_parcelas - 1), 2), 2)

        primeira_fatura_dt = None

        try:
            with db.conectar() as conn:
                fatura_base = self._calcular_fatura_inicial(conn, aba, data_base, fatura_str) if aba in ABAS_CARTAO else None

                for i in range(qtd_parcelas):
                    if fatura_base is not None:
                        fatura_dt = self._avancar_mes(fatura_base, i)
                        if i == 0:
                            primeira_fatura_dt = fatura_dt
                        fatura_ref = fatura_dt.strftime("%m/%Y")
                    else:
                        fatura_ref = ""

                    valor_item = valor_ultima if i == qtd_parcelas - 1 else valor_parcela
                    conn.execute(
                        """
                        INSERT INTO lancamentos (aba, data, descricao, categoria, tipo, valor, parcela, fatura_ref)
                        VALUES (?, ?, ?, ?, ?, ?, ?, ?)
                        """,
                        (aba, data_str, desc, cat, tipo, valor_item, f"{i + 1}/{qtd_parcelas}", fatura_ref),
                    )
                conn.commit()
        except Exception as e:
            messagebox.showerror("Erro ao salvar", str(e))
            return

        # Limpa formulário após salvar
        self.entry_desc.delete(0, "end")
        self.entry_cat.delete(0, "end")
        self.entry_valor.delete(0, "end")
        self.entry_fatura.delete(0, "end")
        self.combo_parcelas.set("1x")

        # Se a 1ª fatura caiu fora do período filtrado, muda o filtro para o mês da fatura
        if primeira_fatura_dt is not None:
            mes_parc = primeira_fatura_dt.strftime("%m")
            ano_parc = primeira_fatura_dt.strftime("%Y")
            if self.mes_selecionado and (mes_parc != self.mes_selecionado or ano_parc != self.ano_selecionado):
                self._aplicar_mes_ano(mes_parc, ano_parc)
                self.tabview.set(aba)
                messagebox.showinfo(
                    "Lançamento salvo",
                    f"Salvo em {aba} com 1ª fatura em {mes_parc}/{ano_parc}. O filtro foi ajustado para esse período.",
                )
                return

        self.atualizar_tudo()

    def _abrir_edicao_de_tabela(self, tabela):
        sel = tabela.selection()
        if not sel:
            return
        item_id = tabela.item(sel[0])["values"][0]
        with db.conectar() as conn:
            row = conn.execute(
                """
                SELECT id, aba, data, descricao, categoria, tipo, valor, parcela, COALESCE(fatura_ref, '')
                  FROM lancamentos
                 WHERE id = ?
                """,
                (item_id,),
            ).fetchone()
        if row:
            ModalEditarLancamento(self, row, self.atualizar_tudo)

    def editar_selecionado(self):
        self._abrir_edicao_de_tabela(self.tabelas[self.tabview.get()])

    def excluir(self):
        # Exclui o item selecionado na aba ativa após confirmação
        tabela = self.tabelas[self.tabview.get()]
        sel = tabela.selection()
        if not sel:
            return
        vals = tabela.item(sel[0])["values"]
        if not messagebox.askyesno("Confirmar exclusão", f"Excluir '{vals[4]}' ({vals[7]})?"):
            return
        with db.conectar() as conn:
            conn.execute("DELETE FROM lancamentos WHERE id = ?", (vals[0],))
            conn.commit()
        self.atualizar_tudo()

    def exportar_excel(self):
        # Exporta linhas filtradas da aba ativa para .xlsx evitando sobrescrever arquivo existente
        try:
            from openpyxl import Workbook
        except ImportError:
            messagebox.showerror(
                "Dependência ausente",
                "Instale no .venv:\n.venv\\Scripts\\python.exe -m pip install openpyxl",
            )
            return

        aba_atual = self.tabview.get()
        rows = self._linhas_filtradas_aba(aba_atual)

        wb = Workbook()
        ws = wb.active
        ws.title = "Lancamentos"
        ws.append(["ID", "Origem", "Data compra", "Fatura", "Descrição", "Categoria", "Tipo", "Parcela", "Valor"])
        for r in rows:
            ws.append(list(r))

        slug_aba = aba_atual.lower().replace(" ", "_").replace("/", "")
        sufixo = f"{self.mes_selecionado}_{self.ano_selecionado}" if self.mes_selecionado else "todos"
        pasta = os.path.dirname(os.path.abspath(__file__))
        caminho = os.path.join(pasta, f"controle_gastos_{slug_aba}_{sufixo}.xlsx")
        if os.path.exists(caminho):
            stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            caminho = os.path.join(pasta, f"controle_gastos_{slug_aba}_{sufixo}_{stamp}.xlsx")
        wb.save(caminho)
        messagebox.showinfo("Exportado", f"Salvo em:\n{caminho}")

    def _bate_periodo(self, linha, filtro_mes_ano):
        # Cartões usam fatura_ref quando preenchida; demais abas usam a data da compra
        if not filtro_mes_ano:
            return True
        aba, data_str, fatura_ref = linha[1], linha[2], linha[3]
        if aba in ABAS_CARTAO and fatura_ref:
            return fatura_ref == filtro_mes_ano
        return data_str.endswith(f"/{filtro_mes_ano}")

    def atualizar_tudo(self):
        # Recarrega lançamentos do banco, filtra por período, ordena por data e atualiza todas as abas
        filtro_mes_ano = f"{self.mes_selecionado}/{self.ano_selecionado}" if self.mes_selecionado else None

        with db.conectar() as conn:
            for nome_aba in TODAS_ABAS:
                if nome_aba == "Visão Geral":
                    rows = conn.execute(
                        """
                        SELECT id, aba, data, COALESCE(fatura_ref, ''), descricao, categoria, tipo, parcela, valor
                          FROM lancamentos
                        """
                    ).fetchall()
                else:
                    rows = conn.execute(
                        """
                        SELECT id, aba, data, COALESCE(fatura_ref, ''), descricao, categoria, tipo, parcela, valor
                          FROM lancamentos
                         WHERE aba = ?
                        """,
                        (nome_aba,),
                    ).fetchall()

                rows = [r for r in rows if self._bate_periodo(r, filtro_mes_ano)]
                rows.sort(key=lambda r: (_chave_data_iso(r[2]), r[0]), reverse=True)

                self.linhas_por_aba[nome_aba] = rows

                # Atualiza opções do filtro de categoria preservando seleção atual quando possível
                cats = sorted({r[5] for r in rows if r[5]})
                combo_cat = self.filtros_aba[nome_aba]["categoria"]
                cat_atual = combo_cat.get()
                combo_cat.configure(values=["Todas"] + cats)
                combo_cat.set(cat_atual if cat_atual == "Todas" or cat_atual in cats else "Todas")

                self._renderizar_aba(nome_aba)


if __name__ == "__main__":
    AppGastos().mainloop()