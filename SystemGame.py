import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from pathlib import Path
from datetime import datetime
import shutil
from openpyxl import Workbook, load_workbook

try:
    from PIL import Image, ImageTk
    PIL_AVAILABLE = True
except Exception:
    PIL_AVAILABLE = False


# ========================= CONFIGURAÇÃO DE DIRETÓRIOS =========================
BASE_DIR = Path(__file__).parent
DATA_DIR = BASE_DIR / "dados"
CAPAS_DIR = DATA_DIR / "capas_jogos"
DATA_DIR.mkdir(exist_ok=True)
CAPAS_DIR.mkdir(exist_ok=True)

ARQ_JOGOS      = DATA_DIR / "jogos.xlsx"
ARQ_PLATAFORMAS = DATA_DIR / "plataformas.xlsx"
ARQ_EMPRESTIMOS = DATA_DIR / "emprestimos.xlsx"


# ========================= FUNÇÕES AUXILIARES =========================
def criar_planilha(caminho, cabecalhos):
    if not caminho.exists():
        wb = Workbook()
        ws = wb.active
        ws.title = "Dados"
        ws.append(cabecalhos)
        wb.save(caminho)


def inicializar_arquivos():
    criar_planilha(ARQ_JOGOS, [
        "ID", "Titulo", "Genero", "Plataforma", "Desenvolvedora",
        "Ano Lancamento", "Classificacao", "Estado", "Capa", "Data Cadastro"
    ])
    criar_planilha(ARQ_PLATAFORMAS, [
        "ID", "Plataforma", "Fabricante", "Ano Lancamento",
        "Quantidade Jogos", "Data Cadastro"
    ])
    criar_planilha(ARQ_EMPRESTIMOS, [
        "ID Emprestimo", "Data Emprestimo", "Data Devolucao Prevista",
        "Data Devolucao Real", "ID Jogo", "Titulo Jogo",
        "Nome Amigo", "Contato Amigo", "Status"
    ])


def proximo_id(caminho):
    wb = load_workbook(caminho)
    ws = wb.active
    if ws.max_row <= 1:
        return 1
    ids = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        try:
            ids.append(int(row[0]))
        except Exception:
            pass
    return max(ids) + 1 if ids else 1


def ler_linhas(caminho):
    wb = load_workbook(caminho)
    ws = wb.active
    return list(ws.iter_rows(min_row=2, values_only=True))


# ========================= CLASSE PRINCIPAL =========================
class SistemaJogos:
    def __init__(self, root):
        self.root = root
        self.root.title("🎮 Sistema de Cadastro de Jogos")
        self.root.geometry("1150x720")
        self.root.resizable(True, True)
        self.root.configure(bg="#1a1a2e")

        inicializar_arquivos()

        self.capa_jogo_origem = None
        self.capa_preview = None

        self._aplicar_estilo()
        self.criar_interface()
        self.carregar_jogos()
        self.carregar_plataformas()
        self.carregar_emprestimos()

    def _aplicar_estilo(self):
        style = ttk.Style()
        style.theme_use("clam")

        # Cores principais
        BG        = "#1a1a2e"
        BG2       = "#16213e"
        ACCENT    = "#e94560"
        FG        = "#eaeaea"
        FG2       = "#a0a0b0"
        ENTRY_BG  = "#0f3460"
        SEL       = "#e94560"

        style.configure("TNotebook",            background=BG, borderwidth=0)
        style.configure("TNotebook.Tab",
                        background=BG2, foreground=FG2,
                        padding=[16, 8], font=("Segoe UI", 10, "bold"))
        style.map("TNotebook.Tab",
                  background=[("selected", ACCENT)],
                  foreground=[("selected", "#ffffff")])

        style.configure("TFrame",               background=BG)
        style.configure("TLabelframe",          background=BG, foreground=ACCENT,
                        bordercolor=ACCENT, relief="solid", borderwidth=1)
        style.configure("TLabelframe.Label",    background=BG, foreground=ACCENT,
                        font=("Segoe UI", 10, "bold"))

        style.configure("TLabel",               background=BG, foreground=FG,
                        font=("Segoe UI", 9))
        style.configure("TEntry",               fieldbackground=ENTRY_BG, foreground=FG,
                        insertcolor=FG, bordercolor=ACCENT, relief="flat")
        style.configure("TCombobox",            fieldbackground=ENTRY_BG, foreground=FG,
                        background=ENTRY_BG, selectbackground=SEL, relief="flat")
        style.map("TCombobox",
                  fieldbackground=[("readonly", ENTRY_BG)],
                  foreground=[("readonly", FG)])

        style.configure("Accent.TButton",
                        background=ACCENT, foreground="#ffffff",
                        font=("Segoe UI", 9, "bold"), padding=[12, 6],
                        relief="flat", borderwidth=0)
        style.map("Accent.TButton",
                  background=[("active", "#c73652"), ("pressed", "#a02840")])

        style.configure("TButton",
                        background=ENTRY_BG, foreground=FG,
                        font=("Segoe UI", 9), padding=[10, 5], relief="flat")
        style.map("TButton",
                  background=[("active", "#1a4080")])

        style.configure("Treeview",
                        background=BG2, foreground=FG, fieldbackground=BG2,
                        rowheight=26, font=("Segoe UI", 9))
        style.configure("Treeview.Heading",
                        background=ENTRY_BG, foreground=ACCENT,
                        font=("Segoe UI", 9, "bold"), relief="flat")
        style.map("Treeview",
                  background=[("selected", ACCENT)],
                  foreground=[("selected", "#ffffff")])

    def criar_interface(self):
        # Header
        header = tk.Frame(self.root, bg="#0f3460", pady=12)
        header.pack(fill="x")

        tk.Label(
            header,
            text="🎮  SISTEMA DE CADASTRO DE JOGOS",
            font=("Segoe UI", 18, "bold"),
            bg="#0f3460", fg="#e94560"
        ).pack(side="left", padx=20)

        tk.Label(
            header,
            text=f"  {datetime.now().strftime('%d/%m/%Y')}",
            font=("Segoe UI", 10),
            bg="#0f3460", fg="#a0a0b0"
        ).pack(side="right", padx=20)

        # Abas
        self.abas = ttk.Notebook(self.root)
        self.abas.pack(fill="both", expand=True, padx=12, pady=12)

        self.aba_jogos       = ttk.Frame(self.abas)
        self.aba_plataformas = ttk.Frame(self.abas)
        self.aba_emprestimos = ttk.Frame(self.abas)

        self.abas.add(self.aba_jogos,       text="  🎮 Jogos  ")
        self.abas.add(self.aba_plataformas, text="  🕹️ Plataformas  ")
        self.abas.add(self.aba_emprestimos, text="  🤝 Empréstimos  ")

        self.interface_jogos()
        self.interface_plataformas()
        self.interface_emprestimos()

    # ========================= ABA JOGOS =========================
    def interface_jogos(self):
        frame_form = ttk.LabelFrame(self.aba_jogos, text=" ➕ Cadastrar Jogo ", padding=10)
        frame_form.pack(fill="x", padx=12, pady=10)

        # Campos de texto
        labels_col0 = ["Título", "Gênero", "Plataforma", "Desenvolvedora"]
        labels_col2 = ["Ano de Lançamento", "Classificação Etária", "Estado de Conservação"]
        self.campos_jogo = {}

        for i, label in enumerate(labels_col0):
            ttk.Label(frame_form, text=label + ":").grid(row=i, column=0, padx=6, pady=4, sticky="w")
            e = ttk.Entry(frame_form, width=35)
            e.grid(row=i, column=1, padx=6, pady=4, sticky="w")
            self.campos_jogo[label] = e

        for i, label in enumerate(labels_col2):
            ttk.Label(frame_form, text=label + ":").grid(row=i, column=2, padx=16, pady=4, sticky="w")
            if label == "Classificação Etária":
                combo = ttk.Combobox(frame_form, width=22, state="readonly",
                                     values=["Livre", "10+", "12+", "14+", "16+", "18+"])
                combo.grid(row=i, column=3, padx=6, pady=4, sticky="w")
                combo.set("Livre")
                self.campos_jogo[label] = combo
            elif label == "Estado de Conservação":
                combo = ttk.Combobox(frame_form, width=22, state="readonly",
                                     values=["Novo", "Ótimo", "Bom", "Regular", "Ruim"])
                combo.grid(row=i, column=3, padx=6, pady=4, sticky="w")
                combo.set("Bom")
                self.campos_jogo[label] = combo
            else:
                e = ttk.Entry(frame_form, width=24)
                e.grid(row=i, column=3, padx=6, pady=4, sticky="w")
                self.campos_jogo[label] = e

        # Botão e preview de capa
        ttk.Button(frame_form, text="📷  Selecionar Capa",
                   command=self.selecionar_capa).grid(row=0, column=4, padx=20, pady=4)

        self.lbl_capa = ttk.Label(frame_form, text="Nenhuma capa\nselecionada",
                                  anchor="center", justify="center")
        self.lbl_capa.grid(row=1, column=4, rowspan=3, padx=20, pady=4)

        # Botão salvar
        ttk.Button(frame_form, text="💾  Salvar Jogo", style="Accent.TButton",
                   command=self.salvar_jogo).grid(row=4, column=1, padx=6, pady=10, sticky="w")

        # Barra de pesquisa
        frame_busca = tk.Frame(self.aba_jogos, bg="#1a1a2e")
        frame_busca.pack(fill="x", padx=12, pady=(0, 4))
        tk.Label(frame_busca, text="🔍 Buscar:", bg="#1a1a2e", fg="#a0a0b0",
                 font=("Segoe UI", 9)).pack(side="left")
        self.busca_jogo_var = tk.StringVar()
        self.busca_jogo_var.trace("w", lambda *a: self.filtrar_jogos())
        ttk.Entry(frame_busca, textvariable=self.busca_jogo_var, width=40).pack(side="left", padx=8)

        # Botões de ação na lista
        ttk.Button(frame_busca, text="✏️ Editar",
                   command=self.editar_jogo).pack(side="right", padx=4)
        ttk.Button(frame_busca, text="🗑️ Excluir",
                   command=self.excluir_jogo).pack(side="right", padx=4)

        # Tabela de jogos
        colunas = ("ID", "Título", "Gênero", "Plataforma", "Desenvolvedora",
                   "Ano", "Classificação", "Estado", "Data")
        self.tabela_jogos = ttk.Treeview(self.aba_jogos, columns=colunas,
                                         show="headings", height=14)
        larguras = [40, 200, 110, 110, 130, 55, 90, 80, 130]
        for col, larg in zip(colunas, larguras):
            self.tabela_jogos.heading(col, text=col,
                                      command=lambda c=col: self._ordenar_tabela(self.tabela_jogos, c))
            self.tabela_jogos.column(col, width=larg, anchor="center" if larg < 100 else "w")

        scroll_y = ttk.Scrollbar(self.aba_jogos, orient="vertical",
                                 command=self.tabela_jogos.yview)
        self.tabela_jogos.configure(yscrollcommand=scroll_y.set)

        self.tabela_jogos.pack(side="left", fill="both", expand=True, padx=(12, 0), pady=6)
        scroll_y.pack(side="left", fill="y", pady=6)

    def selecionar_capa(self):
        caminho = filedialog.askopenfilename(
            title="Selecionar capa do jogo",
            filetypes=[("Imagens", "*.png *.jpg *.jpeg *.gif *.bmp *.webp")]
        )
        if caminho:
            self.capa_jogo_origem = Path(caminho)
            self.lbl_capa.config(text=self.capa_jogo_origem.name)
            if PIL_AVAILABLE:
                img = Image.open(self.capa_jogo_origem)
                img.thumbnail((120, 120))
                self.capa_preview = ImageTk.PhotoImage(img)
                self.lbl_capa.config(image=self.capa_preview, text="")

    def salvar_jogo(self):
        titulo   = self.campos_jogo["Título"].get().strip()
        genero   = self.campos_jogo["Gênero"].get().strip()
        plat     = self.campos_jogo["Plataforma"].get().strip()
        dev      = self.campos_jogo["Desenvolvedora"].get().strip()
        ano      = self.campos_jogo["Ano de Lançamento"].get().strip()
        classif  = self.campos_jogo["Classificação Etária"].get()
        estado   = self.campos_jogo["Estado de Conservação"].get()

        if not titulo:
            messagebox.showwarning("Atenção", "Informe o título do jogo.")
            return

        id_jogo = proximo_id(ARQ_JOGOS)
        caminho_capa = ""

        if self.capa_jogo_origem:
            ext = self.capa_jogo_origem.suffix
            nome_capa = f"jogo_{id_jogo}{ext}"
            destino = CAPAS_DIR / nome_capa
            shutil.copy(self.capa_jogo_origem, destino)
            caminho_capa = str(destino)

        wb = load_workbook(ARQ_JOGOS)
        ws = wb.active
        ws.append([
            id_jogo, titulo, genero, plat, dev, ano, classif, estado,
            caminho_capa, datetime.now().strftime("%d/%m/%Y %H:%M")
        ])
        wb.save(ARQ_JOGOS)

        for key, widget in self.campos_jogo.items():
            if isinstance(widget, ttk.Entry):
                widget.delete(0, tk.END)
        self.capa_jogo_origem = None
        self.lbl_capa.config(image="", text="Nenhuma capa\nselecionada")

        self.carregar_jogos()
        self.atualizar_combo_jogos()
        messagebox.showinfo("✅ Sucesso", f"Jogo '{titulo}' cadastrado com sucesso!")

    def carregar_jogos(self):
        for item in self.tabela_jogos.get_children():
            self.tabela_jogos.delete(item)
        for linha in ler_linhas(ARQ_JOGOS):
            # Exibe sem a coluna 'Capa' (índice 8) e mostra até 'Data'
            row_display = (linha[0], linha[1], linha[2], linha[3], linha[4],
                           linha[5], linha[6], linha[7], linha[9] if len(linha) > 9 else "")
            self.tabela_jogos.insert("", tk.END, values=row_display, iid=str(linha[0]))

    def filtrar_jogos(self):
        termo = self.busca_jogo_var.get().lower()
        for item in self.tabela_jogos.get_children():
            self.tabela_jogos.delete(item)
        for linha in ler_linhas(ARQ_JOGOS):
            if any(termo in str(v).lower() for v in linha):
                row_display = (linha[0], linha[1], linha[2], linha[3], linha[4],
                               linha[5], linha[6], linha[7], linha[9] if len(linha) > 9 else "")
                self.tabela_jogos.insert("", tk.END, values=row_display, iid=str(linha[0]))

    def editar_jogo(self):
        sel = self.tabela_jogos.selection()
        if not sel:
            messagebox.showinfo("Atenção", "Selecione um jogo na tabela para editar.")
            return
        id_sel = int(sel[0])

        # Carrega dados atuais
        wb = load_workbook(ARQ_JOGOS)
        ws = wb.active
        linha_editar = None
        for row in range(2, ws.max_row + 1):
            if ws.cell(row=row, column=1).value == id_sel:
                linha_editar = row
                break
        if not linha_editar:
            return

        janela = tk.Toplevel(self.root)
        janela.title(f"✏️ Editar Jogo #{id_sel}")
        janela.geometry("440x360")
        janela.configure(bg="#1a1a2e")
        janela.grab_set()

        campos_mapa = [
            ("Título",                  1),
            ("Gênero",                  2),
            ("Plataforma",              3),
            ("Desenvolvedora",          4),
            ("Ano de Lançamento",       5),
        ]
        entradas = {}
        for i, (label, col) in enumerate(campos_mapa):
            tk.Label(janela, text=label + ":", bg="#1a1a2e", fg="#eaeaea",
                     font=("Segoe UI", 9)).grid(row=i, column=0, padx=12, pady=6, sticky="w")
            e = ttk.Entry(janela, width=35)
            e.insert(0, ws.cell(row=linha_editar, column=col).value or "")
            e.grid(row=i, column=1, padx=12, pady=6)
            entradas[col] = e

        def salvar_edicao():
            for col, entry in entradas.items():
                ws.cell(row=linha_editar, column=col).value = entry.get().strip()
            wb.save(ARQ_JOGOS)
            janela.destroy()
            self.carregar_jogos()
            messagebox.showinfo("✅ Sucesso", "Jogo atualizado com sucesso!")

        ttk.Button(janela, text="💾 Salvar Alterações", style="Accent.TButton",
                   command=salvar_edicao).grid(row=len(campos_mapa), column=1,
                                               padx=12, pady=14, sticky="e")

    def excluir_jogo(self):
        sel = self.tabela_jogos.selection()
        if not sel:
            messagebox.showinfo("Atenção", "Selecione um jogo na tabela para excluir.")
            return
        id_sel = int(sel[0])
        titulo_sel = self.tabela_jogos.item(sel[0])["values"][1]
        if not messagebox.askyesno("Confirmar", f"Excluir o jogo '{titulo_sel}'?"):
            return

        wb = load_workbook(ARQ_JOGOS)
        ws = wb.active
        for row in range(2, ws.max_row + 1):
            if ws.cell(row=row, column=1).value == id_sel:
                ws.delete_rows(row)
                break
        wb.save(ARQ_JOGOS)
        self.carregar_jogos()
        self.atualizar_combo_jogos()
        messagebox.showinfo("✅ Excluído", f"Jogo '{titulo_sel}' removido.")

    def _ordenar_tabela(self, tabela, coluna):
        dados = [(tabela.set(k, coluna), k) for k in tabela.get_children("")]
        try:
            dados.sort(key=lambda t: float(t[0]))
        except ValueError:
            dados.sort()
        for idx, (_, k) in enumerate(dados):
            tabela.move(k, "", idx)

    # ========================= ABA PLATAFORMAS =========================
    def interface_plataformas(self):
        frame_form = ttk.LabelFrame(self.aba_plataformas,
                                    text=" ➕ Cadastrar Plataforma ", padding=10)
        frame_form.pack(fill="x", padx=12, pady=10)

        labels = ["Plataforma", "Fabricante", "Ano de Lançamento", "Quantidade de Jogos"]
        self.campos_plataforma = {}

        for i, label in enumerate(labels):
            ttk.Label(frame_form, text=label + ":").grid(row=i, column=0, padx=6, pady=5, sticky="w")
            e = ttk.Entry(frame_form, width=42)
            e.grid(row=i, column=1, padx=6, pady=5, sticky="w")
            self.campos_plataforma[label] = e

        ttk.Button(frame_form, text="💾  Salvar Plataforma", style="Accent.TButton",
                   command=self.salvar_plataforma).grid(row=4, column=1, padx=6, pady=10, sticky="w")

        # Resumo estatístico
        self.frame_stats = tk.Frame(self.aba_plataformas, bg="#0f3460", pady=8)
        self.frame_stats.pack(fill="x", padx=12, pady=(0, 4))

        self.lbl_total_jogos    = tk.Label(self.frame_stats, text="🎮 Total de Jogos: 0",
                                            bg="#0f3460", fg="#e94560",
                                            font=("Segoe UI", 10, "bold"))
        self.lbl_total_jogos.pack(side="left", padx=20)
        self.lbl_total_plats    = tk.Label(self.frame_stats, text="🕹️ Plataformas: 0",
                                            bg="#0f3460", fg="#eaeaea",
                                            font=("Segoe UI", 10))
        self.lbl_total_plats.pack(side="left", padx=20)

        colunas = ("ID", "Plataforma", "Fabricante", "Ano Lançamento",
                   "Qtd Jogos", "Data Cadastro")
        self.tabela_plataformas = ttk.Treeview(self.aba_plataformas, columns=colunas,
                                               show="headings", height=16)
        larguras = [40, 200, 160, 120, 100, 150]
        for col, larg in zip(colunas, larguras):
            self.tabela_plataformas.heading(col, text=col)
            self.tabela_plataformas.column(col, width=larg, anchor="center" if larg < 150 else "w")

        scroll_y2 = ttk.Scrollbar(self.aba_plataformas, orient="vertical",
                                  command=self.tabela_plataformas.yview)
        self.tabela_plataformas.configure(yscrollcommand=scroll_y2.set)
        self.tabela_plataformas.pack(side="left", fill="both", expand=True,
                                     padx=(12, 0), pady=6)
        scroll_y2.pack(side="left", fill="y", pady=6)

    def salvar_plataforma(self):
        plat  = self.campos_plataforma["Plataforma"].get().strip()
        fabr  = self.campos_plataforma["Fabricante"].get().strip()
        ano   = self.campos_plataforma["Ano de Lançamento"].get().strip()
        qtd   = self.campos_plataforma["Quantidade de Jogos"].get().strip()

        if not plat:
            messagebox.showwarning("Atenção", "Informe o nome da plataforma.")
            return

        try:
            qtd_int = int(qtd) if qtd else 0
        except ValueError:
            messagebox.showerror("Erro", "Quantidade de jogos deve ser um número inteiro.")
            return

        id_plat = proximo_id(ARQ_PLATAFORMAS)
        wb = load_workbook(ARQ_PLATAFORMAS)
        ws = wb.active
        ws.append([
            id_plat, plat, fabr, ano, qtd_int,
            datetime.now().strftime("%d/%m/%Y %H:%M")
        ])
        wb.save(ARQ_PLATAFORMAS)

        for campo in self.campos_plataforma.values():
            campo.delete(0, tk.END)

        self.carregar_plataformas()
        messagebox.showinfo("✅ Sucesso", f"Plataforma '{plat}' cadastrada com sucesso!")

    def carregar_plataformas(self):
        for item in self.tabela_plataformas.get_children():
            self.tabela_plataformas.delete(item)
        linhas = ler_linhas(ARQ_PLATAFORMAS)
        for linha in linhas:
            self.tabela_plataformas.insert("", tk.END, values=linha)

        # Atualiza estatísticas
        total_jogos = len(ler_linhas(ARQ_JOGOS))
        self.lbl_total_jogos.config(text=f"🎮 Total de Jogos: {total_jogos}")
        self.lbl_total_plats.config(text=f"🕹️ Plataformas: {len(linhas)}")

    # ========================= ABA EMPRÉSTIMOS =========================
    def interface_emprestimos(self):
        frame_form = ttk.LabelFrame(self.aba_emprestimos,
                                    text=" ➕ Registrar Empréstimo ", padding=10)
        frame_form.pack(fill="x", padx=12, pady=10)

        ttk.Label(frame_form, text="Jogo:").grid(row=0, column=0, padx=6, pady=5, sticky="w")
        self.combo_jogos_emp = ttk.Combobox(frame_form, width=52, state="readonly")
        self.combo_jogos_emp.grid(row=0, column=1, padx=6, pady=5, sticky="w")

        ttk.Label(frame_form, text="Nome do Amigo:").grid(row=1, column=0, padx=6, pady=5, sticky="w")
        self.entry_amigo = ttk.Entry(frame_form, width=40)
        self.entry_amigo.grid(row=1, column=1, padx=6, pady=5, sticky="w")

        ttk.Label(frame_form, text="Contato (tel/email):").grid(row=2, column=0, padx=6, pady=5, sticky="w")
        self.entry_contato = ttk.Entry(frame_form, width=40)
        self.entry_contato.grid(row=2, column=1, padx=6, pady=5, sticky="w")

        ttk.Label(frame_form, text="Data Devolução Prevista:").grid(row=3, column=0, padx=6, pady=5, sticky="w")
        self.entry_data_prev = ttk.Entry(frame_form, width=20)
        self.entry_data_prev.insert(0, "DD/MM/AAAA")
        self.entry_data_prev.grid(row=3, column=1, padx=6, pady=5, sticky="w")

        ttk.Button(frame_form, text="📤  Registrar Empréstimo", style="Accent.TButton",
                   command=self.registrar_emprestimo).grid(row=4, column=1, padx=6, pady=10, sticky="w")

        # Botão devolver
        frame_acoes = tk.Frame(self.aba_emprestimos, bg="#1a1a2e")
        frame_acoes.pack(fill="x", padx=12, pady=(0, 4))
        ttk.Button(frame_acoes, text="✅ Marcar como Devolvido",
                   command=self.marcar_devolvido).pack(side="right", padx=4)

        # Status badges
        self.lbl_emprestados = tk.Label(frame_acoes,
                                        text="⏳ Em aberto: 0",
                                        bg="#1a1a2e", fg="#e94560",
                                        font=("Segoe UI", 10, "bold"))
        self.lbl_emprestados.pack(side="left", padx=6)

        # Tabela de empréstimos
        colunas = ("ID", "Data Emp.", "Prev. Dev.", "Dev. Real",
                   "ID Jogo", "Jogo", "Amigo", "Contato", "Status")
        self.tabela_emprestimos = ttk.Treeview(self.aba_emprestimos, columns=colunas,
                                               show="headings", height=14)
        larguras = [40, 120, 120, 110, 60, 200, 130, 130, 80]
        for col, larg in zip(colunas, larguras):
            self.tabela_emprestimos.heading(col, text=col)
            self.tabela_emprestimos.column(col, width=larg,
                                           anchor="center" if larg < 100 else "w")

        # Tag de cores para status
        self.tabela_emprestimos.tag_configure("aberto",     background="#2d0f14", foreground="#ff6b6b")
        self.tabela_emprestimos.tag_configure("devolvido",  background="#0f2d1a", foreground="#6bffaa")

        scroll_y3 = ttk.Scrollbar(self.aba_emprestimos, orient="vertical",
                                  command=self.tabela_emprestimos.yview)
        self.tabela_emprestimos.configure(yscrollcommand=scroll_y3.set)
        self.tabela_emprestimos.pack(side="left", fill="both", expand=True,
                                     padx=(12, 0), pady=6)
        scroll_y3.pack(side="left", fill="y", pady=6)

        self.atualizar_combo_jogos()

    def atualizar_combo_jogos(self):
        jogos = []
        for linha in ler_linhas(ARQ_JOGOS):
            jogos.append(f"{linha[0]} - {linha[1]} [{linha[3]}]")
        if hasattr(self, "combo_jogos_emp"):
            self.combo_jogos_emp["values"] = jogos

    def registrar_emprestimo(self):
        jogo_sel  = self.combo_jogos_emp.get()
        amigo     = self.entry_amigo.get().strip()
        contato   = self.entry_contato.get().strip()
        data_prev = self.entry_data_prev.get().strip()

        if not jogo_sel or not amigo:
            messagebox.showwarning("Atenção", "Selecione o jogo e informe o nome do amigo.")
            return

        id_jogo    = int(jogo_sel.split(" - ")[0])
        titulo_jogo = jogo_sel.split(" - ")[1].split(" [")[0]
        id_emp     = proximo_id(ARQ_EMPRESTIMOS)

        wb = load_workbook(ARQ_EMPRESTIMOS)
        ws = wb.active
        ws.append([
            id_emp,
            datetime.now().strftime("%d/%m/%Y %H:%M"),
            data_prev,
            "",            # devolução real (em branco até ser devolvido)
            id_jogo,
            titulo_jogo,
            amigo,
            contato,
            "Em aberto"
        ])
        wb.save(ARQ_EMPRESTIMOS)

        self.entry_amigo.delete(0, tk.END)
        self.entry_contato.delete(0, tk.END)
        self.entry_data_prev.delete(0, tk.END)
        self.entry_data_prev.insert(0, "DD/MM/AAAA")

        self.carregar_emprestimos()
        messagebox.showinfo("✅ Empréstimo registrado",
                            f"'{titulo_jogo}' emprestado para {amigo}.")

    def marcar_devolvido(self):
        sel = self.tabela_emprestimos.selection()
        if not sel:
            messagebox.showinfo("Atenção", "Selecione um empréstimo na tabela.")
            return

        id_emp = int(self.tabela_emprestimos.item(sel[0])["values"][0])
        status_atual = self.tabela_emprestimos.item(sel[0])["values"][8]
        if status_atual == "Devolvido":
            messagebox.showinfo("Info", "Este empréstimo já foi marcado como devolvido.")
            return

        wb = load_workbook(ARQ_EMPRESTIMOS)
        ws = wb.active
        for row in range(2, ws.max_row + 1):
            if ws.cell(row=row, column=1).value == id_emp:
                ws.cell(row=row, column=4).value = datetime.now().strftime("%d/%m/%Y %H:%M")
                ws.cell(row=row, column=9).value = "Devolvido"
                break
        wb.save(ARQ_EMPRESTIMOS)
        self.carregar_emprestimos()
        messagebox.showinfo("✅ Devolvido", "Jogo marcado como devolvido com sucesso!")

    def carregar_emprestimos(self):
        for item in self.tabela_emprestimos.get_children():
            self.tabela_emprestimos.delete(item)

        em_aberto = 0
        for linha in ler_linhas(ARQ_EMPRESTIMOS):
            tag = "devolvido" if (len(linha) > 8 and linha[8] == "Devolvido") else "aberto"
            if tag == "aberto":
                em_aberto += 1
            self.tabela_emprestimos.insert("", tk.END, values=linha, tags=(tag,))

        if hasattr(self, "lbl_emprestados"):
            self.lbl_emprestados.config(text=f"⏳ Em aberto: {em_aberto}")


if __name__ == "__main__":
    root = tk.Tk()
    app = SistemaJogos(root)
    root.mainloop()
