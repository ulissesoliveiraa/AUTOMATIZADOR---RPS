import sys
import os
import customtkinter as ctk
from tkinter import filedialog, messagebox
from PIL import Image
from app.processor import processar_rps
from app.excel_utils import CentroCustoNaoEncontradoException


class RPSApp(ctk.CTk):

    def __init__(self):
        super().__init__()

        self.title("Automatizador de RPS - Vida Hospitalar")
        self.geometry("900x620")
        self.minsize(760, 560)

        ctk.set_appearance_mode("light")
        ctk.set_default_color_theme("green")

        self.rps_path = None
        self.controle_path = None
        self.relatorio_path = None
        self.pasta_saida = None

        self.verde_principal = "#0f5132"
        self.verde_secundario = "#198754"
        self.verde_claro = "#d1e7dd"
        self.fundo = "#f4f8f6"

        self.criar_tela_login()

    def limpar_tela(self):
        for widget in self.winfo_children():
            widget.destroy()

    def criar_tela_login(self):

        self.limpar_tela()

        self.configure(fg_color=self.fundo)

        container = ctk.CTkFrame(
            self,
            fg_color="white",
            corner_radius=24
        )
        container.pack(
            expand=True,
            fill="both",
            padx=60,
            pady=50
        )

        base_path = getattr(sys, "_MEIPASS", os.path.abspath("."))
        logo_path = os.path.join(base_path, "assets", "logo_vida_hospitalar.png")

        if os.path.exists(logo_path):

            imagem = ctk.CTkImage(
                light_image=Image.open(logo_path),
                dark_image=Image.open(logo_path),
                size=(430, 180)
            )

            logo = ctk.CTkLabel(
                container,
                image=imagem,
                text=""
            )

            logo.pack(pady=(40, 10))

        titulo = ctk.CTkLabel(
            container,
            text="Automatizador de RPS",
            font=("Arial", 30, "bold"),
            text_color=self.verde_principal
        )
        titulo.pack(pady=(10, 8))

        frase = ctk.CTkLabel(
            container,
            text=(
                "Preenchimento automático de RPS "
                "com base no Controle e no relatório "
                "sintético do Effort."
            ),
            font=("Arial", 16),
            text_color="#333333",
            wraplength=620,
            justify="center"
        )
        frase.pack(pady=(0, 30))

        botao = ctk.CTkButton(
            container,
            text="Acessar Sistema",
            width=260,
            height=48,
            font=("Arial", 16, "bold"),
            fg_color=self.verde_principal,
            hover_color=self.verde_secundario,
            command=self.criar_tela_sistema
        )
        botao.pack(pady=10)

        rodape = ctk.CTkLabel(
            container,
            text="Vida Hospitalar Engenharia Clínica e Hospitalar",
            font=("Arial", 13),
            text_color="#666666"
        )
        rodape.pack(side="bottom", pady=25)

    def criar_tela_sistema(self):

        self.limpar_tela()

        self.configure(fg_color=self.fundo)

        frame_principal = ctk.CTkFrame(
            self,
            fg_color="white",
            corner_radius=22
        )
        frame_principal.pack(
            expand=True,
            fill="both",
            padx=25,
            pady=20
        )

        cabecalho = ctk.CTkFrame(
            frame_principal,
            fg_color="transparent"
        )
        cabecalho.pack(
            fill="x",
            padx=30,
            pady=(25, 10)
        )

        titulo = ctk.CTkLabel(
            cabecalho,
            text="Gerador de RPS Preenchido",
            font=("Arial", 28, "bold"),
            text_color=self.verde_principal
        )
        titulo.pack(anchor="w")

        subtitulo = ctk.CTkLabel(
            cabecalho,
            text=(
                "Selecione os arquivos necessários "
                "e escolha onde deseja salvar o RPS final."
            ),
            font=("Arial", 15),
            text_color="#555555",
            wraplength=720,
            justify="left"
        )
        subtitulo.pack(
            anchor="w",
            pady=(5, 0)
        )

        area_scroll = ctk.CTkScrollableFrame(
            frame_principal,
            fg_color=self.fundo,
            corner_radius=18
        )

        area_scroll.pack(
            expand=True,
            fill="both",
            padx=30,
            pady=(10, 15)
        )

        area_scroll.grid_columnconfigure(0, weight=1)

        self.linha_scroll = 0

        self.criar_bloco_arquivo(
            area_scroll,
            "1. RPS Base",
            "Selecionar RPS Base",
            "lbl_rps",
            self.selecionar_rps
        )

        self.criar_bloco_arquivo(
            area_scroll,
            "2. Arquivo Controle",
            "Selecionar Controle",
            "lbl_controle",
            self.selecionar_controle
        )

        self.criar_bloco_arquivo(
            area_scroll,
            "3. Relatório Sintético do Effort",
            "Selecionar Relatório Effort",
            "lbl_relatorio",
            self.selecionar_relatorio
        )

        self.criar_bloco_arquivo(
            area_scroll,
            "4. Local de Saída",
            "Escolher Pasta para Salvar",
            "lbl_saida",
            self.selecionar_pasta_saida
        )

        botoes = ctk.CTkFrame(
            frame_principal,
            fg_color="transparent"
        )

        botoes.pack(
            fill="x",
            padx=30,
            pady=(0, 25)
        )

        btn_voltar = ctk.CTkButton(
            botoes,
            text="Voltar",
            width=150,
            height=42,
            fg_color="#6c757d",
            hover_color="#5c636a",
            command=self.criar_tela_login
        )

        btn_voltar.pack(side="left")

        btn_gerar = ctk.CTkButton(
            botoes,
            text="Gerar RPS Preenchido",
            width=240,
            height=46,
            font=("Arial", 15, "bold"),
            fg_color=self.verde_principal,
            hover_color=self.verde_secundario,
            command=self.gerar_rps
        )

        btn_gerar.pack(side="right")

    def criar_bloco_arquivo(
        self,
        parent,
        titulo,
        texto_botao,
        atributo_label,
        comando
    ):

        bloco = ctk.CTkFrame(
            parent,
            fg_color="white",
            corner_radius=14
        )

        bloco.grid(
            row=self.linha_scroll,
            column=0,
            sticky="ew",
            padx=22,
            pady=10
        )

        bloco.grid_columnconfigure(1, weight=1)

        label_titulo = ctk.CTkLabel(
            bloco,
            text=titulo,
            font=("Arial", 15, "bold"),
            text_color=self.verde_principal
        )

        label_titulo.grid(
            row=0,
            column=0,
            columnspan=2,
            sticky="w",
            padx=18,
            pady=(12, 4)
        )

        botao = ctk.CTkButton(
            bloco,
            text=texto_botao,
            width=230,
            height=36,
            fg_color=self.verde_secundario,
            hover_color=self.verde_principal,
            command=comando
        )

        botao.grid(
            row=1,
            column=0,
            padx=18,
            pady=(0, 14),
            sticky="w"
        )

        label = ctk.CTkLabel(
            bloco,
            text="Nenhum item selecionado",
            font=("Arial", 13),
            text_color="#444444",
            anchor="w"
        )

        label.grid(
            row=1,
            column=1,
            padx=(0, 18),
            pady=(0, 14),
            sticky="ew"
        )

        setattr(self, atributo_label, label)

        self.linha_scroll += 1

    def selecionar_rps(self):

        self.rps_path = filedialog.askopenfilename(
            title="Selecionar RPS Base",
            filetypes=[("Arquivos Excel", "*.xlsx")]
        )

        if self.rps_path:
            self.lbl_rps.configure(
                text=os.path.basename(self.rps_path)
            )

    def selecionar_controle(self):

        self.controle_path = filedialog.askopenfilename(
            title="Selecionar Arquivo Controle",
            filetypes=[("Arquivos Excel", "*.xlsx")]
        )

        if self.controle_path:
            self.lbl_controle.configure(
                text=os.path.basename(self.controle_path)
            )

    def selecionar_relatorio(self):

        self.relatorio_path = filedialog.askopenfilename(
            title="Selecionar Relatório Effort",
            filetypes=[("Arquivos Excel", "*.xlsx")]
        )

        if self.relatorio_path:
            self.lbl_relatorio.configure(
                text=os.path.basename(self.relatorio_path)
            )

    def selecionar_pasta_saida(self):

        self.pasta_saida = filedialog.askdirectory(
            title="Escolher pasta para salvar o RPS preenchido"
        )

        if self.pasta_saida:
            self.lbl_saida.configure(
                text=self.pasta_saida
            )

    def gerar_rps(self):

        if not all([
            self.rps_path,
            self.controle_path,
            self.relatorio_path,
            self.pasta_saida
        ]):

            messagebox.showwarning(
                "Atenção",
                (
                    "Selecione o RPS base, o Controle, "
                    "o relatório Effort e a pasta de saída."
                )
            )

            return

        try:

            resultado = processar_rps(
                self.rps_path,
                self.controle_path,
                self.relatorio_path,
                self.pasta_saida
            )

            messagebox.showinfo(
                "Sucesso",
                resultado
            )

        except CentroCustoNaoEncontradoException as e:

            resposta = messagebox.askyesno(
                "Centro de custo não encontrado",
                (
                    f"{str(e)}\n\n"
                    "Deseja gerar o RPS mesmo assim com os dados do Effort zerados?"
                )
            )

            if resposta:

                try:
                    resultado = processar_rps(
                        self.rps_path,
                        self.controle_path,
                        self.relatorio_path,
                        self.pasta_saida,
                        gerar_zerado=True
                    )

                    messagebox.showinfo(
                        "Sucesso",
                        resultado
                    )

                except Exception as erro:
                    messagebox.showerror(
                        "Erro",
                        str(erro)
                    )

        except Exception as e:

            messagebox.showerror(
                "Erro",
                str(e)
            )