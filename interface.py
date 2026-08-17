import os
import threading
import customtkinter as ctk
from customtkinter import filedialog

# Importa a função do outro arquivo
from processador_pdf import executar_processamento

# Configurações de tema visual
ctk.set_appearance_mode("System")  # Segue o tema do Windows (Dark/Light)
ctk.set_default_color_theme("blue")


class AppAssinaturas(ctk.CTk):
    def __init__(self):
        super().__init__()

        self.title("Leitor de Assinaturas de PDF")
        self.geometry("680x520")
        self.resizable(False, False)

        self.caminho_excel_gerado = None

        # ----------------------------------------------------
        # COMPONENTES DA INTERFACE
        # ----------------------------------------------------
        
        # Título
        self.lbl_titulo = ctk.CTkLabel(
            self, 
            text="Extrator de Assinaturas PDF", 
            font=ctk.CTkFont(size=20, weight="bold")
        )
        self.lbl_titulo.pack(pady=(20, 15))

        # Container do Caminho da Pasta
        self.frame_caminho = ctk.CTkFrame(self)
        self.frame_caminho.pack(padx=20, pady=5, fill="x")

        self.entry_caminho = ctk.CTkEntry(
            self.frame_caminho, 
            placeholder_text="Cole o caminho da pasta aqui ou clique em Procurar...", 
            width=480
        )
        self.entry_caminho.pack(side="left", padx=(10, 5), pady=10)

        self.btn_procurar = ctk.CTkButton(
            self.frame_caminho, 
            text="Procurar...", 
            width=100, 
            command=self.selecionar_pasta
        )
        self.btn_procurar.pack(side="left", padx=(5, 10), pady=10)

        # Checkbox das Subpastas
        # Marcado = Apenas a pasta selecionada (glob)
        # Desmarcado = Incluir subpastas (rglob)
        self.var_apenas_pasta_atual = ctk.BooleanVar(value=False)
        self.chk_subpastas = ctk.CTkCheckBox(
            self, 
            text="Buscar apenas na pasta informada (ignorar subpastas)", 
            variable=self.var_apenas_pasta_atual
        )
        self.chk_subpastas.pack(padx=20, pady=10, anchor="w")

        # Botão de Ação Principal
        self.btn_processar = ctk.CTkButton(
            self, 
            text="Iniciar Processamento", 
            height=40, 
            font=ctk.CTkFont(size=14, weight="bold"),
            command=self.iniciar_thread
        )
        self.btn_processar.pack(padx=20, pady=10, fill="x")

        # Barra de Progresso
        self.progress_bar = ctk.CTkProgressBar(self, mode="determinate")
        self.progress_bar.pack(padx=20, pady=(5, 10), fill="x")
        self.progress_bar.set(0)

        # Console de Logs (Caixa de Texto)
        self.txt_console = ctk.CTkTextbox(self, width=640, height=200)
        self.txt_console.pack(padx=20, pady=10)

        # Botão para abrir a planilha (Inicia desabilitado)
        self.btn_abrir_excel = ctk.CTkButton(
            self, 
            text="Abrir Planilha Gerada", 
            fg_color="green", 
            hover_color="darkgreen",
            state="disabled",
            command=self.abrir_planilha
        )
        self.btn_abrir_excel.pack(pady=(0, 15))

    # ----------------------------------------------------
    # MÉTODOS E LÓGICA DE TELA
    # ----------------------------------------------------

    def selecionar_pasta(self):
        pasta = filedialog.askdirectory()
        if pasta:
            self.entry_caminho.delete(0, "end")
            self.entry_caminho.insert(0, pasta)

    def log(self, mensagem: str):
        """Atualiza a caixa de texto de logs em tempo real."""
        self.txt_console.insert("end", mensagem + "\n")
        self.txt_console.see("end")

    def atualizar_progresso(self, valor: float):
        self.progress_bar.set(valor)

    def iniciar_thread(self):
        """Roda o processamento em uma Thread paralela para não travar a janela."""
        caminho = self.entry_caminho.get().strip()
        if not caminho:
            self.txt_console.delete("1.0", "end")
            self.log("⚠️ Por favor, selecione ou cole o caminho de uma pasta.")
            return

        # Prepara a interface para a execução
        self.txt_console.delete("1.0", "end")
        self.progress_bar.set(0)
        self.btn_processar.configure(state="disabled")
        self.btn_abrir_excel.configure(state="disabled")

        apenas_pasta_atual = self.var_apenas_pasta_atual.get()

        # Cria a thread executando a função em segundo plano
        thread = threading.Thread(
            target=self.rodar_processamento,
            args=(caminho, apenas_pasta_atual),
            daemon=True
        )
        thread.start()

    def rodar_processamento(self, caminho: str, apenas_pasta_atual: bool):
        caminho_excel = executar_processamento(
            caminho_pasta=caminho,
            apenas_pasta_atual=apenas_pasta_atual,
            callback_log=self.log,
            callback_progresso=self.atualizar_progresso
        )

        # Reabilita os botões na tela ao finalizar
        self.btn_processar.configure(state="normal")
        if caminho_excel:
            self.caminho_excel_gerado = caminho_excel
            self.btn_abrir_excel.configure(state="normal")

    def abrir_planilha(self):
        """Abre a planilha gerada usando o programa padrão do Windows (Excel)."""
        if self.caminho_excel_gerado and os.path.exists(self.caminho_excel_gerado):
            os.startfile(self.caminho_excel_gerado)


if __name__ == "__main__":
    app = AppAssinaturas()
    app.mainloop()