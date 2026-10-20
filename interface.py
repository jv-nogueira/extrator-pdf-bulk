import os
import queue
import threading
from datetime import datetime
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
        self.geometry("680x610")
        self.resizable(False, False)

        self.caminho_excel_gerado = None
        self.evento_cancelamento = None
        self.fila_interface = queue.Queue()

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

        # Filtro opcional pela data de modificação
        self.frame_datas = ctk.CTkFrame(self, fg_color="transparent")
        self.frame_datas.pack(padx=20, pady=(10, 0), anchor="w")

        ctk.CTkLabel(self.frame_datas, text="Modificado a partir de:").pack(side="left", padx=(0, 5))
        self.entry_data_inicio = ctk.CTkEntry(
            self.frame_datas,
            placeholder_text="DD/MM/AAAA",
            width=110
        )
        self.entry_data_inicio.pack(side="left", padx=(0, 15))

        ctk.CTkLabel(self.frame_datas, text="Até:").pack(side="left", padx=(0, 5))
        self.entry_data_fim = ctk.CTkEntry(
            self.frame_datas,
            placeholder_text="DD/MM/AAAA",
            width=110
        )
        self.entry_data_fim.pack(side="left")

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
        self.cor_botao_iniciar = self.btn_processar.cget("fg_color")
        self.cor_hover_iniciar = self.btn_processar.cget("hover_color")

        # Barra de Progresso
        self.progress_bar = ctk.CTkProgressBar(self, mode="determinate")
        self.progress_bar.pack(padx=20, pady=(5, 10), fill="x")
        self.progress_bar.set(0)

        self.lbl_status = ctk.CTkLabel(self, text="", anchor="w")
        self.lbl_status.pack(padx=20, pady=(0, 2), fill="x")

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
        self.after(100, self._processar_fila_interface)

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
        self.fila_interface.put(("log", mensagem))

    def atualizar_progresso(self, valor: float):
        self.fila_interface.put(("progress", valor))

    def atualizar_status(self, mensagem: str):
        self.fila_interface.put(("status", mensagem))

    def _adicionar_log(self, mensagem: str):
        acompanhar_final = self.txt_console.yview()[1] >= 0.99
        self.txt_console.insert("end", mensagem + "\n")
        if acompanhar_final:
            self.txt_console.see("end")

    def _processar_fila_interface(self):
        while True:
            try:
                evento = self.fila_interface.get_nowait()
            except queue.Empty:
                break

            tipo = evento[0]
            if tipo == "log":
                self._adicionar_log(evento[1])
            elif tipo == "progress":
                self.progress_bar.set(evento[1])
            elif tipo == "status":
                self.lbl_status.configure(text=evento[1])
                if evento[1].startswith("Varrendo"):
                    if self.progress_bar.cget("mode") != "indeterminate":
                        self.progress_bar.configure(mode="indeterminate")
                        self.progress_bar.start()
                else:
                    if self.progress_bar.cget("mode") == "indeterminate":
                        self.progress_bar.stop()
                        self.progress_bar.configure(mode="determinate")
                        self.progress_bar.set(0)
            elif tipo == "finished":
                _, caminho_excel, erro = evento
                self._finalizar_processamento(caminho_excel, erro)

        self.after(100, self._processar_fila_interface)

    def _finalizar_processamento(self, caminho_excel, erro):
        self.progress_bar.stop()
        if self.progress_bar.cget("mode") == "indeterminate":
            self.progress_bar.configure(mode="determinate")
        self.btn_processar.configure(
            text="Iniciar Processamento",
            command=self.iniciar_thread,
            fg_color=self.cor_botao_iniciar,
            hover_color=self.cor_hover_iniciar,
            state="normal"
        )
        if erro:
            self._adicionar_log(f"❌ Erro durante o processamento: {erro}")
            self.lbl_status.configure(text="O processamento terminou com erro.")
        elif caminho_excel:
            self.caminho_excel_gerado = caminho_excel
            self.btn_abrir_excel.configure(state="normal")
            if self.evento_cancelamento and self.evento_cancelamento.is_set():
                self.lbl_status.configure(text="Cancelado. Planilha parcial pronta para abrir.")
            else:
                self.lbl_status.configure(text="Processamento finalizado.")
        else:
            self.lbl_status.configure(text="Processamento finalizado sem planilha.")
        self.evento_cancelamento = None

    def cancelar_processamento(self):
        if self.evento_cancelamento is None:
            return
        self.evento_cancelamento.set()
        self.btn_processar.configure(text="Cancelando...", state="disabled")
        self.log("⏹️ Cancelamento solicitado. Aguardando o término da etapa atual...")

    def iniciar_thread(self):
        """Roda o processamento em uma Thread paralela para não travar a janela."""
        if self.evento_cancelamento is not None:
            self.cancelar_processamento()
            return

        caminho = self.entry_caminho.get().strip()
        if not caminho:
            self.txt_console.delete("1.0", "end")
            self.log("⚠️ Por favor, selecione ou cole o caminho de uma pasta.")
            return

        # Prepara a interface para a execução
        self.txt_console.delete("1.0", "end")
        self.progress_bar.set(0)
        self.lbl_status.configure(text="Iniciando...")
        self.btn_abrir_excel.configure(state="disabled")

        apenas_pasta_atual = self.var_apenas_pasta_atual.get()
        try:
            data_inicio = self._ler_data(self.entry_data_inicio.get())
            data_fim = self._ler_data(self.entry_data_fim.get())
        except ValueError as erro:
            self.log(f"⚠️ {erro}")
            self.lbl_status.configure(text="")
            return

        if data_inicio and data_fim and data_inicio > data_fim:
            self.log("⚠️ A data de início não pode ser posterior à data do fim.")
            self.lbl_status.configure(text="")
            return

        self.evento_cancelamento = threading.Event()
        self.btn_processar.configure(
            text="Cancelar",
            command=self.cancelar_processamento,
            fg_color="#c0392b",
            hover_color="#922b21",
            state="normal"
        )

        # Cria a thread executando a função em segundo plano
        thread = threading.Thread(
            target=self.rodar_processamento,
            args=(caminho, apenas_pasta_atual, data_inicio, data_fim, self.evento_cancelamento),
            daemon=True
        )
        thread.start()

    @staticmethod
    def _ler_data(valor: str):
        valor = valor.strip()
        if not valor:
            return None
        try:
            return datetime.strptime(valor, "%d/%m/%Y").date()
        except ValueError as erro:
            raise ValueError("Informe as datas no formato DD/MM/AAAA.") from erro

    def rodar_processamento(
        self,
        caminho: str,
        apenas_pasta_atual: bool,
        data_inicio,
        data_fim,
        evento_cancelamento: threading.Event
    ):
        try:
            caminho_excel = executar_processamento(
                caminho_pasta=caminho,
                apenas_pasta_atual=apenas_pasta_atual,
                data_inicio=data_inicio,
                data_fim=data_fim,
                callback_log=self.log,
                callback_progresso=self.atualizar_progresso,
                evento_cancelamento=evento_cancelamento,
                callback_status=self.atualizar_status
            )
        except Exception as erro:
            self.fila_interface.put(("finished", None, str(erro)))
            return
        self.fila_interface.put(("finished", caminho_excel, None))

    def abrir_planilha(self):
        """Abre a planilha gerada usando o programa padrão do Windows (Excel)."""
        if self.caminho_excel_gerado and os.path.exists(self.caminho_excel_gerado):
            os.startfile(self.caminho_excel_gerado)


if __name__ == "__main__":
    app = AppAssinaturas()
    app.mainloop()