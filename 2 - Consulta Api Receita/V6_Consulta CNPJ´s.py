import customtkinter as ctk
from tkinter import filedialog, messagebox
import pandas as pd
import requests
import time
import threading
import os
import re
from datetime import timedelta
from openpyxl import load_workbook, Workbook

# --- CONFIGURAÇÃO VISUAL ---
ctk.set_appearance_mode("Dark")
ctk.set_default_color_theme("blue")

# --- IMPORTAÇÃO PDF ---
PDF_DISPONIVEL = False
try:
    from reportlab.lib.pagesizes import A4
    from reportlab.pdfgen import canvas
    from reportlab.lib.units import cm
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.platypus import Paragraph
    PDF_DISPONIVEL = True
except ImportError:
    pass

# --- FUNÇÕES UTILITÁRIAS ---

def format_timedelta(seconds):
    """Formata segundos em HH:MM:SS."""
    return str(timedelta(seconds=int(seconds)))

def limpar_cnpj(cnpj):
    """Remove caracteres não numéricos e completa com zeros."""
    cnpj_str = str(cnpj) if pd.notna(cnpj) else ''
    return re.sub(r'\D', '', cnpj_str).zfill(14)

def formatar_cnpj(cnpj_limpo):
    """Formata XX.XXX.XXX/XXXX-XX."""
    if len(cnpj_limpo) == 14:
        return f"{cnpj_limpo[:2]}.{cnpj_limpo[2:5]}.{cnpj_limpo[5:8]}/{cnpj_limpo[8:12]}-{cnpj_limpo[12:14]}"
    return cnpj_limpo

def consultar_cnpj_api(cnpj):
    """Consulta API ReceitaWS (Gratuita: 3 consultas/min)."""
    url = f"https://receitaws.com.br/v1/cnpj/{cnpj}"
    try:
        r = requests.get(url, timeout=15)
        if r.status_code == 200:
            dados = r.json()
            if 'cnpj' not in dados: dados['cnpj'] = cnpj
            if dados.get('status') == 'ERROR':
                 return {"cnpj": cnpj, "nome": f"ERRO: {dados.get('message', 'CNPJ Inválido')}", "status_api": "ERROR"}
            return dados
        elif r.status_code == 429:
            return {"cnpj": cnpj, "status_code": 429}
        else:
            return {"cnpj": cnpj, "nome": f"ERRO HTTP: {r.status_code}", "status_api": "ERROR"}
            
    except requests.exceptions.RequestException as e:
        return {"cnpj": cnpj, "nome": f"ERRO Conexão: {e}", "status_api": "ERROR"}
    except Exception as e:
        return {"cnpj": cnpj, "nome": f"ERRO Desconhecido: {e}", "status_api": "ERROR"}

# --- JANELA 1: CONSULTA ÚNICA (Com PDF Completo) ---

class SingleQueryWindow(ctk.CTkToplevel):
    COLUNAS_DESEJADAS = [
        'nome', 'fantasia', 'situacao', 'abertura', 'data_situacao',
        'natureza_juridica', 'logradouro', 'numero', 'complemento', 'bairro', 
        'municipio', 'uf', 'cep', 'email', 'telefone', 'capital_social', 'porte',
        'efr', 'motivo_situacao'
    ]
    
    def __init__(self, master, home_callback):
        super().__init__(master)
        self.title("Consulta CNPJ Única")
        self.geometry("700x750")
        self.home_callback = home_callback
        
        self.after(100, self.lift)
        self.after(200, self.focus_force)

        self.cnpj_var = ctk.StringVar()
        self.status_var = ctk.StringVar(value="Aguardando CNPJ...")
        self.current_data = None

        self.criar_widgets()

    def criar_widgets(self):
        self.main_frame = ctk.CTkFrame(self, corner_radius=15)
        self.main_frame.pack(fill="both", expand=True, padx=20, pady=20)
        
        btn_voltar = ctk.CTkButton(self.main_frame, text="<< Voltar", width=100, fg_color="transparent", border_width=1, command=self.voltar_home)
        btn_voltar.pack(anchor="w", pady=(10, 10), padx=10)

        lbl_cnpj = ctk.CTkLabel(self.main_frame, text="Digite o CNPJ (Apenas números):", font=("Roboto", 14))
        lbl_cnpj.pack(anchor="w", padx=15)

        self.entry_cnpj = ctk.CTkEntry(self.main_frame, textvariable=self.cnpj_var, placeholder_text="Ex: 00000000000191", height=40, font=("Roboto", 16))
        self.entry_cnpj.pack(fill="x", padx=15, pady=(5, 15))
        self.entry_cnpj.bind('<Return>', lambda event: self.iniciar_consulta_thread())

        frame_acoes = ctk.CTkFrame(self.main_frame, fg_color="transparent")
        frame_acoes.pack(fill="x", padx=15, pady=(0, 15))

        self.btn_consultar = ctk.CTkButton(frame_acoes, text="CONSULTAR AGORA", height=40, command=self.iniciar_consulta_thread, font=("Roboto", 12, "bold"))
        self.btn_consultar.pack(side="left", fill="x", expand=True, padx=(0, 10))

        pdf_text = "BAIXAR CARTÃO CNPJ (PDF)" if PDF_DISPONIVEL else "PDF (Instale ReportLab)"
        state_pdf = "disabled"
        
        self.btn_pdf = ctk.CTkButton(frame_acoes, text=pdf_text, height=40, fg_color="#D32F2F", hover_color="#B71C1C", command=self.gerar_pdf, state=state_pdf)
        self.btn_pdf.pack(side="right", fill="x", expand=True, padx=(10, 0))

        lbl_status = ctk.CTkLabel(self.main_frame, textvariable=self.status_var, text_color="#4FC3F7")
        lbl_status.pack(anchor="w", padx=15, pady=(0, 10))

        self.resultado_frame = ctk.CTkScrollableFrame(self.main_frame, label_text="Dados da Empresa")
        self.resultado_frame.pack(fill="both", expand=True, padx=15, pady=(0, 15))

    def voltar_home(self):
        self.destroy()
        self.home_callback()

    def gerar_pdf(self):
        if not PDF_DISPONIVEL or not self.current_data:
            messagebox.showwarning("Atenção", "Dados não carregados.")
            return

        data = self.current_data
        
        # Nome do arquivo
        data_atual_nome = time.strftime('%d%m%Y')
        nome_emp_limpo = re.sub(r'[\\/:*?"<>|]', '', data.get('nome', 'Empresa'))[:40].strip()
        novo_nome_arquivo = f"{data_atual_nome} - {nome_emp_limpo}.pdf"
        
        filename = filedialog.asksaveasfilename(
            defaultextension=".pdf", initialfile=novo_nome_arquivo, 
            title="Salvar Cartão CNPJ", filetypes=[("Arquivos PDF", "*.pdf")]
        )
        
        if not filename: return

        try:
            # --- LAYOUT ESTILO RECEITA FEDERAL ---
            c = canvas.Canvas(filename, pagesize=A4)
            width, height = A4
            
            margin_left = 1.5 * cm
            margin_top = height - 1.5 * cm
            area_width = width - (2 * margin_left)
            
            styles = getSampleStyleSheet()
            style_label = ParagraphStyle('Label', fontName='Helvetica-Bold', fontSize=7, leading=8, textColor='gray')
            style_content = ParagraphStyle('Content', fontName='Helvetica-Bold', fontSize=9, leading=10)
            
            y_pos = margin_top

            def draw_box(label, content, x, y, w, h=0.9*cm):
                # Rótulo
                p_label = Paragraph(label.upper(), style_label)
                p_label.wrapOn(c, w - 4, h)
                p_label.drawOn(c, x + 2, y + h - 10)
                
                # Conteúdo
                if content is None or content == "": content = "*****"
                p_content = Paragraph(str(content), style_content)
                cw, ch = p_content.wrapOn(c, w - 4, h)
                offset_y = (h - ch) / 2 if ch < h else 2
                p_content.drawOn(c, x + 2, y + offset_y)
                
                # Borda
                c.setLineWidth(0.5)
                c.setStrokeColor("black")
                c.rect(x, y, w, h)

            # Título
            c.setFont("Helvetica-Bold", 12)
            c.drawCentredString(width / 2, y_pos, "COMPROVANTE DE INSCRIÇÃO E DE SITUAÇÃO CADASTRAL")
            y_pos -= 1.0 * cm 

            # Linha 1
            altura_linha = 1.0 * cm
            largura_cnpj = 5 * cm
            largura_abertura = 4 * cm
            
            draw_box("NÚMERO DE INSCRIÇÃO", formatar_cnpj(data.get('cnpj', '')), margin_left, y_pos, largura_cnpj, altura_linha)
            draw_box("DATA DE ABERTURA", data.get('abertura', ''), margin_left + largura_cnpj, y_pos, largura_abertura, altura_linha)
            y_pos -= altura_linha

            # Linha 2
            draw_box("NOME EMPRESARIAL", data.get('nome', ''), margin_left, y_pos, area_width, altura_linha)
            y_pos -= altura_linha

            # Linha 3
            draw_box("TÍTULO DO ESTABELECIMENTO (NOME DE FANTASIA)", data.get('fantasia', '*****'), margin_left, y_pos, area_width, altura_linha)
            y_pos -= altura_linha

            # Linha 4
            largura_porte = 5 * cm
            draw_box("PORTE", data.get('porte', ''), margin_left, y_pos, largura_porte, altura_linha)
            capital = data.get('capital_social', '')
            if capital: capital = f"R$ {capital}"
            draw_box("CAPITAL SOCIAL", capital, margin_left + largura_porte, y_pos, area_width - largura_porte, altura_linha)
            y_pos -= altura_linha

            # Linha 5
            altura_nj = 1.2 * cm
            draw_box("CÓDIGO E DESCRIÇÃO DA NATUREZA JURÍDICA", data.get('natureza_juridica', ''), margin_left, y_pos, area_width, altura_nj)
            y_pos -= altura_nj

            y_pos -= 0.3 * cm 
            
            # Linha 6 (Endereço)
            largura_num = 2.5 * cm
            largura_comp = 5 * cm
            largura_log = area_width - largura_num - largura_comp
            
            draw_box("LOGRADOURO", data.get('logradouro', ''), margin_left, y_pos, largura_log, altura_linha)
            draw_box("NÚMERO", data.get('numero', ''), margin_left + largura_log, y_pos, largura_num, altura_linha)
            draw_box("COMPLEMENTO", data.get('complemento', ''), margin_left + largura_log + largura_num, y_pos, largura_comp, altura_linha)
            y_pos -= altura_linha

            # Linha 7
            largura_cep = 3 * cm
            largura_uf = 1.5 * cm
            largura_bairro = 5 * cm
            largura_mun = area_width - largura_cep - largura_uf - largura_bairro
            
            draw_box("CEP", data.get('cep', ''), margin_left, y_pos, largura_cep, altura_linha)
            draw_box("BAIRRO/DISTRITO", data.get('bairro', ''), margin_left + largura_cep, y_pos, largura_bairro, altura_linha)
            draw_box("MUNICÍPIO", data.get('municipio', ''), margin_left + largura_cep + largura_bairro, y_pos, largura_mun, altura_linha)
            draw_box("UF", data.get('uf', ''), margin_left + largura_cep + largura_bairro + largura_mun, y_pos, largura_uf, altura_linha)
            y_pos -= altura_linha

            y_pos -= 0.3 * cm
            
            # Linha 8 (Contato)
            largura_email = area_width * 0.6
            largura_tel = area_width * 0.4
            
            draw_box("ENDEREÇO ELETRÔNICO (E-MAIL)", data.get('email', ''), margin_left, y_pos, largura_email, altura_linha)
            draw_box("TELEFONE", data.get('telefone', ''), margin_left + largura_email, y_pos, largura_tel, altura_linha)
            y_pos -= altura_linha

            y_pos -= 0.3 * cm
            
            # Linha 9 (Situação)
            draw_box("ENTE FEDERATIVO RESPONSÁVEL (EFR)", data.get('efr', '*****'), margin_left, y_pos, area_width, altura_linha)
            y_pos -= altura_linha
            
            largura_data_sit = 4 * cm
            largura_sit = area_width - largura_data_sit
            
            draw_box("SITUAÇÃO CADASTRAL", data.get('situacao', ''), margin_left, y_pos, largura_sit, altura_linha)
            draw_box("DATA DA SITUAÇÃO CADASTRAL", data.get('data_situacao', ''), margin_left + largura_sit, y_pos, largura_data_sit, altura_linha)
            y_pos -= altura_linha

            # Rodapé
            c.setFont("Helvetica-Oblique", 8)
            c.drawString(margin_left, 1.5 * cm, f"Emitido em: {time.strftime('%d/%m/%Y às %H:%M:%S')}")

            c.showPage()
            c.save()
            messagebox.showinfo("Sucesso", f"PDF salvo com sucesso!")

        except Exception as e:
            messagebox.showerror("Erro PDF", f"Erro ao gerar PDF: {e}")

    def exibir_resultado(self, dados):
        self.current_data = dados 
        
        for widget in self.resultado_frame.winfo_children():
            widget.destroy()

        is_success = 'nome' in dados and not dados['nome'].startswith("ERRO")
        if is_success and PDF_DISPONIVEL:
            self.btn_pdf.configure(state="normal")
        else:
            self.btn_pdf.configure(state="disabled")

        if 'nome' in dados and str(dados['nome']).startswith("ERRO"):
            ctk.CTkLabel(self.resultado_frame, text=f"{dados['nome']}", text_color="red", wraplength=500).pack(anchor="w")
            return

        cnpj_fmt = formatar_cnpj(dados.get('cnpj', ''))
        ctk.CTkLabel(self.resultado_frame, text=f"CNPJ: {cnpj_fmt}", font=("Roboto", 16, "bold")).pack(anchor="w", pady=(5,0))
        
        situacao = dados.get('situacao', 'N/A')
        cor_sit = "#66BB6A" if situacao == "ATIVA" else "#EF5350"
        ctk.CTkLabel(self.resultado_frame, text=f"Situação: {situacao}", font=("Roboto", 14, "bold"), text_color=cor_sit).pack(anchor="w", pady=(0,10))
        
        for col in self.COLUNAS_DESEJADAS:
            if col not in ['nome', 'fantasia', 'situacao', 'cnpj']:
                valor = dados.get(col, "-")
                titulo = col.replace('_', ' ').upper()
                
                f_linha = ctk.CTkFrame(self.resultado_frame, fg_color="transparent")
                f_linha.pack(fill="x", pady=2)
                
                ctk.CTkLabel(f_linha, text=f"{titulo}:", width=150, anchor="w", font=("Roboto", 11, "bold")).pack(side="left")
                ctk.CTkLabel(f_linha, text=str(valor), anchor="w", wraplength=350).pack(side="left", fill="x", expand=True)

    def iniciar_consulta_thread(self):
        cnpj_input = self.cnpj_var.get()
        cnpj = limpar_cnpj(cnpj_input)
        if len(cnpj) != 14:
            self.status_var.set("Erro: Digite 14 números.")
            return

        self.btn_consultar.configure(state="disabled")
        self.status_var.set("Buscando dados na Receita...")
        threading.Thread(target=self.executar_consulta, args=(cnpj,)).start()

    def executar_consulta(self, cnpj):
        resultado = consultar_cnpj_api(cnpj)
        if "status_code" in resultado and resultado["status_code"] == 429:
             time.sleep(2)
             resultado = {"cnpj": cnpj, "nome": "ERRO: Limite de consultas. Tente novamente em 1 min."}
        
        self.after(0, lambda: self.exibir_resultado(resultado))
        self.after(0, lambda: self.status_var.set("Consulta finalizada."))
        self.after(0, lambda: self.btn_consultar.configure(state="normal"))

# --- JANELA 2: CONSULTA EM LOTE (Com Pause, Timer e Contadores) ---

class BatchQueryWindow(ctk.CTkToplevel):
    def __init__(self, master, home_callback):
        super().__init__(master)
        self.title("Robô de Consulta em Lote - V3")
        self.geometry("800x750")
        self.home_callback = home_callback

        self.caminho_entrada = ctk.StringVar()
        self.caminho_saida = ctk.StringVar()
        
        # Variáveis de Controle
        self.processando = False 
        self.pausado = False
        self.total_registros = 0
        self.total_erros = 0
        
        self.COLUNAS_DESEJADAS = SingleQueryWindow.COLUNAS_DESEJADAS
        self.DELAY_ENTRE_CONSULTAS = 20 # Segundos

        self.criar_widgets()

    def criar_widgets(self):
        self.main_frame = ctk.CTkFrame(self, corner_radius=15)
        self.main_frame.pack(fill="both", expand=True, padx=20, pady=20)
        
        # 1. Cabeçalho
        ctk.CTkButton(self.main_frame, text="<< Voltar", width=80, fg_color="transparent", border_width=1, command=self.voltar_home).pack(anchor="w", pady=10, padx=15)

        # 2. Configuração de Arquivos
        grid_frame = ctk.CTkFrame(self.main_frame, fg_color="transparent")
        grid_frame.pack(fill="x", padx=15)

        ctk.CTkLabel(grid_frame, text="Arquivo Excel de Entrada:").grid(row=0, column=0, sticky="w", pady=(0,5))
        self.entry_in = ctk.CTkEntry(grid_frame, textvariable=self.caminho_entrada)
        self.entry_in.grid(row=1, column=0, sticky="ew", padx=(0,10))
        ctk.CTkButton(grid_frame, text="Buscar", width=80, command=self.buscar_arquivo).grid(row=1, column=1)

        ctk.CTkLabel(grid_frame, text="Pasta de Saída:").grid(row=2, column=0, sticky="w", pady=(10,5))
        self.entry_out = ctk.CTkEntry(grid_frame, textvariable=self.caminho_saida)
        self.entry_out.grid(row=3, column=0, sticky="ew", padx=(0,10))
        ctk.CTkButton(grid_frame, text="Pasta", width=80, command=self.buscar_saida).grid(row=3, column=1)
        grid_frame.columnconfigure(0, weight=1)

        # 3. Painel de Status (Dashboard)
        status_frame = ctk.CTkFrame(self.main_frame, fg_color="#2b2b2b", corner_radius=10)
        status_frame.pack(fill="x", padx=15, pady=15)

        # Labels do Dashboard
        self.lbl_progresso_qtd = ctk.CTkLabel(status_frame, text="Progresso: 0/0", font=("Roboto", 16, "bold"))
        self.lbl_progresso_qtd.pack(side="left", padx=20, pady=10)

        self.lbl_erros = ctk.CTkLabel(status_frame, text="Erros: 0", font=("Roboto", 16, "bold"), text_color="#ff5252") # Vermelho
        self.lbl_erros.pack(side="left", padx=20, pady=10)

        self.lbl_tempo = ctk.CTkLabel(status_frame, text="Tempo Restante: --:--:--", font=("Roboto", 16))
        self.lbl_tempo.pack(side="right", padx=20, pady=10)

        # Barra de Progresso
        self.progress_bar = ctk.CTkProgressBar(self.main_frame)
        self.progress_bar.pack(fill="x", padx=15, pady=(0, 10))
        self.progress_bar.set(0)

        # 4. Botões de Controle
        ctrl_frame = ctk.CTkFrame(self.main_frame, fg_color="transparent")
        ctrl_frame.pack(fill="x", padx=15, pady=5)

        self.btn_iniciar = ctk.CTkButton(ctrl_frame, text="INICIAR PROCESSAMENTO", height=45, fg_color="#2E7D32", hover_color="#1B5E20", command=self.iniciar_thread)
        self.btn_iniciar.pack(side="left", fill="x", expand=True, padx=(0,5))

        # Botão Pause (Corrigido)
        self.btn_pause = ctk.CTkButton(ctrl_frame, text="PAUSAR", height=45, fg_color="#F9A825", hover_color="#F57F17", state="disabled", command=self.alternar_pausa)
        self.btn_pause.pack(side="left", fill="x", expand=True, padx=5)

        # Botão Stop (Corrigido erro width)
        self.btn_stop = ctk.CTkButton(ctrl_frame, text="PARAR TUDO", height=45, fg_color="#C62828", hover_color="#B71C1C", state="disabled", command=self.parar_processo)
        self.btn_stop.pack(side="left", fill="x", expand=True, padx=(5,0))

        # 5. Log de Execução
        ctk.CTkLabel(self.main_frame, text="Log de Execução:").pack(anchor="w", padx=15, pady=(10,0))
        self.log_box = ctk.CTkTextbox(self.main_frame, height=150)
        self.log_box.pack(fill="both", expand=True, padx=15, pady=(5,15))
        self.log_box.configure(state="disabled")

    def log_message(self, mensagem, erro=False):
        """Escreve no console da interface"""
        self.log_box.configure(state="normal")
        prefixo = "[ERRO] " if erro else "[OK] "
        texto_completo = f"{time.strftime('%H:%M:%S')} - {prefixo}{mensagem}\n"
        self.log_box.insert("end", texto_completo)
        self.log_box.see("end")
        self.log_box.configure(state="disabled")

    def alternar_pausa(self):
        if self.pausado:
            # Retomar
            self.pausado = False
            self.btn_pause.configure(text="PAUSAR", fg_color="#F9A825", hover_color="#F57F17") # Amarelo
            self.log_message("Processo Retomado.")
        else:
            # Pausar
            self.pausado = True
            self.btn_pause.configure(text="RETOMAR", fg_color="#0277BD", hover_color="#01579B") # Azul
            self.log_message("Processo Pausado pelo Usuário.")

    def voltar_home(self):
        if self.processando:
            messagebox.showwarning("Aviso", "Pare o processo antes de sair.")
            return
        self.destroy()
        self.home_callback()

    def buscar_arquivo(self):
        arquivo = filedialog.askopenfilename(filetypes=[("Excel", "*.xlsx")])
        if arquivo: self.caminho_entrada.set(arquivo)

    def buscar_saida(self):
        pasta = filedialog.askdirectory()
        if pasta: self.caminho_saida.set(pasta)

    def iniciar_thread(self):
        if not self.caminho_entrada.get() or not self.caminho_saida.get():
            messagebox.showwarning("Ops", "Selecione entrada e saída.")
            return
        
        self.processando = True
        self.pausado = False
        self.total_erros = 0
        
        # Reset UI
        self.btn_iniciar.configure(state="disabled")
        self.btn_stop.configure(state="normal")
        self.btn_pause.configure(state="normal", text="PAUSAR", fg_color="#F9A825")
        
        self.log_box.configure(state="normal")
        self.log_box.delete("1.0", "end")
        self.log_box.configure(state="disabled")
        
        threading.Thread(target=self.executar_robo).start()

    def parar_processo(self):
        self.processando = False
        self.pausado = False # Destrava se estiver pausado para poder sair
        self.log_message("Comando de parada recebido...")

    def atualizar_dashboard(self, index, total, erros, tempo_restante_seg):
        pct = (index / total)
        tempo_str = str(timedelta(seconds=int(tempo_restante_seg)))
        
        self.progress_bar.set(pct)
        self.lbl_progresso_qtd.configure(text=f"Progresso: {index}/{total}")
        self.lbl_erros.configure(text=f"Erros: {erros}")
        self.lbl_tempo.configure(text=f"Falta Aprox: {tempo_str}")

    def executar_robo(self):
        path_out = os.path.join(self.caminho_saida.get(), "RESULTADOS_CNPJ.xlsx")
        
        if not os.path.exists(path_out):
            wb = Workbook()
            ws = wb.active
            ws.append(self.COLUNAS_DESEJADAS + ['origem_cnpj', 'status_consulta'])
            wb.save(path_out)

        try:
            df = pd.read_excel(self.caminho_entrada.get())
            col_cnpj = next((c for c in df.columns if 'CNPJ' in c.upper()), None)
            
            if not col_cnpj:
                self.after(0, lambda: messagebox.showerror("Erro", "Coluna CNPJ não encontrada."))
                return

            total_linhas = len(df)
            inicio_processo = time.time()
            consultas_realizadas = 0
            
            for i, row in df.iterrows():
                # 1. Checagem de Parada Total
                if not self.processando: break
                
                # 2. Checagem de Pausa (Loop infinito até despausar)
                while self.pausado:
                    if not self.processando: break # Se clicar em parar enquanto pausado
                    time.sleep(1)
                    # Não faz nada, só espera

                cnpj_raw = row[col_cnpj]
                cnpj_limpo = limpar_cnpj(cnpj_raw)
                
                # --- LÓGICA DE ESTIMATIVA DE TEMPO ---
                consultas_realizadas += 1
                tempo_decorrido = time.time() - inicio_processo
                if consultas_realizadas > 0:
                    tempo_medio = tempo_decorrido / consultas_realizadas
                    falta = total_linhas - consultas_realizadas
                    tempo_restante = falta * tempo_medio
                else:
                    tempo_restante = 0

                # Atualiza UI (via .after para thread safety)
                self.after(0, lambda idx=consultas_realizadas, t=total_linhas, e=self.total_erros, tr=tempo_restante: 
                           self.atualizar_dashboard(idx, t, e, tr))

                if len(cnpj_limpo) == 14:
                    res = consultar_cnpj_api(cnpj_limpo)
                    
                    if res.get('status_code') == 429:
                        self.after(0, lambda: self.log_message(f"Limite API (429). Aguardando 65s...", erro=True))
                        time.sleep(65)
                        res = consultar_cnpj_api(cnpj_limpo)

                    status_log = "Sucesso"
                    
                    # Verifica erro real
                    if "status_api" in res and res["status_api"] == "ERROR":
                        status_log = res.get('nome', 'Erro desconhecido')
                        self.total_erros += 1
                        self.after(0, lambda m=f"CNPJ {cnpj_limpo}: {status_log}": self.log_message(m, erro=True))
                    else:
                        self.after(0, lambda m=f"CNPJ {cnpj_limpo}: Encontrado": self.log_message(m))

                    try:
                        wb = load_workbook(path_out)
                        ws = wb.active
                        linha = []
                        for col in self.COLUNAS_DESEJADAS:
                            val = res.get(col, "")
                            if isinstance(val, list): val = str(val)
                            linha.append(val)
                        linha.append(str(cnpj_raw))
                        linha.append(status_log)
                        ws.append(linha)
                        wb.save(path_out)
                        wb.close()
                    except Exception as e:
                        self.total_erros += 1
                        self.after(0, lambda m=f"Erro Excel: {e}": self.log_message(m, erro=True))
                
                else:
                    self.total_erros += 1
                    self.after(0, lambda m=f"CNPJ Inválido: {cnpj_raw}": self.log_message(m, erro=True))

                # Delay entre consultas (com verificação de pause/stop no meio do delay)
                for _ in range(int(self.DELAY_ENTRE_CONSULTAS)):
                    if not self.processando: break
                    if self.pausado: break 
                    time.sleep(1)

            self.after(0, lambda: self.log_message("FIM DO PROCESSO."))
            self.after(0, lambda: messagebox.showinfo("Fim", "Processamento concluído."))

        except Exception as e:
            self.after(0, lambda: messagebox.showerror("Erro Crítico", str(e)))
        
        finally:
            self.processando = False
            self.after(0, lambda: self.btn_iniciar.configure(state="normal"))
            self.after(0, lambda: self.btn_pause.configure(state="disabled"))
            self.after(0, lambda: self.btn_stop.configure(state="disabled"))

# --- MENU PRINCIPAL ---

class StartupWindow(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title("Sistema de Consulta CNPJ")
        self.geometry("600x600")
        
        screen_width = self.winfo_screenwidth()
        screen_height = self.winfo_screenheight()
        x = (screen_width/2) - (500/2)
        y = (screen_height/2) - (450/2)
        self.geometry('%dx%d+%d+%d' % (500, 450, x, y))

        self.criar_widgets()

    def criar_widgets(self):
        self.lbl_title = ctk.CTkLabel(self, text="Consultor CNPJ", font=("Roboto", 24, "bold"))
        self.lbl_title.pack(pady=(60, 40))

        self.btn_single = ctk.CTkButton(self, text="CONSULTA ÚNICA", width=250, height=50, corner_radius=20, font=("Roboto", 14), command=lambda: self.abrir_modulo(SingleQueryWindow))
        self.btn_single.pack(pady=15)

        self.btn_batch = ctk.CTkButton(self, text="CONSULTA EM LOTE (EXCEL)", width=250, height=50, corner_radius=20, font=("Roboto", 14), fg_color="#546E7A", hover_color="#455A64", command=lambda: self.abrir_modulo(BatchQueryWindow))
        self.btn_batch.pack(pady=15)

        ctk.CTkLabel(self, text="v3.0 09-12-2025", text_color="gray").pack(side="bottom", pady=20)

    def abrir_modulo(self, classe_janela):
        self.withdraw()
        janela = classe_janela(self, self.show_me)
        janela.protocol("WM_DELETE_WINDOW", lambda: self.fechar_filha(janela))

    def show_me(self):
        self.deiconify()

    def fechar_filha(self, janela):
        janela.destroy()
        self.deiconify()

if __name__ == "__main__":
    app = StartupWindow()
    app.mainloop()