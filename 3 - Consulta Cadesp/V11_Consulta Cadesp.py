import customtkinter as ctk
import threading
import time
import os
import pandas as pd
import shutil
import socket
from datetime import datetime, timedelta
from PIL import Image

# Selenium e Webdriver
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.support.ui import WebDriverWait, Select
from selenium.webdriver.support import expected_conditions as EC
from webdriver_manager.chrome import ChromeDriverManager

# Tenta importar o ddddocr
try:
    import ddddocr
    TEM_OCR = True
except ImportError:
    TEM_OCR = False

# --- Configurações Visuais ---
ctk.set_appearance_mode("Dark")
ctk.set_default_color_theme("green")

class App(ctk.CTk):
    def __init__(self):
        super().__init__()

        # Configuração da Janela
        self.title("Robô CADESP - V24")
        self.geometry("1000x800")
        
        # Variáveis de Controle
        self.path_entrada = ""
        self.path_pasta_saida = ""
        self.stop_event = threading.Event()
        self.pause_event = threading.Event()
        self.pause_event.set() # Começa desbloqueado
        self.processo_ativo = False

        self.montar_layout()

        if not TEM_OCR:
            self.log("AVISO CRÍTICO: Instale 'ddddocr' (pip install ddddocr)", "ERRO")

    def montar_layout(self):
        # Frame Principal
        self.main_frame = ctk.CTkFrame(self)
        self.main_frame.pack(fill="both", expand=True, padx=10, pady=10)

        # Cabeçalho
        self.lbl_titulo = ctk.CTkLabel(self.main_frame, text="Consulta I.E -  CADESP", font=("Roboto", 22, "bold"))
        self.lbl_titulo.pack(pady=15, anchor="w", padx=20)

        # --- Painel de Status ---
        self.frame_status = ctk.CTkFrame(self.main_frame, fg_color="#2b2b2b")
        self.frame_status.pack(fill="x", padx=20, pady=5)

        # Labels de Métricas
        self.lbl_progresso = ctk.CTkLabel(self.frame_status, text="Progresso: 0/0 (0%)", font=("Roboto", 16))
        self.lbl_progresso.pack(side="left", padx=20, pady=15)

        self.lbl_tempo = ctk.CTkLabel(self.frame_status, text="Estimativa: --:--:--", text_color="#3498db", font=("Roboto", 16, "bold"))
        self.lbl_tempo.pack(side="left", padx=20, pady=15)

        self.lbl_erros = ctk.CTkLabel(self.frame_status, text="Erros: 0", text_color="#ff4d4d", font=("Roboto", 16, "bold"))
        self.lbl_erros.pack(side="left", padx=20, pady=15)

        # Barra de Progresso
        self.barra_progresso = ctk.CTkProgressBar(self.main_frame, height=15)
        self.barra_progresso.set(0)
        self.barra_progresso.pack(fill="x", padx=20, pady=(0, 20))

        # --- Seleção de Arquivos ---
        self.frame_inputs = ctk.CTkFrame(self.main_frame, fg_color="transparent")
        self.frame_inputs.pack(fill="x", padx=20, pady=5)

        self.btn_entrada = ctk.CTkButton(self.frame_inputs, text="Selecionar Planilha", command=self.sel_entrada, width=180)
        self.btn_entrada.pack(side="left", padx=(0, 10))
        self.lbl_entrada = ctk.CTkLabel(self.frame_inputs, text="Nenhum arquivo...", text_color="gray")
        self.lbl_entrada.pack(side="left")

        self.frame_out = ctk.CTkFrame(self.main_frame, fg_color="transparent")
        self.frame_out.pack(fill="x", padx=20, pady=5)
        self.btn_saida = ctk.CTkButton(self.frame_out, text="Pasta de Saída", command=self.sel_saida, width=180)
        self.btn_saida.pack(side="left", padx=(0, 10))
        self.lbl_saida = ctk.CTkLabel(self.frame_out, text="Nenhuma pasta...", text_color="gray")
        self.lbl_saida.pack(side="left")

        # --- Botões de Ação ---
        self.frame_botoes = ctk.CTkFrame(self.main_frame, fg_color="transparent")
        self.frame_botoes.pack(fill="x", padx=20, pady=15)

        self.btn_iniciar = ctk.CTkButton(self.frame_botoes, text="INICIAR ROBÔ", fg_color="green", font=("Roboto", 14, "bold"), height=45, command=self.iniciar_thread)
        self.btn_iniciar.pack(side="left", fill="x", expand=True, padx=(0, 10))

        self.btn_pausar = ctk.CTkButton(self.frame_botoes, text="PAUSAR", fg_color="#D4AF37", font=("Roboto", 14, "bold"), height=45, state="disabled", command=self.toggle_pause)
        self.btn_pausar.pack(side="left", fill="x", expand=True)

        # --- Log ---
        self.lbl_log = ctk.CTkLabel(self.main_frame, text="Log de Execução:", anchor="w")
        self.lbl_log.pack(fill="x", padx=20, pady=(10, 0))

        self.txt_log = ctk.CTkTextbox(self.main_frame, height=200, font=("Consolas", 12))
        self.txt_log.pack(fill="both", expand=True, padx=20, pady=(5, 20))

    # --- Funções Auxiliares ---
    def log(self, mensagem, tipo="INFO"):
        hora = datetime.now().strftime("%H:%M:%S")
        icon = "[*]"
        if tipo == "ERRO": icon = "[!]"
        elif tipo == "SUCESSO": icon = "[OK]"
        elif tipo == "AGUARDE": icon = "[...]"
        
        texto = f"[{hora}] {icon} {mensagem}\n"
        self.txt_log.insert("end", texto)
        self.txt_log.see("end")

    def sel_entrada(self):
        f = ctk.filedialog.askopenfilename(filetypes=[("Excel", "*.xlsx")])
        if f:
            self.path_entrada = f
            self.lbl_entrada.configure(text=os.path.basename(f))
            self.log(f"Entrada: {f}")

    def sel_saida(self):
        d = ctk.filedialog.askdirectory()
        if d:
            self.path_pasta_saida = d
            self.lbl_saida.configure(text=d)
            self.log(f"Saída: {d}")

    def toggle_pause(self):
        if self.pause_event.is_set():
            self.pause_event.clear()
            self.btn_pausar.configure(text="RETOMAR", fg_color="#17a2b8")
            self.log("--- PAUSADO ---")
        else:
            self.pause_event.set()
            self.btn_pausar.configure(text="PAUSAR", fg_color="#D4AF37")
            self.log("--- RETOMANDO ---")

    def checar_internet(self):
        try:
            socket.create_connection(("8.8.8.8", 53), timeout=3)
            return True
        except:
            return False

    def salvar_seguro(self, df, caminho_final):
        try:
            caminho_temp = caminho_final + ".tmp.xlsx"
            df.to_excel(caminho_temp, index=False)
            if os.path.exists(caminho_temp):
                if os.path.exists(caminho_final):
                    try: os.remove(caminho_final)
                    except: pass
                os.replace(caminho_temp, caminho_final)
                return True
        except Exception as e:
            self.log(f"Erro ao salvar: {e}", "ERRO")
            return False

    def iniciar_thread(self):
        if not self.path_entrada or not self.path_pasta_saida:
            self.log("Selecione os arquivos primeiro!", "ERRO")
            return
        
        self.processo_ativo = True
        self.stop_event.clear()
        self.pause_event.set()
        
        self.btn_iniciar.configure(state="disabled", text="RODANDO...")
        self.btn_pausar.configure(state="normal")
        self.btn_entrada.configure(state="disabled")
        self.btn_saida.configure(state="disabled")

        t = threading.Thread(target=self.processar_dados)
        t.daemon = True
        t.start()

    # --- NÚCLEO ROBÓTICO ---
    def processar_dados(self):
        driver = None
        try:
            ARQ_IN = self.path_entrada
            DIR_OUT = self.path_pasta_saida
            ARQ_OUT = os.path.join(DIR_OUT, "Resultados_CADESP.xlsx")
            CAMINHO_CAPTCHA = os.path.join(DIR_OUT, "temp_captcha.png")

            # Colunas COMPLETAS
            COLUNAS = [
                'CNPJ', 'Inscricao_Estadual', 'Razao_Social', 'Nome_Fantasia', 'Natureza_Juridica',
                'Status', 'Data_Situacao', 'Ocorrencia_Fiscal', 'Posto_Fiscal', 'Regime_Apuracao',
                'Logradouro', 'Numero', 'Complemento', 'Bairro', 'Municipio', 'UF', 'CEP',
                'CNAE_Principal'
            ]
            for i in range(1, 31): COLUNAS.append(f"Atividade_Economica_{i}")

            if TEM_OCR:
                ocr = ddddocr.DdddOcr(show_ad=False)
            else:
                raise Exception("Biblioteca ddddocr faltando!")

            self.log("Carregando Excel...")
            df_in = pd.read_excel(ARQ_IN, dtype={'CNPJ': str})
            
            # Garante colunas
            for c in COLUNAS: 
                if c not in df_in.columns: df_in[c] = ""

            # Retomada
            if os.path.exists(ARQ_OUT):
                try:
                    df_done = pd.read_excel(ARQ_OUT, dtype={'CNPJ': str})
                    done_dict = df_done.set_index('CNPJ')[COLUNAS[1:]].to_dict('index')
                    for idx, row in df_in.iterrows():
                        key = str(row['CNPJ']).zfill(14)
                        vals = done_dict.get(key)
                        if vals and pd.notna(vals.get('Inscricao_Estadual')) and str(vals.get('Inscricao_Estadual')) not in ["", "Erro", "Não Encontrado"]:
                            for k, v in vals.items(): df_in.at[idx, k] = v
                except: pass

            total_regs = len(df_in)
            erros_totais = 0
            
            # --- TIMER PARA ESTIMATIVA ---
            t_inicio_processo = time.time()
            # Contamos quantos realmente processamos (não os pulados) para a média
            processados_na_sessao = 0 

            self.log("Iniciando Chrome...", "INFO")
            options = webdriver.ChromeOptions()
            options.add_argument("--no-sandbox")
            options.add_argument("--disable-dev-shm-usage")
            options.add_argument("--disable-gpu")
            
            driver = webdriver.Chrome(service=Service(ChromeDriverManager().install()), options=options)
            driver.maximize_window()
            wait = WebDriverWait(driver, 15)

            # --- SUA FUNÇÃO ORIGINAL PODEROSA DE EXTRAÇÃO ---
            def extrair_dados_completo(driver_instance):
                dados = {}
                
                def buscar_flexivel(termos_chave):
                    valor_final = ""
                    if isinstance(termos_chave, str): termos_chave = [termos_chave]

                    for termo in termos_chave:
                        if valor_final: break
                        try:
                            # Tenta pelo vizinho (TD ao lado)
                            xpath = f"//td[contains(., '{termo}')]/following-sibling::td"
                            el = driver_instance.find_element(By.XPATH, xpath)
                            txt = el.text.strip()
                            if txt: 
                                valor_final = txt
                                break
                        except: pass

                        # Se falhar, tenta pegar a célula inteira e limpar
                        if not valor_final:
                            try:
                                xpath = f"//td[contains(., '{termo}')]"
                                els = driver_instance.find_elements(By.XPATH, xpath)
                                for el in els:
                                    txt_full = el.text.strip()
                                    if termo in txt_full:
                                        partes = txt_full.split(termo)
                                        if len(partes) > 1:
                                            candidato = partes[-1].strip()
                                            if candidato:
                                                valor_final = candidato
                                                break
                                if valor_final: break
                            except: pass

                    if valor_final:
                        # Limpezas específicas
                        valor_final = valor_final.replace("Informações Complementares", "")
                        valor_final = valor_final.replace("Data Início", "")
                        linhas = [x.strip() for x in valor_final.split('\n') if x.strip()]
                        if linhas: return linhas[0]
                    return ""

                # Mapeamento Completo
                dados['Inscricao_Estadual'] = buscar_flexivel(["IE:", "Inscrição Estadual:"])
                dados['Razao_Social'] = buscar_flexivel(["Nome Empresarial:", "Empresarial:"])
                dados['Nome_Fantasia'] = buscar_flexivel(["Nome Fantasia:", "Fantasia:"])
                dados['Natureza_Juridica'] = buscar_flexivel(["Natureza Jurídica:", "Jurídica:"])
                dados['Logradouro'] = buscar_flexivel("Logradouro:")
                dados['Numero'] = buscar_flexivel("Nº:")
                dados['Complemento'] = buscar_flexivel("Complemento:")
                dados['Bairro'] = buscar_flexivel("Bairro:")
                dados['Municipio'] = buscar_flexivel("Município:")
                dados['UF'] = buscar_flexivel("UF:")
                dados['CEP'] = buscar_flexivel("CEP:")
                dados['Status'] = buscar_flexivel(["Situação Cadastral:", "Cadastral:"])
                dados['Data_Situacao'] = buscar_flexivel(["Data da Situação", "Data da Situação Cadastral:"])
                dados['Ocorrencia_Fiscal'] = buscar_flexivel(["Ocorrência Fiscal:", "Ocorrência"])
                dados['Posto_Fiscal'] = buscar_flexivel(["Posto Fiscal:", "Posto"])
                dados['Regime_Apuracao'] = buscar_flexivel(["Regime de Apuração:", "Regime"])
                dados['CNAE_Principal'] = buscar_flexivel(["CNAE Principal:", "CNAE"])

                # Extração de Atividades Secundárias (Bloco de texto)
                try:
                    texto_pag = driver_instance.find_element(By.TAG_NAME, "body").text
                    if "Atividades Econômicas:" in texto_pag:
                        bloco = texto_pag.split("Atividades Econômicas:")[1]
                        for sw in ["Informações NF-e", "Observação:", "Voltar", "Emitir Certidão", "Copyright"]:
                            if sw in bloco: bloco = bloco.split(sw)[0]
                        bloco = bloco.replace("*", "")
                        linhas_ativ = [l.strip() for l in bloco.split('\n') if l.strip()]
                        for i, l in enumerate(linhas_ativ):
                            if i < 30: dados[f"Atividade_Economica_{i+1}"] = l
                except: pass
                
                return dados
            # -----------------------------------------------------------

            # Loop Principal
            for idx, row in df_in.iterrows():
                if self.stop_event.is_set(): break
                while not self.pause_event.is_set(): time.sleep(1)
                
                val_ie = str(row['Inscricao_Estadual']).strip()
                if pd.notna(row['Inscricao_Estadual']) and val_ie not in ["", "Erro", "Não Encontrado", "nan", "None"]:
                    continue # Pula já feitos

                processados_na_sessao += 1
                cnpj_limpo = str(row['CNPJ']).replace('.','').replace('/','').replace('-','').strip().zfill(14)
                
                max_tentativas = 3
                sucesso = False
                
                for tentativa in range(1, max_tentativas + 1):
                    if self.stop_event.is_set(): break
                    try:
                        if not self.checar_internet():
                            self.log("Aguardando internet...", "AGUARDE")
                            time.sleep(5); continue

                        driver.get("https://www.cadesp.fazenda.sp.gov.br/Pages/Cadastro/Consultas/ConsultaPublica/ConsultaPublica.aspx")
                        
                        # Navegação (Aba CNPJ)
                        try:
                            dd = wait.until(EC.presence_of_element_located((By.TAG_NAME, "select")))
                            sel = Select(dd)
                            if "CNPJ" not in sel.first_selected_option.text.upper():
                                sel.select_by_visible_text("CNPJ"); time.sleep(3)
                        except: pass

                        # Preenchimento
                        inp = wait.until(EC.element_to_be_clickable((By.ID, "ctl00_conteudoPaginaPlaceHolder_filtroTabContainer_filtroEmitirCertidaoTabPanel_valorFiltroTextBox")))
                        inp.click(); inp.clear(); inp.send_keys(cnpj_limpo)

                        # Captcha
                        try:
                            img_el = wait.until(EC.visibility_of_element_located((By.ID, "ctl00_conteudoPaginaPlaceHolder_filtroTabContainer_filtroEmitirCertidaoTabPanel_imagemDinamica")))
                            driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", img_el)
                            time.sleep(0.5)
                            img_el.screenshot(CAMINHO_CAPTCHA)
                            
                            img = Image.open(CAMINHO_CAPTCHA).convert("L")
                            img = img.point(lambda x: 0 if x < 160 else 255, '1')
                            img.save(CAMINHO_CAPTCHA)
                            with open(CAMINHO_CAPTCHA, 'rb') as f: txt_cap = ocr.classification(f.read())
                            txt_cap = txt_cap.lower().replace(" ", "").strip()
                        except: txt_cap = ""

                        if not txt_cap: raise Exception("Captcha vazio")
                        
                        inp_c = driver.find_element(By.ID, "ctl00_conteudoPaginaPlaceHolder_filtroTabContainer_filtroEmitirCertidaoTabPanel_imagemDinamicaTextBox")
                        inp_c.clear(); inp_c.send_keys(txt_cap)
                        inp_c.send_keys(Keys.ENTER)

                        # Validação
                        try:
                            wait.until(lambda d: "Estabelecimento" in d.find_element(By.TAG_NAME, "body").text or 
                                                 "Imagem incorreta" in d.find_element(By.TAG_NAME, "body").text or
                                                 "Não foram encontrados registros" in d.find_element(By.TAG_NAME, "body").text)
                        except: pass
                        
                        pg_txt = driver.find_element(By.TAG_NAME, "body").text

                        if "Imagem incorreta" in pg_txt:
                            if tentativa < max_tentativas: self.log(f"CNPJ {cnpj_limpo}: Captcha inválido.", "AGUARDE")
                            continue
                        elif "Não foram encontrados registros" in pg_txt:
                            self.log(f"CNPJ {cnpj_limpo}: Não encontrado.", "INFO")
                            df_in.at[idx, 'Inscricao_Estadual'] = "Não Encontrado"
                            sucesso = True
                            break
                        elif "Estabelecimento" in pg_txt or "IE:" in pg_txt:
                            # --- AQUI ESTA A CORREÇÃO: CHAMADA DA FUNÇÃO ROBUSTA ---
                            dados_extraidos = extrair_dados_completo(driver)
                            
                            ie_res = dados_extraidos.get('Inscricao_Estadual', '')
                            if ie_res and len(ie_res) > 3:
                                self.log(f"CNPJ {cnpj_limpo}: Sucesso! IE: {ie_res}", "SUCESSO")
                                # Preenche TODAS as colunas no DataFrame
                                for k, v in dados_extraidos.items():
                                    if k in df_in.columns:
                                        df_in.at[idx, k] = v
                                sucesso = True
                                break
                            else:
                                raise Exception("Página abriu mas falha ao ler IE")

                    except Exception as e:
                        if tentativa < max_tentativas:
                            self.log(f"Retentando CNPJ {cnpj_limpo}...", "AGUARDE")
                            time.sleep(2)
                        else:
                            self.log(f"Erro CNPJ {cnpj_limpo}: {e}", "ERRO")
                            erros_totais += 1

                if not sucesso and df_in.at[idx, 'Inscricao_Estadual'] == "":
                     df_in.at[idx, 'Inscricao_Estadual'] = "Erro"

                self.salvar_seguro(df_in, ARQ_OUT)
                
                # --- ATUALIZAÇÃO DE UI E CÁLCULO DE ETA ---
                pct = (idx + 1) / total_regs
                self.barra_progresso.set(pct)
                self.lbl_progresso.configure(text=f"Progresso: {idx + 1}/{total_regs} ({pct:.1%})")
                self.lbl_erros.configure(text=f"Erros: {erros_totais}")

                # Cálculo de Tempo Restante
                if processados_na_sessao > 0:
                    tempo_decorrido = time.time() - t_inicio_processo
                    tempo_medio_por_item = tempo_decorrido / processados_na_sessao
                    itens_restantes = total_regs - (idx + 1)
                    segundos_restantes = int(tempo_medio_por_item * itens_restantes)
                    
                    # Formata HH:MM:SS
                    eta_str = str(timedelta(seconds=segundos_restantes))
                    self.lbl_tempo.configure(text=f"Estimativa: {eta_str}")

            self.log(f"FIM! Salvo em: {ARQ_OUT}", "SUCESSO")
            self.resetar_interface()
            if driver: driver.quit()

        except Exception as e:
            self.log(f"ERRO GERAL: {e}", "ERRO")
            if driver: driver.quit()
            self.resetar_interface()

    def resetar_interface(self):
        self.processo_ativo = False
        self.btn_iniciar.configure(state="normal", text="INICIAR ROBÔ")
        self.btn_pausar.configure(state="disabled")
        self.btn_entrada.configure(state="normal")
        self.btn_saida.configure(state="normal")

if __name__ == "__main__":
    app = App()
    app.mainloop()