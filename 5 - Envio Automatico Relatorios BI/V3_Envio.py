import customtkinter as ctk
import os
import sys 
import time
import json
import threading
import re
import subprocess
from datetime import datetime, timedelta
from io import BytesIO
from PIL import Image
import win32clipboard 

from selenium import webdriver
from selenium.webdriver.firefox.service import Service
from selenium.webdriver.firefox.options import Options
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.common.action_chains import ActionChains
from webdriver_manager.firefox import GeckoDriverManager

# --- CONFIGURAÇÃO ---
DATA_FILE = "sakamoto_dados.json" 
LOG_FILE = "sakamoto_historico.txt"
PROFILE_DIR = os.path.join(os.getcwd(), "firefox_profile_sakamoto")

if not os.path.exists(PROFILE_DIR):
    os.makedirs(PROFILE_DIR)

ctk.set_appearance_mode("Dark")
ctk.set_default_color_theme("green") 

class App(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title("Sakamoto B.I. - Manager Relatorios Whatsapp (Firefox Edition)")
        self.geometry("1100x950")

        self.data_lock = threading.Lock()
        self.scheduler_running = False
        self.is_running = False 
        
        self.reports = self.load_data()
        self.editing_index = None
        self.last_entry = None
        self.day_checkboxes = [] 

        self.create_layout()
        self.refresh_list()
        self.calculate_next_run()
        
        self.scheduler_thread = threading.Thread(target=self.scheduler_loop, daemon=True)
        self.scheduler_thread.start()

    def create_layout(self):
        # HEADER
        self.header_frame = ctk.CTkFrame(self, fg_color="#101010", corner_radius=0, height=90)
        self.header_frame.pack(fill="x")
        
        # Logo
        self.frame_logo = ctk.CTkFrame(self.header_frame, fg_color="transparent")
        self.frame_logo.pack(side="left", padx=20, pady=10)
        ctk.CTkLabel(self.frame_logo, text="DISTRIBUIDORA SAKAMOTO", font=("Segoe UI", 18, "bold"), text_color="#ffffff").pack(anchor="w")
        self.lbl_status = ctk.CTkLabel(self.frame_logo, text="● Sistema Online", text_color="#2ecc71", font=("Arial", 12, "bold"))
        self.lbl_status.pack(anchor="w")

        # Próxima Execução
        self.frame_next = ctk.CTkFrame(self.header_frame, fg_color="#1a1a1a", corner_radius=8, border_color="#333", border_width=1)
        self.frame_next.pack(side="left", fill="both", padx=20, pady=8, expand=True)
        ctk.CTkLabel(self.frame_next, text="PRÓXIMA EXECUÇÃO", font=("Arial", 10, "bold"), text_color="#777").pack(pady=(5,0))
        self.lbl_next_time = ctk.CTkLabel(self.frame_next, text="--:--", font=("Segoe UI", 32, "bold"), text_color="#00FF00")
        self.lbl_next_time.pack(pady=(0,0))
        self.lbl_next_detail = ctk.CTkLabel(self.frame_next, text="Aguardando...", font=("Arial", 12), text_color="#ddd", wraplength=400)
        self.lbl_next_detail.pack(pady=(0,5))

        # Botões Header
        self.frame_actions = ctk.CTkFrame(self.header_frame, fg_color="transparent")
        self.frame_actions.pack(side="right", padx=20)
        self.btn_relogin = ctk.CTkButton(self.frame_actions, text="🔑 Login Web", command=self.open_login_mode, fg_color="#333", hover_color="#444", width=120, height=35)
        self.btn_relogin.pack(pady=15)

        # CORPO
        self.main_container = ctk.CTkFrame(self, fg_color="transparent")
        self.main_container.pack(fill="both", expand=True, padx=20, pady=10)

        # Edição
        self.frame_edit = ctk.CTkFrame(self.main_container, fg_color="#232323", corner_radius=10)
        self.frame_edit.pack(fill="x", pady=(0, 15))
        self.frame_edit.grid_columnconfigure(1, weight=1); self.frame_edit.grid_columnconfigure(3, weight=1)

        ctk.CTkLabel(self.frame_edit, text="Criar / Editar Relatório", font=("Segoe UI", 13, "bold"), text_color="#aaaaaa").grid(row=0, column=0, columnspan=4, pady=10, padx=20, sticky="w")
        
        self.create_input(self.frame_edit, "Título (Legenda):", 1, 0); self.entry_title = self.last_entry
        self.create_input(self.frame_edit, "Horários (08:00):", 1, 2); self.entry_time = self.last_entry
        
        # --- SELETOR DE DIAS DA SEMANA ---
        lbl_days = ctk.CTkLabel(self.frame_edit, text="Dias de Envio:")
        lbl_days.grid(row=2, column=0, padx=15, pady=5, sticky="e")
        self.frame_days = ctk.CTkFrame(self.frame_edit, fg_color="transparent")
        self.frame_days.grid(row=2, column=1, columnspan=3, sticky="w", padx=10)
        
        days_txt = ["Seg", "Ter", "Qua", "Qui", "Sex", "Sáb", "Dom"]
        self.day_vars = []
        for i, day in enumerate(days_txt):
            var = ctk.BooleanVar(value=True)
            self.day_vars.append(var)
            chk = ctk.CTkCheckBox(self.frame_days, text=day, variable=var, width=60, checkbox_width=20, checkbox_height=20, font=("Arial", 11))
            chk.pack(side="left", padx=5)

        self.create_input(self.frame_edit, "Link Power BI:", 3, 0); self.entry_url = self.last_entry; self.entry_url.grid(columnspan=3)
        self.create_input(self.frame_edit, "Nome da Aba:", 4, 0); self.entry_keyword = self.last_entry
        self.create_input(self.frame_edit, "Destinatários:", 4, 2); self.entry_dest = self.last_entry
        self.create_input(self.frame_edit, "Admin (Erro):", 5, 0); self.entry_admin = self.last_entry

        self.btn_frame = ctk.CTkFrame(self.frame_edit, fg_color="transparent")
        self.btn_frame.grid(row=6, column=0, columnspan=4, pady=15)
        self.btn_action = ctk.CTkButton(self.btn_frame, text="Salvar Tarefa", command=self.save_report, fg_color="#2EA043", width=150)
        self.btn_action.pack(side="left", padx=10)
        self.btn_cancel = ctk.CTkButton(self.btn_frame, text="Cancelar", command=self.clear_inputs, fg_color="#444", state="disabled", width=100)
        self.btn_cancel.pack(side="left", padx=10)

        # Lista
        self.filter_frame = ctk.CTkFrame(self.main_container, fg_color="transparent")
        self.filter_frame.pack(fill="x", pady=(0, 5))
        ctk.CTkLabel(self.filter_frame, text="Meus Relatórios", font=("Segoe UI", 14, "bold")).pack(side="left")
        self.entry_search = ctk.CTkEntry(self.filter_frame, placeholder_text="🔍 Pesquisar...", width=250)
        self.entry_search.pack(side="right")
        self.entry_search.bind("<KeyRelease>", self.filter_list_event)

        self.scroll_frame = ctk.CTkScrollableFrame(self.main_container, height=300, fg_color="#181818")
        self.scroll_frame.pack(fill="both", expand=True)

        # Rodapé
        self.frame_bottom = ctk.CTkFrame(self, height=50, fg_color="#101010", corner_radius=0)
        self.frame_bottom.pack(side="bottom", fill="x")
        self.btn_run_now = ctk.CTkButton(self.frame_bottom, text="⚡ EXECUTAR TUDO", command=self.force_run_all, 
                                         fg_color="#d35400", hover_color="#e67e22", height=35, font=("Arial", 12, "bold"))
        self.btn_run_now.pack(side="right", padx=20, pady=10)
        self.textbox_log = ctk.CTkTextbox(self.frame_bottom, height=80, fg_color="#000", text_color="#0f0", font=("Consolas", 10))
        self.textbox_log.pack(side="left", fill="both", expand=True, padx=20, pady=10)

    # --- FUNÇÕES UI ---
    def create_input(self, parent, label, r, c):
        ctk.CTkLabel(parent, text=label).grid(row=r, column=c, padx=15, pady=5, sticky="e")
        entry = ctk.CTkEntry(parent)
        entry.grid(row=r, column=c+1, padx=15, pady=5, sticky="ew")
        self.last_entry = entry

    def clear_inputs(self):
        for e in [self.entry_title, self.entry_url, self.entry_keyword, self.entry_dest, self.entry_admin, self.entry_time]:
            e.delete(0, "end")
        for var in self.day_vars: var.set(True)
        self.editing_index = None
        self.btn_action.configure(text="Salvar Tarefa", fg_color="#2EA043")
        self.btn_cancel.configure(state="disabled")

    def log(self, message):
        timestamp = datetime.now().strftime("%d/%m %H:%M:%S")
        try: self.textbox_log.insert("end", f"[{timestamp}] {message}\n"); self.textbox_log.see("end")
        except: pass
        try:
            with open(LOG_FILE, "a", encoding="utf-8") as f: f.write(f"[{timestamp}] {message}\n")
        except: pass

    def update_status(self, text, color):
        try: self.lbl_status.configure(text=f"● {text}", text_color=color)
        except: pass

    def calculate_next_run(self):
        now = datetime.now(); candidates = []
        with self.data_lock: reports = list(self.reports)
        for item in reports:
            if not item.get('active', True): continue
            allowed_days = item.get('days', [0,1,2,3,4,5,6])
            title = item.get('title', 'Sem Nome')
            found_for_report = False
            for day_offset in range(8):
                if found_for_report: break
                check_date = now + timedelta(days=day_offset)
                if check_date.weekday() not in allowed_days: continue
                is_today = (day_offset == 0)
                for t_str in sorted(item.get('times', [])):
                    try:
                        h, m = map(int, t_str.split(':'))
                        possible_run = check_date.replace(hour=h, minute=m, second=0, microsecond=0)
                        if is_today and possible_run <= now: continue
                        candidates.append((possible_run, title)); found_for_report = True; break
                    except: pass
        if candidates:
            candidates.sort(key=lambda x: x[0])
            next_run = candidates[0][0]
            if next_run.date() == now.date(): day_str = "Hoje"
            elif next_run.date() == (now + timedelta(days=1)).date(): day_str = "Amanhã"
            else: day_str = next_run.strftime("%d/%m")
            self.lbl_next_time.configure(text=next_run.strftime('%H:%M'))
            self.lbl_next_detail.configure(text=f"{day_str} - {candidates[0][1]}")
        else: self.lbl_next_time.configure(text="--:--"); self.lbl_next_detail.configure(text="Sem agendamentos futuros")

    def filter_list_event(self, event=None): self.refresh_list(search_term=self.entry_search.get())
    
    def toggle_status(self, index):
        with self.data_lock: self.reports[index]['active'] = not self.reports[index].get('active', True)
        self.save_data_to_disk(); self.calculate_next_run(); self.refresh_list(self.entry_search.get())

    def refresh_list(self, search_term=""):
        for widget in self.scroll_frame.winfo_children(): widget.destroy()
        with self.data_lock: reports = list(enumerate(self.reports))
        for idx, item in reports:
            if search_term.lower() not in item.get('title', '').lower(): continue
            is_active = item.get('active', True)
            bg = "#2b2b2b" if is_active else "#1f1f1f"; text = "white" if is_active else "#777"
            row = ctk.CTkFrame(self.scroll_frame, fg_color=bg)
            row.pack(fill="x", pady=3, padx=5)
            switch = ctk.CTkSwitch(row, text="", width=40, command=lambda i=idx: self.toggle_status(i))
            if is_active: switch.select()
            else: switch.deselect()
            switch.pack(side="left", padx=10)
            info = ctk.CTkFrame(row, fg_color="transparent")
            info.pack(side="left", padx=5, fill="x", expand=True)
            ctk.CTkLabel(info, text=item.get('title',''), font=("Arial", 12, "bold"), text_color=text, anchor="w").pack(fill="x")
            days_map = ["S", "T", "Q", "Q", "S", "S", "D"]; active_days = item.get('days', [0,1,2,3,4,5,6])
            days_str = "".join([days_map[d] for d in sorted(active_days)]) if len(active_days) < 7 else "Todos os dias"
            dest = item.get('destination', '')[:35]
            ctk.CTkLabel(info, text=f"📅 {days_str} | ⏰ {', '.join(item.get('times', []))} | 📩 {dest}", font=("Arial", 10), text_color=text, anchor="w").pack(fill="x")
            ctk.CTkButton(row, text="🗑", width=35, fg_color="#c0392b", command=lambda i=idx: self.delete_item(i)).pack(side="right", padx=2)
            ctk.CTkButton(row, text="✏️", width=35, fg_color="#F39C12", command=lambda i=idx: self.load_edit(i)).pack(side="right", padx=2)
            state_btn = "normal" if is_active else "disabled"; color_btn = "#27ae60" if is_active else "#555"
            ctk.CTkButton(row, text="▶", width=40, fg_color=color_btn, state=state_btn, command=lambda i=idx: self.run_single_report(i)).pack(side="right", padx=5)

    def run_single_report(self, index):
        if self.is_running:
            self.log("⚠️ Já existe uma automação rodando. Aguarde.")
            return
        with self.data_lock: item = self.reports[index]
        threading.Thread(target=self.execute_automation, args=([item], False)).start()

    def force_run_all(self):
        if self.is_running:
            self.log("⚠️ Já existe uma automação rodando. Aguarde.")
            return
        with self.data_lock: active = [r for r in self.reports if r.get('active', True)]
        if active:
            threading.Thread(target=self.execute_automation, args=(active, True)).start()

    def load_data(self):
        if os.path.exists(DATA_FILE):
            try: return json.load(open(DATA_FILE, "r", encoding='utf-8'))
            except: return []
        return []

    def save_data_to_disk(self):
        with self.data_lock: json.dump(self.reports, open(DATA_FILE, "w", encoding='utf-8'), indent=4)

    def save_report(self):
        selected_days = [i for i, var in enumerate(self.day_vars) if var.get()]
        if not selected_days: selected_days = [0,1,2,3,4,5,6]
        d = { 
            "title": self.entry_title.get().strip(), "url": self.entry_url.get().strip(), 
            "keyword": self.entry_keyword.get().strip(), "destination": self.entry_dest.get().strip(), 
            "admin": self.entry_admin.get().strip(), "active": True, "days": selected_days,
            "times": [t.strip() for t in self.entry_time.get().strip().split(',') if t.strip()], "last_run": {} 
        }
        with self.data_lock:
            if self.editing_index is not None:
                old = self.reports[self.editing_index]
                d['last_run'] = old.get('last_run', {}); d['active'] = old.get('active', True)
                self.reports[self.editing_index] = d; self.editing_index = None
                self.btn_action.configure(text="Salvar Tarefa", fg_color="#2EA043"); self.btn_cancel.configure(state="disabled")
            else: self.reports.append(d)
        self.save_data_to_disk(); self.clear_inputs(); self.calculate_next_run(); self.refresh_list(self.entry_search.get())

    def load_edit(self, index):
        with self.data_lock: i = self.reports[index]
        self.entry_title.delete(0,"end"); self.entry_title.insert(0, i.get('title',''))
        self.entry_url.delete(0,"end"); self.entry_url.insert(0, i['url'])
        self.entry_keyword.delete(0,"end"); self.entry_keyword.insert(0, i['keyword'])
        self.entry_dest.delete(0,"end"); self.entry_dest.insert(0, i['destination'])
        self.entry_admin.delete(0,"end"); self.entry_admin.insert(0, i.get('admin',''))
        self.entry_time.delete(0,"end"); self.entry_time.insert(0, ",".join(i.get('times',[])))
        saved_days = i.get('days', [0,1,2,3,4,5,6])
        for idx, var in enumerate(self.day_vars): var.set(idx in saved_days)
        self.editing_index = index; self.btn_action.configure(text="Salvar Alteração", fg_color="#27ae60"); self.btn_cancel.configure(state="normal")

    def delete_item(self, i): 
        with self.data_lock: self.reports.pop(i)
        self.save_data_to_disk(); self.calculate_next_run(); self.refresh_list(self.entry_search.get())

    def execute_automation(self, task_list, close_on_finish=True):
        self.is_running = True 
        self.btn_run_now.configure(state="disabled", text="Executando...")
        self.update_status("Trabalhando...", "#f39c12")
        
        self.kill_firefox() 
        
        options = Options()
        options.add_argument("-profile")
        options.add_argument(PROFILE_DIR)
        
        options.set_preference("dom.webnotifications.enabled", False)
        options.set_preference("layout.css.devPixelsPerPx", "1.0") 
        options.set_preference("browser.sessionstore.resume_from_crash", False) 
        options.set_preference("browser.sessionstore.max_tabs_undo", 0)
        options.set_preference("browser.sessionstore.max_windows_undo", 0)
        
        driver = None
        try:
            self.log(f"--- Fila: {len(task_list)} tarefas ---")
            driver = webdriver.Firefox(service=Service(GeckoDriverManager().install()), options=options)
            
            try: driver.maximize_window()
            except: pass

            wait = WebDriverWait(driver, 15)

            self.log("📱 Iniciando WhatsApp...")
            driver.get("https://web.whatsapp.com")
            tab_wa = driver.current_window_handle 
            
            self.log("⏳ Aguardando WhatsApp conectar (limite 15s)...")
            try: 
                # ⚠️ ATUALIZADO: Usando o formato novo da tag <input>
                wa_ready_xpath = '//input[@aria-label="Pesquisar ou começar uma nova conversa"] | //input[@data-tab="3"]'
                wait.until(EC.presence_of_element_located((By.XPATH, wa_ready_xpath)))
                self.log("✅ WhatsApp 100% OK.")
            except: 
                self.log("⚠️ WhatsApp demorou, mas vamos tentar seguir...")

            for i, task in enumerate(task_list):
                print_path = None
                title = task.get('title', 'Relatório')
                current_admin = task.get('admin', '')
                tab_pbi = None
                
                try:
                    self.log(f"📊 [{i+1}/{len(task_list)}] {title}")
                    
                    if not task.get('url') or len(task['url']) < 5:
                        self.log("❌ URL inválida.")
                        continue
                        
                    self.log(f"🌐 Criando nova aba para o relatório...")
                    driver.execute_script("window.open('', '_blank');")
                    time.sleep(1)
                    tab_pbi = driver.window_handles[-1]
                    driver.switch_to.window(tab_pbi) 
                    
                    self.log(f"🔗 Acessando Power BI...")
                    driver.get(task['url'])
                        
                    self.log("⏳ Carregando PBI (Aguardando renderização)...")
                    time.sleep(20) 

                    self.log(f"🔍 Procurando a aba '{task['keyword']}'...")
                    if not self.powerbi_smart_click(driver, task['keyword']):
                        raise Exception(f"Botão '{task['keyword']}' não achado.")
                    
                    time.sleep(10)
                    self.hide_sidebar(driver)
                    
                    pbi_date, pbi_str = self.extract_real_date(driver)
                    is_stale, err_msg = self.check_staleness(pbi_date)
                    
                    if is_stale:
                        self.log("🚨 Dados Antigos! Avisando Admin...")
                        err_path = f"erro_{int(time.time())}.png"; driver.save_screenshot(err_path)
                        
                        driver.close()
                        driver.switch_to.window(tab_wa)
                        time.sleep(1) 
                        tab_pbi = None
                        
                        if current_admin and current_admin.strip():
                            self.log(f"📤 Notificando o Admin: {current_admin}")
                            if not self.send_whatsapp_msg(driver, current_admin, f"⚠️ *DADOS ANTIGOS*\n📉 {title}\n❌ {err_msg}", err_path):
                                self.log("❌ Falha ao enviar a mensagem para o Admin.")
                        else:
                            self.log("⚠️ ATENÇÃO: O campo 'Admin (Erro)' está vazio! Ninguém foi avisado.")
                            
                        time.sleep(5) 
                        if os.path.exists(err_path): os.remove(err_path)
                        continue

                    print_path = f"print_{i}_{int(time.time())}.png"
                    driver.save_screenshot(print_path)
                    
                    self.log("🗑️ Fechando relatório e voltando pro WhatsApp...")
                    driver.close()
                    driver.switch_to.window(tab_wa)
                    time.sleep(1) 
                    tab_pbi = None 
                    
                    caption = f"📊 *{title}*\n📑 Aba: {task['keyword']}\n🕒 Atualizado: {pbi_str}\n_Auto_"
                    
                    for dest in [d.strip() for d in task['destination'].split(',') if d.strip()]:
                        self.log(f"📤 Enviando: {dest}")
                        if not self.send_whatsapp_msg(driver, dest, caption, print_path):
                            self.log(f"❌ Falha no envio para: {dest}")
                        else:
                            self.log("⏳ Upload imagem (4s)...")
                            time.sleep(5) 

                except Exception as e:
                    erro_msg = str(e).lower()
                    
                    if tab_pbi and tab_pbi in driver.window_handles:
                        try:
                            driver.switch_to.window(tab_pbi)
                            driver.close()
                        except: pass
                        driver.switch_to.window(tab_wa)
                        time.sleep(1)
                        
                    if "invalid session id" in erro_msg or "window not found" in erro_msg or "disconnected" in erro_msg:
                        self.log("🚨 FIREFOX FECHOU INESPERADAMENTE! Abortando a fila.")
                        break 
                        
                    self.log(f"⚠️ Erro '{title}': {str(e)[:50]}")
                    try:
                        if current_admin and current_admin.strip():
                            driver.switch_to.window(tab_wa)
                            self.send_whatsapp_msg(driver, current_admin, f"⚠️ *FALHA*\n📉 {title}\n❌ {str(e)[:100]}", None)
                            time.sleep(5)
                    except: pass
                
                finally:
                    if print_path and os.path.exists(print_path):
                        try: os.remove(print_path); self.log("🗑️ Print limpo.")
                        except: pass

            self.log("--- Finalizado ---")
            self.update_status("Pronto", "#2ecc71")

        except Exception as e: 
            self.log(f"Erro Fatal Geral: {e}")
        finally:
            if driver: 
                try: 
                    time.sleep(2)
                    driver.quit()
                except: pass
            self.btn_run_now.configure(state="normal", text="⚡ EXECUTAR TUDO")
            self.is_running = False 
            if close_on_finish: sys.exit()

    def _run_login_browser(self):
        if self.is_running:
            self.log("⚠️ Automação em andamento. Aguarde terminar para fazer login.")
            return
            
        self.kill_firefox()
        
        options = Options()
        options.add_argument("-profile")
        options.add_argument(PROFILE_DIR)
        
        options.set_preference("dom.webnotifications.enabled", False)
        options.set_preference("layout.css.devPixelsPerPx", "1.0") 
        options.set_preference("browser.sessionstore.resume_from_crash", False)
        options.set_preference("browser.sessionstore.max_tabs_undo", 0)
        options.set_preference("browser.sessionstore.max_windows_undo", 0)
        
        try:
            driver = webdriver.Firefox(service=Service(GeckoDriverManager().install()), options=options)
            try: driver.maximize_window()
            except: pass
            
            driver.get("https://web.whatsapp.com")
            driver.execute_script("window.open('https://app.powerbi.com/', '_blank');")
            while True:
                try: _ = driver.window_handles; time.sleep(1)
                except: break
        except: pass

    def powerbi_smart_click(self, driver, keyword):
        if re.match(r'^\d+,\d+$', keyword):
            try:
                x, y = map(int, keyword.split(','))
                ActionChains(driver).move_by_offset(x, y).click().perform(); ActionChains(driver).move_by_offset(-x, -y).perform(); return True
            except: pass
        
        xpaths = [
            f"//*[@title='{keyword}']", f"//*[@aria-label='{keyword}']",
            f"//*[contains(normalize-space(text()), '{keyword}')]", 
            f"//*[local-name()='text' and contains(., '{keyword}')]",
            f"//div[contains(text(), '{keyword}')]", f"//span[contains(text(), '{keyword}')]"
        ]
        
        for tentativa in range(4):
            for xp in xpaths:
                try:
                    elements = driver.find_elements(By.XPATH, xp)
                    for e in elements:
                        if e.is_displayed():
                            driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", e); time.sleep(1)
                            try: ActionChains(driver).move_to_element(e).click().perform(); return True
                            except: pass
                            try: driver.execute_script("arguments[0].click();", e); return True
                            except: pass
                except: continue
            
            if tentativa < 3:
                self.log(f"🔄 Aba não encontrada na tentativa {tentativa+1}. Aguardando mais 5s...")
                time.sleep(5)
            
        return False

    def send_whatsapp_msg(self, driver, contact, text, image_path=None):
        if not contact: return False
        try:
            # ⚠️ ATUALIZADO: Várias opções da nova tag <input> da barra de pesquisa
            search_xpaths = [
                '//input[@aria-label="Pesquisar ou começar uma nova conversa"]',
                '//input[@data-tab="3"]',
                '//input[@placeholder="Pesquisar ou começar uma nova conversa"]',
                '//div[@contenteditable="true"][@data-tab="3"]'
            ]
            
            search = None
            for xp in search_xpaths:
                try:
                    search = driver.find_element(By.XPATH, xp)
                    if search: break
                except: continue
                
            if not search:
                return False

            search.click()
            time.sleep(0.5)
            # Limpa o texto caso tenha algo escrito da busca anterior
            search.send_keys(Keys.CONTROL + "a")
            search.send_keys(Keys.BACKSPACE)
            time.sleep(0.5)
            search.send_keys(contact)
            time.sleep(2)
            search.send_keys(Keys.ENTER)
            time.sleep(1.5) # Pausa pra garantir que abriu o contato
            
            if image_path and self.copy_image_to_clipboard(image_path):
                driver.switch_to.active_element.send_keys(Keys.CONTROL, 'v'); time.sleep(2)
                if text: self.copy_text_to_clipboard(text); driver.switch_to.active_element.send_keys(Keys.CONTROL, 'v'); time.sleep(1)
                driver.switch_to.active_element.send_keys(Keys.ENTER)
                return True
            
            elif text:
                self.copy_text_to_clipboard(text); driver.switch_to.active_element.send_keys(Keys.CONTROL, 'v'); time.sleep(1)
                driver.switch_to.active_element.send_keys(Keys.ENTER); time.sleep(1); return True
            return False
        except Exception as e: 
            return False

    def hide_sidebar(self, driver):
        try:
            b = driver.find_element(By.XPATH, "//button[@aria-label='Modo de foco']")
            if b.is_displayed(): driver.execute_script("arguments[0].click();", b); time.sleep(2); return
        except: pass
        try:
            b = driver.find_element(By.XPATH, "//button[@title='Modo de foco']")
            if b.is_displayed(): driver.execute_script("arguments[0].click();", b); time.sleep(2)
        except: pass

    def kill_firefox(self): 
        try:
            subprocess.call("taskkill /F /IM geckodriver.exe /T", shell=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
            subprocess.call("taskkill /F /IM firefox.exe /T", shell=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
            time.sleep(2)
        except: pass
    
    def clear_clipboard(self): 
        try: win32clipboard.OpenClipboard(); win32clipboard.EmptyClipboard(); win32clipboard.CloseClipboard(); time.sleep(0.2)
        except: pass
        
    def copy_image_to_clipboard(self, file_path):
        self.clear_clipboard()
        try:
            image = Image.open(file_path); output = BytesIO(); image.convert("RGB").save(output, "BMP"); data = output.getvalue()[14:]; output.close()
            win32clipboard.OpenClipboard(); win32clipboard.EmptyClipboard(); win32clipboard.SetClipboardData(win32clipboard.CF_DIB, data); win32clipboard.CloseClipboard(); return True
        except: return False
        
    def copy_text_to_clipboard(self, text):
        self.clear_clipboard()
        try: win32clipboard.OpenClipboard(); win32clipboard.EmptyClipboard(); win32clipboard.SetClipboardData(win32clipboard.CF_UNICODETEXT, text); win32clipboard.CloseClipboard(); return True
        except: return False
        
    def extract_real_date(self, driver):
        try:
            body = driver.find_element(By.TAG_NAME, "body").text
            match = re.search(r"(\d{2}/\d{2}/\d{4})\s*(\d{2}:\d{2}:\d{2})?", body)
            if match:
                dt_str = match.group(0).strip()
                if ":" in dt_str: return datetime.strptime(dt_str, "%d/%m/%Y %H:%M:%S"), dt_str
                else: return datetime.strptime(dt_str, "%d/%m/%Y"), dt_str
        except: pass
        return None, None
        
    def check_staleness(self, dt):
        if not dt: return True, "DATA INVÁLIDA"
        if (datetime.now() - dt).total_seconds() / 3600 > 1: return True, "DADOS >1H ATRASADOS"
        return False, ""
        
    def scheduler_loop(self):
        self.scheduler_running = True
        while self.scheduler_running:
            self.calculate_next_run()
            now = datetime.now().strftime("%H:%M"); today = datetime.now().strftime("%Y-%m-%d"); weekday = datetime.now().weekday()
            tasks = []
            
            if not self.is_running:
                with self.data_lock: reports = list(self.reports)
                for item in reports:
                    if not item.get('active', True): continue
                    if weekday not in item.get('days', [0,1,2,3,4,5,6]): continue
                    for t in item.get('times', []):
                        if t == now and item['last_run'].get(t) != today:
                            tasks.append(item); item['last_run'][t] = today
                if tasks:
                    self.save_data_to_disk()
                    unique = []; [unique.append(x) for x in tasks if x not in unique]
                    threading.Thread(target=self.execute_automation, args=(unique, True)).start()
            
            time.sleep(30)
            
    def open_login_mode(self): 
        if self.is_running:
            self.log("⚠️ Automação em andamento. Aguarde terminar para fazer login.")
            return
        threading.Thread(target=self._run_login_browser).start()

if __name__ == "__main__":
    app = App()
    app.mainloop()