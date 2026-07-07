import os
import sys
import json
import threading
import time
import re
import shutil
import pandas as pd
from openpyxl import load_workbook
import tkinter as tk
from tkinter import filedialog, messagebox
import ttkbootstrap as tb
from ttkbootstrap.constants import *
from ttkbootstrap.dialogs import Querybox
from playwright.sync_api import sync_playwright
from PIL import Image, ImageTk

# --- A TRAVA DE PORTABILIDADE (Deixa o .exe rodar em qualquer PC sem dar pau no firewall) ---
os.environ["PLAYWRIGHT_BROWSERS_PATH"] = "0"

# --- FUNÇÃO MÁGICA PARA A LOGO NO .EXE ---
def resource_path(relative_path):
    try:
        base_path = sys._MEIPASS
    except Exception:
        base_path = os.path.abspath(".")
    return os.path.join(base_path, relative_path)

# --- CONFIGURAÇÕES DE DIRETÓRIO DINÂMICAS ---
if getattr(sys, 'frozen', False):
    PASTA_BASE = os.path.dirname(sys.executable)
else:
    PASTA_BASE = os.path.dirname(os.path.abspath(__file__))

CAMINHO_PERFIL_CHROME = os.path.join(PASTA_BASE, "perfil_chrome_admissao")
ARQUIVO_CONFIG = os.path.join(PASTA_BASE, "config_teams_admissao.json")

# Cria a pasta 'comunicados_admissao' para organizar os TXTs
PASTA_COMUNICADOS = os.path.join(PASTA_BASE, "comunicados_admissao")
os.makedirs(PASTA_COMUNICADOS, exist_ok=True)

# --- TODOS OS ARQUIVOS DE TEMPLATE ---
ARQUIVOS_TEMPLATES = {
    "posicao_ocupada": os.path.join(PASTA_COMUNICADOS, "teams_template_posicao.txt"),
    "admissao_estagnada": os.path.join(PASTA_COMUNICADOS, "teams_template_estagnada.txt"),
    "assinatura_contrato": os.path.join(PASTA_COMUNICADOS, "teams_template_contrato.txt"),
    "entrega_cracha": os.path.join(PASTA_COMUNICADOS, "teams_template_cracha.txt"),
    "personalizada": os.path.join(PASTA_COMUNICADOS, "teams_template_personalizada.txt")
}

TEXTOS_PADROES = {
    "posicao_ocupada": """Olá {primeiro_nome}, tudo bem?

Gostaria de informar que não seguiremos com a admissão do candidato *{nome}*, pois a posição informada *{posicao}* está atualmente ocupada por outro colaborador.

*Para que possamos dar continuidade ao processo, será necessário que nos informe uma posição livre dentro do seu organograma. Você pode nos informar por esse chat uma nova posição LIVRE.*

Ressaltamos que este comunicado será reenviado periodicamente até que a situação seja regularizada e a posição correta seja informada, a fim de garantir o acompanhamento e a resolução do caso.

Aproveitamos para reforçar que, nos próximos casos, a RP deve ser aberta somente após a efetiva liberação da posição, garantindo maior assertividade e agilidade no processo admissional. A não observância desse fluxo gera impactos diretos ao candidato, pode causar atrasos significativos na admissão e compromete o andamento adequado do processo como um todo.

Aguardo!

Atenciosamente;
*Gente & Gestão - Admissão*
gg.admissao@casasbahia.com.br""",

    "admissao_estagnada": """Prezado Gestor, boa tarde!

A admissão do colaborador *{nome}* está parada onde a ultima atualização foi em Março. Estamos aguardamos o retorno dele para envio e/ou correção dos documentos obrigatórios.

Seguimos enfrentando instabilidade com nosso WhatsApp e, por isso, preciso do apoio de vocês para nos ajudarem a acioná‑lo, para que possamos avançar com o processo o quanto antes.

Caso ele(a) tenha desistido, peço que retorne esse e-mail com o número do chamado.

Conto com sua colaboração para agilizar esse processo.

Atenciosamente;
*Gente & Gestão - Admissão*
gg.admissao@casasbahia.com.br""",

    "assinatura_contrato": """Prezado(a) Gestor(a),

A admissão do(a) candidato(a) *{nome}* já foi concluída, porém o início das atividades está condicionado à assinatura do contrato.

Reforço que, conforme procedimento, não é permitido o início sem o contrato devidamente assinado. Diante disso, solicitamos apoio para que a assinatura seja realizada o quanto antes.

Caso haja qualquer impedimento, peço a gentileza de nos sinalizar.

Atenciosamente;
*Gente & Gestão - Admissão*
gg.admissao@casasbahia.com.br""",

    "entrega_cracha": """Olá {primeiro_nome}, tudo bem?
    
Informo que seu *crachá* chegou e está disponível para retirada no HUB SCS.

📍 *Local de retirada:*
*Hub SCS - 2º Andar - Mesa 632 (Retirar com o time de Gente & Gestão - Admissão, procurar por Vivian)*

🕒 *Horário de atendimento:*
10h às 17h

⚠️ *IMPORTANTE:* Caso você fique somente no HUB BERRINI, favor nos sinalizar por aqui.

Atenciosamente;
*Gente & Gestão - Admissão*
gg.admissao@casasbahia.com.br""",

    "personalizada": """Olá {primeiro_nome}, tudo bem?

[Apague este texto e digite o seu comunicado aqui. Você pode usar a tag {primeiro_nome}, {nome}, {posicao} e {filial} quantas vezes quiser no texto para o robô preencher automaticamente.]

Atenciosamente; 
*Gente & Gestão - Admissão*
gg.admissao@casasbahia.com.br"""
}

# --- FUNÇÕES DE MANIPULAÇÃO DE DADOS LOCAIS E BLINDAGEM ---
def carregar_usuario_salvo():
    if os.path.exists(ARQUIVO_CONFIG):
        try:
            with open(ARQUIVO_CONFIG, "r", encoding="utf-8") as f:
                return json.load(f).get("usuario", "Desconectado")
        except Exception: return "Desconectado"
    return "Desconectado"

def salvar_usuario(nome):
    with open(ARQUIVO_CONFIG, "w", encoding="utf-8") as f:
        json.dump({"usuario": nome}, f)

def carregar_template(tipo):
    caminho = ARQUIVOS_TEMPLATES[tipo]
    if os.path.exists(caminho):
        try:
            with open(caminho, "r", encoding="utf-8") as f: return f.read()
        except Exception: return TEXTOS_PADROES[tipo]
    else:
        with open(caminho, "w", encoding="utf-8") as f: f.write(TEXTOS_PADROES[tipo])
        return TEXTOS_PADROES[tipo]

def salvar_template(tipo, texto):
    with open(ARQUIVOS_TEMPLATES[tipo], "w", encoding="utf-8") as f: f.write(texto)

def limpar_trava_navegador(caminho_perfil):
    lock_file = os.path.join(caminho_perfil, "SingletonLock")
    if os.path.exists(lock_file):
        try: os.remove(lock_file)
        except Exception: pass

def limpar_cache_teams(caminho_perfil):
    """Limpa o cache e estado de sessão do Teams dentro do perfil Chrome."""
    pastas_cache = [
        os.path.join(caminho_perfil, "Default", "Cache"),
        os.path.join(caminho_perfil, "Default", "Code Cache"),
        os.path.join(caminho_perfil, "Default", "GPUCache"),
        os.path.join(caminho_perfil, "Default", "Service Worker", "CacheStorage"),
        os.path.join(caminho_perfil, "Default", "Service Worker", "ScriptCache"),
        os.path.join(caminho_perfil, "Default", "IndexedDB"),
    ]
    for pasta in pastas_cache:
        if os.path.exists(pasta):
            try: shutil.rmtree(pasta, ignore_errors=True)
            except Exception: pass

def aguardar_teams_pronto(page, timeout=90000):
    """Espera inteligente para garantir que a barra de pesquisa esteja interativa."""
    page.wait_for_load_state("domcontentloaded")
    barra = page.locator('[data-tid="AUTOSUGGEST_INPUT"]').first
    barra.wait_for(state="visible", timeout=timeout)

    try:
        page.get_by_text(re.compile(r"(quase\s+l[áa]|aguarde\s+um\s+momento|estamos\s+iniciando|almost\s+there|just\s+a\s+moment)", re.I)).first.wait_for(
            state="hidden", timeout=20000
        )
    except Exception:
        pass

    page.wait_for_function(
        """() => {
            const el = document.querySelector('[data-tid="AUTOSUGGEST_INPUT"]');
            if (!el) return false;
            const style = window.getComputedStyle(el);
            if (style && style.pointerEvents === 'none') return false;
            if (el.disabled || el.getAttribute('aria-disabled') === 'true') return false;
            if (el.getAttribute('readonly') !== null) return false;
            return el.offsetParent !== null;
        }""",
        timeout=timeout
    )

    for _ in range(6):
        try: barra.click(timeout=5000, force=True)
        except Exception: pass
        try: barra.focus(timeout=5000)
        except Exception: pass
        try:
            focou = page.evaluate(
                """() => {
                    const el = document.querySelector('[data-tid="AUTOSUGGEST_INPUT"]');
                    return !!el && document.activeElement === el;
                }"""
            )
            if focou:
                page.wait_for_timeout(400)
                return True
        except Exception: pass
        page.wait_for_timeout(900)
    return False

def robo_login(app_gui, nome_usuario):
    app_gui.atualizar_status("🌐 Abrindo Microsoft Teams para login...", INFO)
    app_gui.btn_login.config(state="disabled")
    limpar_trava_navegador(CAMINHO_PERFIL_CHROME)
    limpar_cache_teams(CAMINHO_PERFIL_CHROME) # Aplicado do projeto crachás
    try:
        with sync_playwright() as p:
            context = p.chromium.launch_persistent_context(user_data_dir=CAMINHO_PERFIL_CHROME, channel="chrome", headless=False, args=["--start-maximized"])
            page = context.pages[0] if context.pages else context.new_page()
            page.goto("https://teams.microsoft.com/v2/")
            app_gui.atualizar_status("⏳ Faça o login no Chrome. Feche a janela quando o Teams carregar.", WARNING)
            try: page.wait_for_event("close", timeout=0) 
            except: pass
            context.close()
            salvar_usuario(nome_usuario)
            app_gui.var_usuario.set(f"👤 Logado como: {nome_usuario}")
            app_gui.atualizar_status("✅ Sessão salva com sucesso!", SUCCESS)
            app_gui.btn_login.config(state="normal")
    except Exception:
        app_gui.atualizar_status("Login cancelado ou navegador fechado.", INFO)
        app_gui.btn_login.config(state="normal")

# --- LÓGICA DO ROBÔ DE DISPAROS NO TEAMS (BLINDADO) ---
def robo_disparos(app_gui, caminho_arquivo, template_texto_puro):
    app_gui.atualizar_status("Iniciando Robô do Teams...", INFO)
    app_gui.btn_iniciar.config(state="disabled")
    
    try:
        wb = load_workbook(caminho_arquivo)
        sh_dados = wb.active 
        
        df_raw = pd.read_excel(caminho_arquivo, header=None)
        
        header_idx = -1
        for i, row_data in df_raw.iterrows():
            linha_textos = [str(x).strip().lower() for x in row_data.tolist()]
            if 'status' in linha_textos and 'enviar' in linha_textos:
                header_idx = i
                break
                
        if header_idx == -1:
            app_gui.atualizar_status("Erro: Colunas 'Status' e 'Enviar' não encontradas.", DANGER)
            app_gui.btn_iniciar.config(state="normal")
            return

        df_completo = df_raw.iloc[header_idx+1:].copy()
        df_completo.columns = df_raw.iloc[header_idx].astype(str).str.strip()

        def checar_envio(valor):
            if pd.isna(valor): return False
            v = str(valor).strip().upper()
            return v in ['X', 'V', '1', 'SIM', 'S', 'TRUE', 'VERDADEIRO'] 

        df_completo['Vai_Enviar'] = df_completo['Enviar'].apply(checar_envio)
        df_pendentes = df_completo[(df_completo['Status'] != 'Enviado') & (df_completo['Vai_Enviar'] == True)]
        
        if df_pendentes.empty:
            app_gui.atualizar_status("Nenhuma mensagem pendente na planilha!", WARNING)
            app_gui.btn_iniciar.config(state="normal")
            return
            
        linha_cabecalho_excel = header_idx + 1 
        coluna_status = None
        for c in range(1, 30): 
            if str(sh_dados.cell(row=linha_cabecalho_excel, column=c).value).strip().lower() == "status": 
                coluna_status = c
                break

        if not coluna_status:
            app_gui.atualizar_status("Erro de Escrita: Coluna Status invisível.", DANGER)
            app_gui.btn_iniciar.config(state="normal")
            return

        limpar_trava_navegador(CAMINHO_PERFIL_CHROME)
        limpar_cache_teams(CAMINHO_PERFIL_CHROME) # Aplicado do projeto crachás

        with sync_playwright() as p:
            context = p.chromium.launch_persistent_context(
                user_data_dir=CAMINHO_PERFIL_CHROME, channel="chrome", headless=False,
                args=["--start-maximized", "--disable-popup-blocking"],
                permissions=["clipboard-read", "clipboard-write"], viewport=None
            )
            page = context.pages[0] if context.pages else context.new_page()
            app_gui.atualizar_status("Carregando o Teams principal...", INFO)
            page.goto("https://teams.microsoft.com/v2/")
            
            # Utiliza a espera blindada importada
            try:
                aguardar_teams_pronto(page)
            except:
                page.reload()
                aguardar_teams_pronto(page)
            
            total = len(df_pendentes)
            enviados = 0
            lista_falhas = []
            
            for index, row in df_pendentes.iterrows():
                email_destino = str(row.get('Email', '')).strip()
                if not email_destino or email_destino.lower() == 'nan':
                    continue 
                    
                nome_cru = str(row.get('Nome', 'Colaborador')).strip()
                posicao = str(row.get('Posição', 'N/D')).strip() 
                filial = str(row.get('Filial', 'N/D')).strip() 
                
                nome_completo = nome_cru.title() if nome_cru and nome_cru.lower() != 'nan' else "Colaborador"
                primeiro_nome = nome_completo.split()[0]
                prefixo_email = email_destino.split('@')[0]
                
                texto_preparado = template_texto_puro.replace("{nome}", nome_completo)
                texto_preparado = texto_preparado.replace("{primeiro_nome}", primeiro_nome)
                texto_preparado = texto_preparado.replace("{posicao}", posicao)
                texto_preparado = texto_preparado.replace("{filial}", filial)
                
                html_final = texto_preparado.replace('\n', '<br>')
                html_final = re.sub(r'\*(.*?)\*', r'<b>\1</b>', html_final)
                
                app_gui.atualizar_status(f"🚀 Enviando para: {primeiro_nome}... ({enviados+1}/{total})", PRIMARY)
                linha_excel = index + 1

                try:
                    page.bring_to_front()
                    if not aguardar_teams_pronto(page, timeout=30000):
                        time.sleep(2.0)
                    
                    barra_pesquisa = page.locator('[data-tid="AUTOSUGGEST_INPUT"]')
                    barra_pesquisa.wait_for(state="visible", timeout=15000) 
                    
                    # Limpeza robusta
                    barra_pesquisa.click(force=True)
                    barra_pesquisa.focus()
                    barra_pesquisa.press("Control+a")
                    barra_pesquisa.press("Backspace")
                    time.sleep(0.4) 
                    barra_pesquisa.press("Control+a")
                    barra_pesquisa.press("Backspace")
                    time.sleep(0.2)
                    
                    achou_pessoa = False

                    # Busca E-mail
                    barra_pesquisa.type(email_destino, delay=60)
                    try: page.locator('div[role="option"]').first.wait_for(state="visible", timeout=6000)
                    except: pass
                    
                    try:
                        opcao_correta = page.locator('div[role="option"]').filter(has_text=re.compile(re.escape(nome_completo), re.IGNORECASE)).first
                        opcao_correta.wait_for(state="visible", timeout=4000); opcao_correta.click()
                        time.sleep(1.0); achou_pessoa = True
                    except:
                        try:
                            opcao_correta = page.locator('div[role="option"]').filter(has_text=re.compile(re.escape(prefixo_email), re.IGNORECASE)).first
                            opcao_correta.wait_for(state="visible", timeout=4000); opcao_correta.click()
                            time.sleep(1.0); achou_pessoa = True
                        except: pass
                            
                    # Busca Nome (se falhar E-mail)
                    if not achou_pessoa:
                        barra_pesquisa.click(force=True); barra_pesquisa.press("Control+a"); barra_pesquisa.press("Backspace")
                        barra_pesquisa.type(str(nome_completo), delay=60)
                        try: page.locator('div[role="option"]').first.wait_for(state="visible", timeout=7000)
                        except: pass
                        
                        try:
                            opcao_correta = page.locator('div[role="option"]').filter(has_text=re.compile(re.escape(nome_completo), re.IGNORECASE)).first
                            opcao_correta.wait_for(state="visible", timeout=4000); opcao_correta.click()
                            achou_pessoa = True
                        except:
                            try:
                                opcao_correta = page.locator('div[role="option"]').filter(has_text=re.compile(re.escape(primeiro_nome), re.IGNORECASE)).first
                                opcao_correta.wait_for(state="visible", timeout=4000); opcao_correta.click()
                                time.sleep(1.0); achou_pessoa = True
                            except: pass

                    if not achou_pessoa: raise Exception(f"Pessoa '{nome_completo}' não encontrada.")

                    # --- VERIFICAÇÃO CRÍTICA DE MUDANÇA DE CHAT ---
                    try:
                        page.wait_for_url(re.compile(r'chat|conversation|thread'), timeout=8000)
                    except:
                        time.sleep(2.5)

                    caixa_texto = page.locator('[data-tid="ckeditor"]')
                    caixa_texto.wait_for(state="visible", timeout=15000) 
                    time.sleep(0.5)
                    caixa_texto.click(force=True); caixa_texto.press("Control+a"); caixa_texto.press("Backspace")
                    
                    # Injeção de Blobs HTML pura
                    page.evaluate("""async (htmlContent) => {
                        const bH = new Blob([htmlContent], { type: 'text/html' });
                        const bT = new Blob([htmlContent], { type: 'text/plain' });
                        const cI = new ClipboardItem({'text/html': bH, 'text/plain': bT});
                        await navigator.clipboard.write([cI]);
                    }""", html_final)
                    
                    time.sleep(0.8) 
                    caixa_texto.focus() 
                    page.keyboard.press("Control+v")
                    time.sleep(1.5) 
                    
                    # Tratamento do Botão de Enviar + Fallback
                    try:
                        btn_enviar = page.locator('[data-tid="send-message-button"], button[aria-label="Enviar"], button[aria-label="Send"]').first
                        btn_enviar.wait_for(state="visible", timeout=10000)
                        btn_enviar.wait_for(state="attached", timeout=10000)
                        btn_enviar.click(force=True)
                    except:
                        caixa_texto.focus()
                        page.keyboard.press("Enter")
                    time.sleep(1.5) 
                            
                    sh_dados.cell(row=linha_excel, column=coluna_status).value = "Enviado"
                    wb.save(caminho_arquivo) 
                    enviados += 1
                    
                except Exception as e:
                    print(f"Falha ao enviar para {nome_completo}: {e}")
                    sh_dados.cell(row=linha_excel, column=coluna_status).value = "Não Encontrado"
                    wb.save(caminho_arquivo)
                    lista_falhas.append(str(nome_completo))
                    
                    try:
                        barra_pesquisa.click(force=True)
                        barra_pesquisa.press("Control+a")
                        barra_pesquisa.press("Backspace")
                    except: pass
                    
                    page.keyboard.press("Escape")
                    page.locator("body").click(force=True)
                    time.sleep(1.5)

            context.close()
            app_gui.btn_iniciar.config(state="normal")
            
            if lista_falhas:
                app_gui.atualizar_status(f"⚠️ Concluído com {len(lista_falhas)} falha(s).", WARNING)
                nomes_falha = "\n".join(lista_falhas)
                messagebox.showwarning("Atenção - Relatório de Disparos", f"Processo finalizado!\n\n✅ Sucesso: {enviados}\n❌ Falhas: {len(lista_falhas)}\n\nAs seguintes pessoas não foram encontradas no Teams:\n\n{nomes_falha}\n\nO status na planilha foi alterado para 'Não Encontrado'.")
            else:
                app_gui.atualizar_status(f"🎉 Concluído com sucesso!", SUCCESS)
                messagebox.showinfo("Sucesso Total", "Todos os disparos foram concluídos com sucesso!")

    except Exception as e:
        print(f"Erro Fatal: {e}")
        app_gui.atualizar_status(f"Erro Crítico: {str(e)[:50]}...", DANGER)
        app_gui.btn_iniciar.config(state="normal")

class AppTeams(tb.Window):
    def __init__(self):
        super().__init__(themename="yeti") 
        self.title("Robô Envio Teams - Admissão") 
        self.geometry("1200x850") 
        self.resizable(False, False)
        
        caminho_icone = resource_path("logo.png")
        if os.path.exists(caminho_icone):
            try:
                img_icon = Image.open(caminho_icone)
                icone = ImageTk.PhotoImage(img_icon)
                self.iconphoto(False, icone)
            except Exception:
                pass 
        
        self.interface_pronta = False
        self.caminho_planilha = ""
        
        usuario_salvo = carregar_usuario_salvo()
        texto_usuario = f"👤 Logado como: {usuario_salvo}" if usuario_salvo != "Desconectado" else "🔴 Desconectado"
        self.var_usuario = tb.StringVar(value=texto_usuario)
        self.var_status = tb.StringVar(value="Pronto para iniciar.")
        
        self.var_categoria = tb.StringVar(value="Processos Admissionais")
        self.var_tipo_msg = tb.StringVar(value="posicao_ocupada")
        self.tipo_ativo = self.var_tipo_msg.get()
        
        self.construir_interface()
        self.interface_pronta = True

    def construir_interface(self):
        frame_main = tb.Frame(self, padding=20)
        frame_main.pack(fill=BOTH, expand=True)
        
        frame_header = tb.Frame(frame_main)
        frame_header.pack(fill=X, pady=(0, 15))
        
        frame_titles = tb.Frame(frame_header)
        frame_titles.pack(side=LEFT)
        
        lbl_titulo = tb.Label(frame_titles, text="Automação Microsoft Teams", font=("Segoe UI", 20, "bold"), bootstyle=PRIMARY)
        lbl_titulo.pack(anchor=W)
        lbl_subtitulo = tb.Label(frame_titles, text="Módulo de Disparos - Gente & Gestão (Admissão)", font=("Segoe UI", 10), foreground="gray")
        lbl_subtitulo.pack(anchor=W)
        
        btn_ajuda = tb.Button(frame_header, text="Como utilizar❓", bootstyle="primary", command=self.mostrar_ajuda)
        btn_ajuda.pack(side=RIGHT, anchor=N)
        
        frame_rodape = tb.Frame(frame_main)
        frame_rodape.pack(fill=X, side=BOTTOM)
        self.lbl_status = tb.Label(frame_rodape, textvariable=self.var_status, font=("Segoe UI", 10, "bold"), bootstyle=SECONDARY)
        self.lbl_status.pack(side=LEFT)

        self.btn_iniciar = tb.Button(frame_main, text="▶ INICIAR DISPAROS NO TEAMS", bootstyle="success", padding=10, command=self.iniciar_disparos)
        self.btn_iniciar.pack(fill=X, side=BOTTOM, pady=(15, 15))

        frame_content = tb.Frame(frame_main)
        frame_content.pack(fill=BOTH, expand=True)

        frame_left = tb.Frame(frame_content)
        frame_left.pack(side=LEFT, fill=Y, expand=False, padx=(0, 15))

        frame_login = tb.LabelFrame(frame_left, text=" 1. Conta e Autenticação ")
        frame_login.pack(fill=X, pady=(0, 15), ipadx=5, ipady=5)
        lbl_logado = tb.Label(frame_login, textvariable=self.var_usuario, font=("Segoe UI", 11, "bold"))
        lbl_logado.pack(anchor=W, padx=15, pady=(10, 5))
        self.btn_login = tb.Button(frame_login, text="🔌 Conectar Nova Conta", bootstyle="primary", command=self.iniciar_processo_login)
        self.btn_login.pack(anchor=W, padx=15, pady=(0, 10))

        frame_arquivo = tb.LabelFrame(frame_left, text=" 2. Base de Disparos ")
        frame_arquivo.pack(fill=X, pady=(0, 15), ipadx=5, ipady=5)
        
        frame_botoes_arquivo = tb.Frame(frame_arquivo)
        frame_botoes_arquivo.pack(anchor=W, fill=X, padx=15, pady=(10, 5))
        
        self.btn_procurar = tb.Button(frame_botoes_arquivo, text="📂 Escolher Planilha", bootstyle="primary", command=self.selecionar_arquivo)
        self.btn_procurar.pack(side=LEFT, padx=(0, 10))
        
        self.btn_limpar = tb.Button(frame_botoes_arquivo, text="🧹 Limpar Status", bootstyle="warning", command=self.limpar_status_planilha)
        self.btn_limpar.pack(side=LEFT)
        
        self.lbl_caminho = tb.Label(frame_arquivo, text="Nenhuma planilha (.xlsx) selecionada", font=("Segoe UI", 9, "italic"), foreground="black", wraplength=280)
        self.lbl_caminho.pack(anchor=W, fill=X, expand=True, padx=15, pady=(0, 10))

        frame_tipo = tb.LabelFrame(frame_left, text=" 3. Tipo de Comunicação ")
        frame_tipo.pack(fill=X, pady=(0, 0), ipadx=5, ipady=5)
        
        categorias = ["Processos Admissionais", "Integração e Acessos"]
        self.combo_categoria = tb.Combobox(frame_tipo, textvariable=self.var_categoria, values=categorias, state="readonly", font=("Segoe UI", 10))
        self.combo_categoria.pack(fill=X, padx=15, pady=(5, 10))
        self.combo_categoria.bind("<<ComboboxSelected>>", self.atualizar_lista_comunicados)

        self.frame_radios = tb.Frame(frame_tipo)
        self.frame_radios.pack(fill=X)

        frame_right = tb.Frame(frame_content)
        frame_right.pack(side=LEFT, fill=BOTH, expand=True)

        frame_msg = tb.LabelFrame(frame_right, text=" 4. Pré-visualização e Edição (Texto Simples) ")
        frame_msg.pack(fill=BOTH, expand=True, ipadx=5, ipady=5)
        
        lbl_dica = tb.Label(frame_msg, text="💡 DICA: Use as tags {primeiro_nome}, {nome}, {posicao} e {filial}. Negrito usa *asterisco*.", font=("Segoe UI", 9, "bold"), bootstyle=PRIMARY)
        lbl_dica.pack(anchor=W, padx=15, pady=(5,0))
        
        scroll_txt = tb.Scrollbar(frame_msg)
        scroll_txt.pack(side=RIGHT, fill=Y, pady=5, padx=(0,10))
        self.txt_mensagem = tb.Text(frame_msg, font=("Segoe UI", 10), wrap="word", yscrollcommand=scroll_txt.set)
        self.txt_mensagem.pack(side=LEFT, fill=BOTH, expand=True, padx=(15,0), pady=5)
        scroll_txt.config(command=self.txt_mensagem.yview)
        
        self.atualizar_lista_comunicados()

    def atualizar_lista_comunicados(self, event=None):
        for widget in self.frame_radios.winfo_children():
            widget.destroy()

        categoria = self.var_categoria.get()

        if categoria == "Processos Admissionais":
            tb.Radiobutton(self.frame_radios, text="Aviso de Posição Ocupada", variable=self.var_tipo_msg, value="posicao_ocupada", command=self.trocar_aba).pack(anchor=W, padx=15, pady=2)
            # --- NOVAS OPÇÕES DE MENSAGENS INSERIDAS AQUI ---
            tb.Radiobutton(self.frame_radios, text="Admissão Estagnada", variable=self.var_tipo_msg, value="admissao_estagnada", command=self.trocar_aba).pack(anchor=W, padx=15, pady=2)
            tb.Radiobutton(self.frame_radios, text="Assinatura de Contrato", variable=self.var_tipo_msg, value="assinatura_contrato", command=self.trocar_aba).pack(anchor=W, padx=15, pady=2)
            
            if self.var_tipo_msg.get() not in ["posicao_ocupada", "admissao_estagnada", "assinatura_contrato", "personalizada"]:
                self.var_tipo_msg.set("posicao_ocupada")

        elif categoria == "Integração e Acessos":
            tb.Radiobutton(self.frame_radios, text="Aviso Retirada de Crachá", variable=self.var_tipo_msg, value="entrega_cracha", command=self.trocar_aba).pack(anchor=W, padx=15, pady=2)
            
            if self.var_tipo_msg.get() not in ["entrega_cracha", "personalizada"]:
                self.var_tipo_msg.set("entrega_cracha")

        tb.Separator(self.frame_radios).pack(fill=X, padx=15, pady=5)
        tb.Radiobutton(self.frame_radios, text="Mensagem Personalizada (Livre)", variable=self.var_tipo_msg, value="personalizada", command=self.trocar_aba).pack(anchor=W, padx=15, pady=(2, 5))

        self.trocar_aba()

    def mostrar_ajuda(self):
        texto_ajuda = (
            "PASSO A PASSO DE USO:\n\n"
            "1. AUTENTICAÇÃO:\n"
            "Clique em 'Conectar Nova Conta'. Faça o login normalmente no navegador e feche a janela assim que o Teams carregar.\n\n"
            "2. PLANILHA DE DADOS:\n"
            "Clique em 'Escolher Planilha' e selecione a sua base. A planilha precisa ter a coluna 'Enviar' marcada com 'x'. (O robô lê a sua planilha de forma inteligente procurando pelo cabeçalho!).\n\n"
            "3. MENSAGEM:\n"
            "Escolha o Módulo na caixa de seleção e depois marque o tipo de disparo. Você pode editar o texto na tela preta. Se usar a opção 'Mensagem Personalizada', você pode escrever o que quiser e usar as tags indicadas na dica para o robô preencher sozinho.\n\n"
            "4. EXECUTAR:\n"
            "Clique em 'Iniciar Disparos' e deixe o mouse parado."
        )
        messagebox.showinfo("Guia Rápido - Robô do Teams (Admissão)", texto_ajuda)

    def trocar_aba(self):
        if getattr(self, 'interface_pronta', False):
            texto_atual = self.txt_mensagem.get("1.0", tk.END).strip()
            salvar_template(self.tipo_ativo, texto_atual)
            
        novo_tipo = self.var_tipo_msg.get()
        self.tipo_ativo = novo_tipo
        self.txt_mensagem.delete("1.0", tk.END)
        self.txt_mensagem.insert("1.0", carregar_template(novo_tipo))

    def atualizar_status(self, texto, estilo=INFO):
        self.var_status.set(texto)
        self.lbl_status.config(bootstyle=estilo)
        self.update_idletasks()

    def selecionar_arquivo(self):
        arquivo = filedialog.askopenfilename(title="Selecione a Planilha", filetypes=[("Planilhas do Excel", "*.xlsx")])
        if arquivo:
            self.caminho_planilha = arquivo
            self.lbl_caminho.config(text=os.path.basename(arquivo), foreground="black", font=("Segoe UI", 10, "bold"))
            self.atualizar_status("Planilha vinculada com sucesso.", INFO)

    def limpar_status_planilha(self):
        if not self.caminho_planilha:
            messagebox.showwarning("Aviso", "Por favor, selecione a planilha de pendências primeiro.")
            return

        resposta = messagebox.askyesno("Limpar Status", f"Tem certeza que deseja apagar todos os registros 'Enviado' e 'Não Encontrado' do arquivo selecionado?\n\nArquivo atual: {os.path.basename(self.caminho_planilha)}")
        if not resposta:
            return

        try:
            wb = load_workbook(self.caminho_planilha)
            sh_dados = wb.active
            
            linha_cabecalho_excel = None
            coluna_status = None
            
            for r in range(1, 20):
                for c in range(1, 30):
                    if str(sh_dados.cell(row=r, column=c).value).strip().lower() == "status":
                        linha_cabecalho_excel = r
                        coluna_status = c
                        break
                if coluna_status:
                    break
            
            if not coluna_status:
                messagebox.showerror("Erro", "A coluna 'Status' não foi encontrada na planilha.")
                return
            
            linhas_apagadas = 0
            for row in range(linha_cabecalho_excel + 1, sh_dados.max_row + 5):
                valor = str(sh_dados.cell(row=row, column=coluna_status).value).strip()
                if valor in ["Enviado", "Não Encontrado"]:
                    sh_dados.cell(row=row, column=coluna_status).value = None
                    linhas_apagadas += 1
                    
            wb.save(self.caminho_planilha)
            messagebox.showinfo("Sucesso", f"Status limpos com sucesso!\n{linhas_apagadas} linhas foram resetadas.")
            self.atualizar_status(f"Planilha resetada ({linhas_apagadas} linhas). Pronto para novo teste.", SUCCESS)
            
        except PermissionError:
            messagebox.showerror("Erro de Permissão", "A planilha está aberta no Excel! Feche o arquivo e tente novamente.")
        except Exception as e:
            messagebox.showerror("Erro", f"Ocorreu um erro ao limpar a planilha:\n{e}")

    def iniciar_processo_login(self):
        nome = Querybox.get_string(title="Autenticação Teams", prompt="Quem vai utilizar o robô agora? (Digite seu nome ou e-mail):", initialvalue="")
        if nome: threading.Thread(target=robo_login, args=(self, nome), daemon=True).start()

    def iniciar_disparos(self):
        if not self.caminho_planilha:
            messagebox.showwarning("Aviso", "Por favor, selecione a planilha de pendências antes de iniciar o envio.")
            return
            
        diretorio = os.path.dirname(self.caminho_planilha)
        nome_arquivo = os.path.basename(self.caminho_planilha)
        
        if not nome_arquivo.endswith("_Copia_Segura.xlsx"):
            nome_sem_ext, ext = os.path.splitext(nome_arquivo)
            caminho_copia = os.path.join(diretorio, f"{nome_sem_ext}_Copia_Segura{ext}")
            
            try:
                shutil.copy2(self.caminho_planilha, caminho_copia)
                self.caminho_planilha = caminho_copia
                self.lbl_caminho.config(text=os.path.basename(caminho_copia), foreground="blue")
                self.atualizar_status(f"Cópia de segurança criada e em uso.", INFO)
            except Exception as e:
                messagebox.showerror("Erro de Cópia", f"Não foi possível criar a cópia de segurança:\n{e}")
                return

        texto_atual = self.txt_mensagem.get("1.0", tk.END).strip()
        salvar_template(self.tipo_ativo, texto_atual) 
        
        threading.Thread(target=robo_disparos, args=(self, self.caminho_planilha, texto_atual), daemon=True).start()

if __name__ == "__main__":
    app = AppTeams()
    app.mainloop()