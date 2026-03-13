import os
import sys
import json
import threading
import time
import shutil
import pythoncom
import win32com.client as win32
import re
import pandas as pd
from openpyxl import load_workbook
import tkinter as tk
from tkinter import filedialog, messagebox
import ttkbootstrap as tb
from ttkbootstrap.constants import *
from ttkbootstrap.dialogs import Querybox
from PIL import Image, ImageTk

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

ARQUIVO_CONFIG = os.path.join(PASTA_BASE, "config_admissao.json")

# Arquivos de Template para os tipos de mensagens
ARQUIVOS_TEMPLATES = {
    "posicao_ocupada": os.path.join(PASTA_BASE, "email_admissao_ocupada.txt"),
    "personalizada": os.path.join(PASTA_BASE, "email_admissao_personalizada.txt")
}

TEXTOS_PADROES = {
    "posicao_ocupada": """Prezado Gestor,

Gostaria de informar que não seguiremos com a admissão do candidato *{nome}*, pois a posição informada *{posicao}* está atualmente ocupada por outro colaborador.

*Para que possamos dar continuidade ao processo, será necessário que nos informe uma posição livre dentro do seu organograma. Você pode nos informar por esse e-mail uma nova posição LIVRE.*

Ressaltamos que este comunicado será reenviado periodicamente até que a situação seja regularizada e a posição correta seja informada, a fim de garantir o acompanhamento e a resolução do caso.

Aproveitamos para reforçar que, nos próximos casos, a RP deve ser aberta somente após a efetiva liberação da posição, garantindo maior assertividade e agilidade no processo admissional. A não observância desse fluxo gera impactos diretos ao candidato, pode causar atrasos significativos na admissão e compromete o andamento adequado do processo como um todo.

Aguardo!""",

    "personalizada": """Olá, {primeiro_nome}.

[Apague este texto e digite o seu comunicado livre aqui. O robô vai trocar as tags {nome}, {primeiro_nome}, {posicao} e {filial} automaticamente pelos dados da planilha para cada pessoa.]

Atenciosamente; 
Equipe de Admissão
Grupo Casas Bahia"""
}

# --- FUNÇÕES DE SUPORTE ---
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


# --- LÓGICA DO ROBÔ DE E-MAIL ---
def processar_disparos_email(app_gui, caminho_arquivo, template_texto_puro, remetente_oficial, assunto_email):
    pythoncom.CoInitialize() 
    
    app_gui.atualizar_status("Lendo planilha e conectando ao Outlook...", INFO)
    app_gui.btn_iniciar.config(state="disabled")
    
    try:
        wb = load_workbook(caminho_arquivo)
        sh_dados = wb.active 
        
        try:
            outlook = win32.Dispatch('outlook.application')
        except Exception as e:
            app_gui.atualizar_status("Erro: O Outlook não está aberto ou configurado.", DANGER)
            app_gui.btn_iniciar.config(state="normal")
            return

        # =========================================================================
        # 1. LEITURA RASTREADORA (Ignora colunas A vazias e linhas no topo)
        # =========================================================================
        df_raw = pd.read_excel(caminho_arquivo, header=None)
        
        # --- NOVO: BUSCA DE CCO NO TOPO DA PLANILHA ---
        cco_global = ""
        for r_idx, row in df_raw.head(5).iterrows():
            for c_idx, val in enumerate(row):
                if str(val).strip().lower() == 'cco':
                    # O CCO está na linha de baixo (r_idx + 1), mesma coluna (c_idx)
                    try:
                        valor_abaixo = str(df_raw.iloc[r_idx + 1, c_idx]).strip()
                        if valor_abaixo and valor_abaixo.lower() != 'nan':
                            cco_global = valor_abaixo
                    except:
                        pass
        
        header_idx = -1
        # Procura qual linha tem a palavra "Status" e "Enviar"
        for i, row_data in df_raw.iterrows():
            linha_textos = [str(x).strip().lower() for x in row_data.tolist()]
            if 'status' in linha_textos and 'enviar' in linha_textos:
                header_idx = i
                break
                
        if header_idx == -1:
            app_gui.atualizar_status("Erro: Cabeçalho com 'Status' e 'Enviar' não encontrado.", DANGER)
            messagebox.showerror("Erro de Planilha", "Não encontrei as colunas 'Status' e 'Enviar' na mesma linha do cabeçalho. Verifique sua planilha.")
            app_gui.btn_iniciar.config(state="normal")
            return

        df_completo = df_raw.iloc[header_idx+1:].copy()
        df_completo.columns = df_raw.iloc[header_idx].astype(str).str.strip()

        # =========================================================================
        # 2. FILTRO DO ENVIO (Busca pelo "X")
        # =========================================================================
        def checar_envio(valor):
            if pd.isna(valor): return False
            v = str(valor).strip().upper()
            return v in ['X', 'V', '1', 'SIM', 'S', 'TRUE', 'VERDADEIRO'] 

        df_completo['Vai_Enviar'] = df_completo['Enviar'].apply(checar_envio)
        
        df_pendentes = df_completo[(df_completo['Status'] != 'Enviado') & (df_completo['Vai_Enviar'] == True)]
        
        if df_pendentes.empty:
            app_gui.atualizar_status("Nenhuma mensagem marcada com 'X' ou pendente!", WARNING)
            app_gui.btn_iniciar.config(state="normal")
            return

        total = len(df_pendentes)
        enviados = 0
        lista_falhas = []
        
        # =========================================================================
        # 3. RASTREADOR DE CABEÇALHO DO EXCEL (Para gravar o Status no lugar certo)
        # =========================================================================
        linha_cabecalho_excel = header_idx + 1 
        coluna_status = None
        
        # BLINDAGEM: Força a busca em até 30 colunas e limpa maiúsculas
        for c in range(1, 30): 
            if str(sh_dados.cell(row=linha_cabecalho_excel, column=c).value).strip().lower() == "status": 
                coluna_status = c
                break
        
        if not coluna_status:
            messagebox.showerror("Erro de Planilha", "Não encontrei a coluna 'Status' na planilha para gravar as informações.")
            app_gui.btn_iniciar.config(state="normal")
            return

        # =========================================================================
        # 4. MOTOR DE DISPARO
        # =========================================================================
        for index, row in df_pendentes.iterrows():
            email_destino = str(row.get('Email', '')).strip()
            
            if not email_destino or email_destino.lower() == 'nan':
                continue
                
            nome_cru = str(row.get('Nome', 'Candidato')).strip()
            cc_destino = str(row.get('cc', '')).strip()
            posicao = str(row.get('Posição', 'N/D')).strip() 
            filial = str(row.get('Filial', 'N/D')).strip() 
            
            nome_completo = nome_cru.title() if nome_cru and nome_cru.lower() != 'nan' else "Candidato"
            primeiro_nome = nome_completo.split()[0]
            
            texto_preparado = template_texto_puro.replace("{nome}", nome_completo)
            texto_preparado = texto_preparado.replace("{primeiro_nome}", primeiro_nome)
            texto_preparado = texto_preparado.replace("{posicao}", posicao)
            texto_preparado = texto_preparado.replace("{filial}", filial) 
            
            html_miolo = texto_preparado.replace('\n', '<br>')
            html_miolo = re.sub(r'\*(.*?)\*', r'<b>\1</b>', html_miolo) 
            
            html_final_email = f"""
            <html>
                <body style="font-family: Calibri, Arial, sans-serif; color: #000000; font-size: 11pt; line-height: 1.5;">
                    {html_miolo}
                </body>
            </html>
            """
            
            assunto_preparado = assunto_email.replace("{nome}", nome_completo)
            assunto_preparado = assunto_preparado.replace("{primeiro_nome}", primeiro_nome)
            assunto_preparado = assunto_preparado.replace("{posicao}", posicao)
            assunto_preparado = assunto_preparado.replace("{filial}", filial) 
            
            app_gui.atualizar_status(f"🚀 Enviando E-mail para: {primeiro_nome}... ({enviados+1}/{total})", PRIMARY)
            
            linha_excel = index + 1

            try:
                mail = outlook.CreateItem(0)
                mail.SentOnBehalfOfName = remetente_oficial
                mail.Subject = str(assunto_preparado)
                mail.To = email_destino
                
                if cc_destino and cc_destino.lower() != 'nan':
                    mail.CC = cc_destino.replace(";", "; ")
                    
                # --- INSERE O CCO GLOBAL SE ELE EXISTIR ---
                if cco_global:
                    mail.BCC = cco_global
                    
                mail.HTMLBody = html_final_email
                
                try:
                    remetente_obj = outlook.Session.CreateRecipient(remetente_oficial)
                    remetente_obj.Resolve() 
                    if remetente_obj.Resolved:
                        pasta_enviados_compartilhada = outlook.Session.GetSharedDefaultFolder(remetente_obj, 5)
                        mail.SaveSentMessageFolder = pasta_enviados_compartilhada
                except Exception:
                    pass

                mail.Send()
                
                sh_dados.cell(row=linha_excel, column=coluna_status).value = "Enviado"
                wb.save(caminho_arquivo) 
                enviados += 1
                time.sleep(0.5) 
                
            except Exception as e:
                print(f"Erro em {nome_completo}: {e}")
                sh_dados.cell(row=linha_excel, column=coluna_status).value = "Não Encontrado"
                wb.save(caminho_arquivo)
                lista_falhas.append(str(nome_completo))

        app_gui.btn_iniciar.config(state="normal")
        
        if lista_falhas:
            app_gui.atualizar_status(f"⚠️ Concluído com {len(lista_falhas)} falha(s).", WARNING)
            nomes_falha = "\n".join(lista_falhas)
            messagebox.showwarning("Atenção - Relatório de E-mails", f"Processo finalizado!\n\n✅ Sucesso: {enviados}\n❌ Falhas: {len(lista_falhas)}\n\nAs seguintes pessoas falharam:\n\n{nomes_falha}")
        else:
            app_gui.atualizar_status(f"🎉 Todos os e-mails enviados com sucesso!", SUCCESS)
            messagebox.showinfo("Sucesso Total", "Todos os disparos foram concluídos perfeitamente via Outlook!")

    except Exception as e:
        app_gui.atualizar_status(f"Erro Crítico no Robô: {str(e)[:50]}", DANGER)
        app_gui.btn_iniciar.config(state="normal")
    finally:
        pythoncom.CoUninitialize()


# --- FRONT-END (INTERFACE GRÁFICA) ---
class AppEmailAdmissao(tb.Window):
    def __init__(self):
        super().__init__(themename="yeti") 
        self.title("Robô Envio Posições Ocupadas") 
        self.geometry("1150x800") 
        self.resizable(False, False)
        
        caminho_icone = resource_path("logo.png")
        if os.path.exists(caminho_icone):
            try:
                img_icon = Image.open(caminho_icone)
                icone = ImageTk.PhotoImage(img_icon)
                self.iconphoto(False, icone)
            except Exception:
                pass 
        
        self.caminho_planilha = ""
        self.remetente = "seu.email.padrao@casasbahia.com.br"
        self.tipo_ativo = "posicao_ocupada" 
        
        self.var_remetente = tb.StringVar(value=f"📧 Remetente: {self.remetente}")
        self.var_status = tb.StringVar(value="Pronto para iniciar.")
        self.var_assunto = tb.StringVar(value="Urgente! {nome} Posição Ocupada - {filial}") 
        self.var_tipo_msg = tb.StringVar(value="posicao_ocupada")
        
        self.construir_interface()
        self.carregar_config_anterior()

    def construir_interface(self):
        frame_main = tb.Frame(self, padding=20)
        frame_main.pack(fill=BOTH, expand=True)
        
        # --- CABEÇALHO E BOTÃO DE AJUDA ---
        frame_header = tb.Frame(frame_main)
        frame_header.pack(fill=X, pady=(0, 15))
        
        frame_titles = tb.Frame(frame_header)
        frame_titles.pack(side=LEFT)
        
        lbl_titulo = tb.Label(frame_titles, text="Automação Outlook - Admissão", font=("Segoe UI", 20, "bold"), bootstyle=PRIMARY)
        lbl_titulo.pack(anchor=W)
        lbl_subtitulo = tb.Label(frame_titles, text="Módulo de Disparos: Posições Ocupadas", font=("Segoe UI", 10), foreground="gray")
        lbl_subtitulo.pack(anchor=W)
        
        btn_ajuda = tb.Button(frame_header, text="Como utilizar❓", bootstyle="primary", command=self.mostrar_ajuda)
        btn_ajuda.pack(side=RIGHT, anchor=N)
        
        # --- RODAPÉ ---
        frame_rodape = tb.Frame(frame_main)
        frame_rodape.pack(fill=X, side=BOTTOM)
        self.lbl_status = tb.Label(frame_rodape, textvariable=self.var_status, font=("Segoe UI", 10, "bold"), bootstyle=SECONDARY)
        self.lbl_status.pack(side=LEFT)

        self.btn_iniciar = tb.Button(frame_main, text="▶ INICIAR DISPAROS DE E-MAIL", bootstyle="success", padding=10, command=self.iniciar_disparos)
        self.btn_iniciar.pack(fill=X, side=BOTTOM, pady=(15, 15))

        frame_content = tb.Frame(frame_main)
        frame_content.pack(fill=BOTH, expand=True)

        # ====== COLUNA ESQUERDA ======
        frame_left = tb.Frame(frame_content)
        frame_left.pack(side=LEFT, fill=Y, expand=False, padx=(0, 15))

        frame_remetente = tb.LabelFrame(frame_left, text=" 1. Conta Remetente (De:) ")
        frame_remetente.pack(fill=X, pady=(0, 15), ipadx=5, ipady=5)
        lbl_remetente = tb.Label(frame_remetente, textvariable=self.var_remetente, font=("Segoe UI", 10, "bold"))
        lbl_remetente.pack(anchor=W, padx=15, pady=(10, 5))
        self.btn_remetente = tb.Button(frame_remetente, text="🔄 Mudar Remetente", bootstyle="primary", command=self.mudar_remetente)
        self.btn_remetente.pack(anchor=W, padx=15, pady=(0, 10))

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

        # --- TIPO DE COMUNICAÇÃO ---
        frame_tipo = tb.LabelFrame(frame_left, text=" 3. Tipo de Comunicação ")
        frame_tipo.pack(fill=X, pady=(0, 0), ipadx=5, ipady=5)
        tb.Radiobutton(frame_tipo, text="Aviso de Posição Ocupada", variable=self.var_tipo_msg, value="posicao_ocupada", command=self.trocar_aba).pack(anchor=W, padx=15, pady=(10, 5))
        tb.Separator(frame_tipo).pack(fill=X, padx=15, pady=5)
        tb.Radiobutton(frame_tipo, text="Mensagem Personalizada (Livre)", variable=self.var_tipo_msg, value="personalizada", command=self.trocar_aba).pack(anchor=W, padx=15, pady=(5, 10))

        # ====== COLUNA DIREITA ======
        frame_right = tb.Frame(frame_content)
        frame_right.pack(side=LEFT, fill=BOTH, expand=True)

        frame_edicao = tb.LabelFrame(frame_right, text=" 4. Assunto e Corpo do E-mail ")
        frame_edicao.pack(fill=BOTH, expand=True, ipadx=5, ipady=5)
        
        lbl_assunto = tb.Label(frame_edicao, text="Assunto do e-mail:", font=("Segoe UI", 9, "bold"))
        lbl_assunto.pack(anchor=W, padx=15, pady=(10, 2))
        
        self.entry_assunto = tb.Entry(frame_edicao, textvariable=self.var_assunto)
        self.entry_assunto.pack(padx=15, pady=(0, 15), fill=X)
        
        tb.Separator(frame_edicao).pack(fill=X, padx=15, pady=5)
        
        lbl_dica = tb.Label(frame_edicao, text="💡 DICA: Variáveis válidas: {nome}, {primeiro_nome}, {posicao} e {filial}.", font=("Segoe UI", 9, "bold"), bootstyle=PRIMARY)
        lbl_dica.pack(anchor=W, padx=15, pady=(10,5))
        
        scroll_txt = tb.Scrollbar(frame_edicao)
        scroll_txt.pack(side=RIGHT, fill=Y, pady=5, padx=(0,10))
        self.txt_mensagem = tb.Text(frame_edicao, font=("Segoe UI", 10), wrap="word", yscrollcommand=scroll_txt.set)
        self.txt_mensagem.pack(side=LEFT, fill=BOTH, expand=True, padx=(15,0), pady=5)
        scroll_txt.config(command=self.txt_mensagem.yview)
        
        self.txt_mensagem.insert("1.0", carregar_template("posicao_ocupada"))

    def trocar_aba(self):
        texto_atual = self.txt_mensagem.get("1.0", tk.END).strip()
        salvar_template(self.tipo_ativo, texto_atual)
        novo_tipo = self.var_tipo_msg.get()
        self.tipo_ativo = novo_tipo
        self.txt_mensagem.delete("1.0", tk.END)
        self.txt_mensagem.insert("1.0", carregar_template(novo_tipo))

    def mudar_remetente(self):
        novo_remetente = Querybox.get_string(
            title="Configurar Remetente", 
            prompt="Digite o e-mail que vai enviar as mensagens:", 
            initialvalue=self.remetente
        )
        if novo_remetente:
            self.remetente = novo_remetente.strip()
            self.var_remetente.set(f"📧 Remetente: {self.remetente}")
            self.salvar_config_anterior()
            self.atualizar_status("Remetente atualizado com sucesso.", SUCCESS)

    def mostrar_ajuda(self):
        texto_ajuda = (
            "PASSO A PASSO DE USO:\n\n"
            "1. CONTA REMETENTE:\n"
            "Defina qual e-mail vai disparar as mensagens clicando em 'Mudar Remetente'.\n\n"
            "2. PLANILHA DE DADOS:\n"
            "Selecione sua planilha. O robô vai rastrear onde está o cabeçalho sozinho. Ele fará uma cópia de segurança automática.\n"
            "OBS: Lembre-se de digitar X na coluna 'Enviar'!\n\n"
            "3. TIPO DE COMUNICAÇÃO:\n"
            "Escolha se quer enviar o aviso padrão de Posição Ocupada ou escrever um E-mail Livre.\n\n"
            "4. ASSUNTO E MENSAGEM:\n"
            "Tanto no Assunto quanto no texto, você pode usar as tags:\n"
            "• {nome} -> Puxa o Nome Completo\n"
            "• {primeiro_nome} -> Puxa só o 1º Nome\n"
            "• {posicao} -> Puxa o código da Posição\n"
            "• {filial} -> Puxa o número/nome da Filial\n\n"
            "5. EXECUTAR:\n"
            "Clique em Iniciar e o Outlook enviará tudo em segundo plano."
        )
        messagebox.showinfo("Guia Rápido", texto_ajuda)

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
            self.salvar_config_anterior()

    # =========================================================================
    # FUNÇÃO DE LIMPEZA BLINDADA
    # =========================================================================
    def limpar_status_planilha(self):
        if not self.caminho_planilha:
            messagebox.showwarning("Aviso", "Por favor, selecione a planilha de pendências primeiro.")
            return

        resposta = messagebox.askyesno("Limpar Status", "Deseja apagar todos os registros de 'Enviado' e 'Não Encontrado' da coluna Status?\n\nOs 'X' marcados na coluna de Enviar não serão apagados.")
        if not resposta: return

        try:
            wb = load_workbook(self.caminho_planilha)
            sh_dados = wb.active
            
            linha_cabecalho_excel = None
            coluna_status = None
            
            # BLINDAGEM: Força a busca em um bloco gigante (20 linhas x 30 colunas) ignorando case e espaços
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
            # Força o laço a ir um pouco além do max_row padrão por segurança
            for row in range(linha_cabecalho_excel + 1, sh_dados.max_row + 5):
                valor = str(sh_dados.cell(row=row, column=coluna_status).value).strip()
                if valor in ["Enviado", "Não Encontrado"]:
                    sh_dados.cell(row=row, column=coluna_status).value = None # Injeta o vazio real do Python
                    linhas_apagadas += 1
                    
            wb.save(self.caminho_planilha)
            messagebox.showinfo("Sucesso", f"Status limpos com sucesso!\n{linhas_apagadas} linhas foram resetadas.")
            self.atualizar_status("Planilha resetada pronta para reenvio.", SUCCESS)
            
        except PermissionError:
            messagebox.showerror("Erro de Permissão", "A planilha está aberta no Excel! Feche o arquivo e tente novamente.")
        except Exception as e:
            messagebox.showerror("Erro", f"Ocorreu um erro: {e}")

    def carregar_config_anterior(self):
        if os.path.exists(ARQUIVO_CONFIG):
            try:
                with open(ARQUIVO_CONFIG, 'r', encoding='utf-8') as f:
                    dados = json.load(f)
                    caminho_salvo = dados.get("caminho", "")
                    remetente_salvo = dados.get("remetente", self.remetente)
                    self.remetente = remetente_salvo
                    self.var_remetente.set(f"📧 Remetente: {self.remetente}")
                    
                    if os.path.exists(caminho_salvo):
                        self.caminho_planilha = caminho_salvo
                        self.lbl_caminho.config(text=os.path.basename(caminho_salvo), foreground="black", font=("Segoe UI", 10, "bold"))
            except Exception: pass

    def salvar_config_anterior(self):
        try:
            with open(ARQUIVO_CONFIG, 'w', encoding='utf-8') as f:
                json.dump({"caminho": self.caminho_planilha, "remetente": self.remetente}, f)
        except Exception: pass

    def iniciar_disparos(self):
        if not self.caminho_planilha:
            messagebox.showwarning("Aviso", "Por favor, selecione a planilha de dados.")
            return
            
        diretorio = os.path.dirname(self.caminho_planilha)
        nome_arquivo = os.path.basename(self.caminho_planilha)
        
        # --- CÓPIA DE SEGURANÇA ---
        if not nome_arquivo.endswith("_Copia_Segura.xlsx"):
            nome_sem_ext, ext = os.path.splitext(nome_arquivo)
            caminho_copia = os.path.join(diretorio, f"{nome_sem_ext}_Copia_Segura{ext}")
            
            try:
                shutil.copy2(self.caminho_planilha, caminho_copia)
                self.caminho_planilha = caminho_copia
                self.lbl_caminho.config(text=os.path.basename(caminho_copia), foreground="blue")
                self.atualizar_status("Cópia de segurança criada e em uso.", INFO)
            except Exception as e:
                messagebox.showerror("Erro de Cópia", f"Não foi possível criar a cópia de segurança:\n{e}")
                return
            
        texto_atual = self.txt_mensagem.get("1.0", tk.END).strip()
        salvar_template(self.tipo_ativo, texto_atual) 
        
        assunto_email = self.entry_assunto.get().strip()

        threading.Thread(target=processar_disparos_email, args=(self, self.caminho_planilha, texto_atual, self.remetente, assunto_email), daemon=True).start()

if __name__ == "__main__":
    app = AppEmailAdmissao()
    app.mainloop()