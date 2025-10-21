# -*- coding: utf-8 -*-
import sys
import os
import re
import random
import logging
import requests
import pandas as pd
import openpyxl
import PyPDF2
import win32com.client as win32
from win32com.client import constants as win32_const
import webbrowser
import tkinter as tk
from tkinter import filedialog, messagebox, simpledialog
import ttkbootstrap as ttk
from ttkbootstrap.constants import *
from deep_translator import GoogleTranslator
from textblob import TextBlob
import nltk

# Configuração do Logging
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s',
                    filename='automail_pro.log', filemode='a')
console = logging.StreamHandler()
console.setLevel(logging.INFO)
formatter = logging.Formatter('%(asctime)s - %(levelname)s - %(message)s')
console.setFormatter(formatter)
logging.getLogger('').addHandler(console)

# --- Gerenciamento da API Key do Gemini (Estado Global) ---
CURRENT_GEMINI_API_KEY = os.getenv("GEMINI_API_KEY")

def update_readonly_entry(entry_widget, value):
    """Atualiza um widget Entry somente leitura de forma segura."""
    entry_widget.configure(state='normal')
    entry_widget.delete(0, tk.END)
    entry_widget.insert(0, value)
    entry_widget.configure(state='readonly')

# --- Funções e Configuração do Editor de Texto ---

def add_hyperlink(text_widget):
    """Adiciona um hiperlink ao texto selecionado (insere HTML)."""
    try:
        start, end = text_widget.tag_ranges("sel")
        selected_text = text_widget.get(start, end)
        if not selected_text.strip():
            messagebox.showinfo("Hiperlink", "Por favor, selecione o texto que deseja transformar em link.", parent=root)
            return
        url = simpledialog.askstring("Criar Hiperlink", "Insira a URL completa (ex: https://www.google.com):", parent=root)
        if url:
            if not url.startswith(("http://", "https://")):
                url = "https://" + url
            text_widget.delete(start, end)
            text_widget.insert(start, f'<a href="{url}" target="_blank">{selected_text}</a>')
    except tk.TclError:
        messagebox.showinfo("Hiperlink", "Nenhuma seleção encontrada.", parent=root)

def add_list(text_widget, list_type):
    """Adiciona um template de lista (ordenada 'ol' ou não 'ul')."""
    text_widget.focus_set()
    template = f"\n<{list_type}>\n  <li>Item 1</li>\n  <li>Item 2</li>\n</{list_type}>\n"
    text_widget.insert(tk.INSERT, template)

def apply_tag_to_selection(text_widget, tag):
    """Envolve o texto selecionado com uma tag HTML."""
    text_widget.focus_set()
    try:
        start, end = text_widget.tag_ranges("sel")
        selected_text = text_widget.get(start, end)
        if not selected_text:
            text_widget.insert(tk.INSERT, f"<{tag}></{tag}>")
            return
        replacement = f"<{tag}>{selected_text}</{tag}>"
        text_widget.delete(start, end)
        text_widget.insert(start, replacement)
    except tk.TclError:
        text_widget.insert(tk.INSERT, f"<{tag}></{tag}>")

def create_rich_editor_toolbar(parent, text_widget):
    """Cria uma barra de ferramentas de edição de texto rica em recursos."""
    toolbar = ttk.Frame(parent, style="secondary.TFrame")
    ttk.Button(toolbar, text="B", width=3, style="secondary.Outline.TButton", command=lambda: apply_tag_to_selection(text_widget, 'b')).pack(side=tk.LEFT, padx=2, pady=2)
    ttk.Button(toolbar, text="I", width=3, style="secondary.Outline.TButton", command=lambda: apply_tag_to_selection(text_widget, 'i')).pack(side=tk.LEFT, padx=2, pady=2)
    ttk.Button(toolbar, text="U", width=3, style="secondary.Outline.TButton", command=lambda: apply_tag_to_selection(text_widget, 'u')).pack(side=tk.LEFT, padx=2, pady=2)
    ttk.Separator(toolbar, orient=tk.VERTICAL).pack(side=tk.LEFT, padx=5, fill='y', pady=2)
    ttk.Button(toolbar, text="Lista •", width=7, style="secondary.Outline.TButton", command=lambda: add_list(text_widget, 'ul')).pack(side=tk.LEFT, padx=2, pady=2)
    ttk.Button(toolbar, text="Lista 1.", width=7, style="secondary.Outline.TButton", command=lambda: add_list(text_widget, 'ol')).pack(side=tk.LEFT, padx=2, pady=2)
    ttk.Separator(toolbar, orient=tk.VERTICAL).pack(side=tk.LEFT, padx=5, fill='y', pady=2)
    ttk.Button(toolbar, text="Link", width=6, style="secondary.Outline.TButton", command=lambda: add_hyperlink(text_widget)).pack(side=tk.LEFT, padx=2, pady=2)
    return toolbar

# Função para extrair texto do PDF
def extrair_texto_pdf(arquivo_pdf):
    if not arquivo_pdf or not os.path.exists(arquivo_pdf):
        logging.error(f"Arquivo PDF não encontrado: '{arquivo_pdf}'.")
        messagebox.showerror("Erro de Arquivo", f"Arquivo PDF não encontrado:\n{arquivo_pdf}", parent=root)
        return None
    try:
        with open(arquivo_pdf, "rb") as file:
            reader = PyPDF2.PdfReader(file)
            if not reader.pages:
                messagebox.showwarning("PDF Vazio", "O PDF parece estar vazio.", parent=root)
                return None
            texto = "".join(page.extract_text() for page in reader.pages if page.extract_text() is not None)
            return texto.strip() or None
    except Exception as e:
        logging.error(f"Erro ao ler PDF '{arquivo_pdf}': {e}", exc_info=True)
        messagebox.showerror("Erro de PDF", f"Ocorreu um erro ao processar o PDF:\n{e}", parent=root)
        return None

# Função para traduzir texto
def traduzir_texto(texto, destino='pt'):
    if not texto: return ""
    try:
        texto_curto = texto[:5000] 
        return GoogleTranslator(source='auto', target=destino).translate(text=texto_curto)
    except Exception as e:
        logging.error(f"Erro ao traduzir: {e}")
        messagebox.showwarning("Erro de Tradução", f"Não foi possível traduzir. Usando texto original.\nErro: {e}", parent=root)
        return texto

# Função para gerar e-mail com IA (versão robusta com parsing melhorado)
def gerar_email_com_ia(texto_base, estilo, palavras_chave):
    global CURRENT_GEMINI_API_KEY
    
    if not CURRENT_GEMINI_API_KEY:
        return "Geração de IA desabilitada.", "ERRO: Configure a Chave API do Gemini."
    if not texto_base:
        return "Texto base não fornecido.", "ERRO: Texto extraído está vazio."
    
    try:
        endpoint = f"https://generativelanguage.googleapis.com/v1beta/models/gemini-1.5-flash-latest:generateContent?key={CURRENT_GEMINI_API_KEY}"
        headers = {
            "Content-Type": "application/json",
            "User-Agent": "AutoMailPro/1.7"
        }
        
        texto_base_limitado = texto_base[:8000]
        palavras_chave_str = ", ".join(filter(None, [pc.strip() for pc in palavras_chave])) or "nenhuma"
        
        prompt = (f"Você é um especialista em marketing. Crie um e-mail para o estilo '{estilo}'.\n"
                  f"Instruções:\n1. Título: Curto, chamativo e relevante.\n2. Corpo: Claro e envolvente, com formatação HTML simples (parágrafos <p> e quebras <br>).\n"
                  f"3. Placeholder: Use OBRIGATORIAMENTE `{{nome}}` para personalização.\n"
                  f"4. Palavras-chave: Incorpore naturalmente: **{palavras_chave_str}**.\n"
                  f"5. Formato da Resposta: ESTRITAMENTE:\nTítulo: [o título do e-mail]\nCorpo:\n[corpo do e-mail formatado em HTML simples, sem a tag ```]\n"
                  f"---CONTEÚDO BASE PARA REFERÊNCIA---\n{texto_base_limitado}")
        
        data = {
            "contents": [{"parts": [{"text": prompt}]}], 
            "config": {"temperature": 0.7, "maxOutputTokens": 1024}
        }
        
        response = requests.post(endpoint, headers=headers, json=data, timeout=60)
        response.raise_for_status()

        resp_data = response.json()
        if 'candidates' in resp_data and resp_data['candidates']:
            content = resp_data['candidates']['content']['parts'].get("text", "")
            
            # Parsing mais robusto usando regex com re.DOTALL
            titulo_match = re.search(r"Título:\s*(.*?)\s*Corpo:", content, re.IGNORECASE | re.DOTALL)
            corpo_match = re.search(r"Corpo:\s*(.*)", content, re.IGNORECASE | re.DOTALL)
            
            if titulo_match and corpo_match:
                titulo = titulo_match.group(1).strip()
                corpo = corpo_match.group(1).strip().replace("```html", "").replace("```", "")
                
                if "{{nome}}" not in corpo:
                    corpo = f"Olá {{nome}},<br><br>{corpo}"
                
                return titulo, corpo
            else:
                return "Erro de Formato na IA", content
        else:
            feedback = resp_data.get('promptFeedback', {}).get('blockReason', 'N/D')
            return "Conteúdo Bloqueado", f"Motivo: {feedback}. Resposta API: {str(resp_data)}"
            
    except requests.exceptions.RequestException as e:
        logging.error(f"Erro de Requisição (IA): {e}", exc_info=True)
        return "Erro de Conexão/API", str(e)
    except Exception as e:
        logging.error(f"Erro Inesperado na geração com IA: {e}", exc_info=True)
        return "Erro Inesperado", str(e)

def selecionar_pdf_e_gerar():
    if not CURRENT_GEMINI_API_KEY:
        messagebox.showerror("API Key Ausente", "Insira sua Chave API do Google Gemini.", parent=root)
        return
        
    arquivo_pdf = filedialog.askopenfilename(title="Selecione o PDF", filetypes=[("PDF Files", "*.pdf")])
    if not arquivo_pdf: return
    
    update_readonly_entry(entry_prospecto, arquivo_pdf)
    
    set_status("Extraindo texto...", "info")
    texto_original = extrair_texto_pdf(arquivo_pdf)
    if not texto_original: set_status("Falha na extração.", "error"); return
    
    set_status("Traduzindo...", "info")
    texto_pt = traduzir_texto(texto_original)
    
    set_status("Gerando e-mail com IA...", "info")
    titulo, corpo = gerar_email_com_ia(texto_pt or texto_original, estilo_var.get(), entry_palavras_chave.get().split(","))
    
    update_readonly_entry(entry_titulo, titulo)
    text_corpo_ia.configure(state="normal")
    text_corpo_ia.delete(1.0, tk.END)
    text_corpo_ia.insert(tk.END, corpo)
    text_corpo_ia.configure(state="normal")

    if "erro" in (titulo + corpo).lower():
        set_status(f"Falha na geração: {titulo}", "error")
        if "erro" in titulo.lower(): messagebox.showerror("Erro IA", corpo)
    else:
        set_status("E-mail gerado com sucesso!", "success")
        notebook.select(frame_ia)

def selecionar_arquivo(entry_widget, tipos, title):
    arquivo = filedialog.askopenfilename(title=title, filetypes=tipos)
    if arquivo:
        update_readonly_entry(entry_widget, arquivo)

def selecionar_planilha(): selecionar_arquivo(entry_arquivo, [("Excel", "*.xlsx;*.xls")], "Selecionar Planilha de Contatos")
def selecionar_anexo_envio(): selecionar_arquivo(entry_anexo, [("Todos", "*.*")], "Selecionar Anexo")
def selecionar_imagem_envio(): selecionar_arquivo(entry_imagem, [("Imagens", "*.jpg;*.jpeg;*.png;*.gif")], "Selecionar Imagem")
def selecionar_planilha_monitorar(): selecionar_arquivo(entry_monitorar, [("Excel", "*.xlsx;*.xls")], "Selecionar Planilha para Monitorar")

def _enviar_email_outlook(outlook, email_destinatario, nome_destinatario, cc, cco, assunto, corpo, imagem_path, posicao_imagem, anexo_path, cid_sufixo):
    try:
        mensagem = outlook.CreateItem(win32_const.olMailItem)
        mensagem.To = email_destinatario
        if cc: mensagem.CC = cc
        if cco: mensagem.BCC = cco
        
        nome_final = nome_destinatario or "Cliente"
        mensagem.Subject = assunto.replace("{{nome}}", nome_final)
        corpo_html = corpo.replace("{{nome}}", nome_final)
        
        cid = ""
        img_tag = ""

        if imagem_path and os.path.exists(imagem_path):
            base_name = os.path.basename(imagem_path)
            file_name, _ = os.path.splitext(base_name)
            safe_cid = re.sub(r'[^a-zA-Z0-9]', '_', file_name)
            cid = f"{safe_cid}_{cid_sufixo}" 
            img_tag = f'<img src="cid:{cid}" alt="{file_name}" style="max-width:100%; height:auto;">'
        
        if posicao_imagem == "Superior" and img_tag:
            final_html = f'<div>{img_tag}</div><br>{corpo_html}'
        elif img_tag:
            final_html = f'{corpo_html}<br><div>{img_tag}</div>'
        else:
            final_html = corpo_html
            
        mensagem.HTMLBody = f"<html><body>{final_html}</body></html>"
        
        if cid:
            attachment = mensagem.Attachments.Add(imagem_path)
            attachment.PropertyAccessor.SetProperty("http://schemas.microsoft.com/mapi/proptag/0x3712001E", cid) 

        if anexo_path and os.path.exists(anexo_path):
            mensagem.Attachments.Add(anexo_path)
            
        mensagem.Send()
        return True, None
    except Exception as e:
        logging.error(f"Erro ao enviar para {email_destinatario}: {e}", exc_info=True)
        return False, str(e)

def enviar_emails():
    arquivo_excel = entry_arquivo.get()
    if not arquivo_excel: messagebox.showerror("Erro", "Selecione a Planilha de Contatos."); return
    
    assunto_a = entry_assunto.get()
    corpo_a = text_corpo.get("1.0", tk.END).strip()
    if not assunto_a or not corpo_a: messagebox.showerror("Erro", "Assunto A e Corpo A são obrigatórios."); return

    try:
        df = pd.read_excel(arquivo_excel, engine='openpyxl')
        colunas_df = [col.strip() for col in df.columns]
        if "Email" not in colunas_df or "Nome" not in colunas_df:
            messagebox.showerror("Erro Planilha", "A planilha deve ter colunas 'Email' e 'Nome'.")
            return
            
        df.columns = colunas_df
        
        contatos = [(str(row["Email"]).strip(), str(row["Nome"]).strip()) 
                    for _, row in df.dropna(subset=["Email"]).iterrows() if '@' in str(row["Email"])]
        if not contatos: messagebox.showinfo("Info", "Nenhum contato válido encontrado."); return
    except Exception as e: messagebox.showerror("Erro ao Ler Planilha", f"Falha ao processar a planilha: {e}"); return

    try:
        outlook = win32.Dispatch('outlook.application')
    except Exception as e: messagebox.showerror("Erro Outlook", f"Não foi possível conectar ao Outlook:\n{e}. Verifique se está instalado e aberto."); return

    progress_bar["maximum"] = len(contatos)
    enviados_count, erros_count = 0, 0
    envio_log = []

    estrategia = estrategia_envio_var.get()
    grupo_a, grupo_b = contatos, []
    
    if estrategia == "Teste A/B (Assunto/Corpo)":
        assunto_b = entry_assunto_b.get()
        corpo_b = text_corpo_b.get("1.0", tk.END).strip()
        if not assunto_b or not corpo_b: messagebox.showerror("Erro", "Para Teste A/B, Assunto B e Corpo B são obrigatórios."); return
        
        random.shuffle(contatos)
        meio = len(contatos) // 2
        grupo_a, grupo_b = contatos[:meio], contatos[meio:]
    
    def processar_grupo(grupo, assunto, corpo, versao, cid_sufixo):
        nonlocal enviados_count, erros_count
        for i, (email, nome) in enumerate(grupo):
            progress_bar["value"] = enviados_count + erros_count + 1
            set_status(f"Enviando {progress_bar['value']}/{len(contatos)} para {email} (Versão {versao})...", "info")
            root.update_idletasks()
            
            sucesso, erro_msg = _enviar_email_outlook(outlook, email, nome, entry_cc.get(), entry_cco.get(), assunto, corpo, entry_imagem.get(), var_posicao_imagem.get(), entry_anexo.get(), cid_sufixo)
            
            if sucesso: enviados_count += 1
            else: erros_count += 1
            
            envio_log.append({"Email": email, "Nome": nome, "Versão": versao, "Status": "Enviado" if sucesso else "Falha", "Erro": erro_msg or ""})

    processar_grupo(grupo_a, assunto_a, corpo_a, "A" if grupo_b else "Padrão", "vA")
    if grupo_b:
        processar_grupo(grupo_b, assunto_b, corpo_b, "B", "vB")

    set_status(f"Envio concluído! Sucesso: {enviados_count}, Falhas: {erros_count}", "success" if erros_count == 0 else "warning")
    messagebox.showinfo("Concluído", f"Envio finalizado.\nSucessos: {enviados_count}\nFalhas: {erros_count}")

    if envio_log:
        log_path = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel", "*.xlsx")], title="Salvar Relatório de Envio")
        if log_path: 
            try:
                pd.DataFrame(envio_log).to_excel(log_path, index=False, engine='openpyxl')
            except Exception as e:
                messagebox.showerror("Erro ao Salvar Log", f"Falha ao salvar o relatório:\n{e}")

def monitorar_emails():
    arquivo_excel_monitorar = entry_monitorar.get()
    assunto_para_filtrar = entry_assunto_monitorar.get().strip()

    if not arquivo_excel_monitorar:
        messagebox.showerror("Erro", "Selecione a planilha para monitorar!", parent=root)
        return

    try:
        set_status("Lendo planilha para monitoramento...", "info")
        update_text_resultados("Lendo planilha...", append=False)
        df_monitor = pd.read_excel(arquivo_excel_monitorar, engine='openpyxl')
        
        colunas_df = [col.strip() for col in df_monitor.columns]
        df_monitor.columns = colunas_df
        
        coluna_email_monitor = next((col for col in ["Email", "Email Remetente"] if col in df_monitor.columns), None)
        if not coluna_email_monitor:
             messagebox.showerror("Erro Planilha", "Não foi encontrada a coluna 'Email' ou 'Email Remetente' na planilha de monitoramento.", parent=root)
             return

        emails_para_monitorar = [str(e).strip() for e in df_monitor[coluna_email_monitor].dropna().unique() if '@' in str(e)]
        if not emails_para_monitorar:
            messagebox.showinfo("Info", "Nenhum e-mail válido encontrado na planilha.", parent=root)
            return

        update_text_resultados(f"Monitorando respostas de {len(emails_para_monitorar)} e-mails...\nFiltro: '{assunto_para_filtrar or 'Nenhum'}'\n\n", append=False)
    except Exception as e:
        messagebox.showerror("Erro Planilha", f"Erro ao ler a planilha:\n{e}", parent=root)
        return

    try:
        outlook = win32.Dispatch('outlook.application').GetNamespace("MAPI")
        inbox = outlook.GetDefaultFolder(win32_const.olFolderInbox)
    except Exception as e:
        messagebox.showerror("Erro Outlook", f"Não foi possível conectar ao Outlook:\n{e}", parent=root)
        return

    resultados = []
    progress_bar_monitor["maximum"] = len(emails_para_monitorar)
    email_versao_map = df_monitor.set_index(coluna_email_monitor)["Versão"].to_dict() if "Versão" in df_monitor.columns else {}

    for i, email_remetente in enumerate(emails_para_monitorar):
        progress_bar_monitor["value"] = i + 1
        set_status(f"Verificando {i+1}/{len(emails_para_monitorar)}: {email_remetente}", "info")
        root.update_idletasks()

        try:
            filtro = f"\"urn:schemas:httpmail:fromemail\" = '{email_remetente}'"
            if assunto_para_filtrar:
                # CORREÇÃO APLICADA AQUI: Removendo o escape desnecessário da aspa simples
                filtro += f" AND \"urn:schemas:httpmail:subject\" LIKE '%{assunto_para_filtrar.replace("'", "''")}%'"
            
            itens = inbox.Items.Restrict(f"@SQL={filtro}")
            itens.Sort("[ReceivedTime]", True)

            if itens.Count > 0:
                item = itens.GetFirst()
                corpo = getattr(item, 'Body', "")
                
                texto_analise = f"{getattr(item, 'Subject', '')} {corpo[:2000]}"
                if texto_analise.strip():
                    # Para TextBlob, traduz para inglês para melhor análise de sentimento (VADER)
                    texto_en = traduzir_texto(texto_analise, destino='en')
                    blob_en = TextBlob(texto_en)
                    sentimento = blob_en.sentiment.polarity
                else:
                    sentimento = 0
                
                status = "Demonstrou interesse" if sentimento > 0.15 else "Resposta negativa" if sentimento < -0.1 else "Resposta neutra"
                
                data_recebimento = item.ReceivedTime.strftime('%d/%m/%Y %H:%M') if hasattr(item.ReceivedTime, 'strftime') else str(item.ReceivedTime)
                detalhes = f"Assunto: {item.Subject}\nData: {data_recebimento}"
                
                update_text_resultados(f"✅ Resposta de: {email_remetente} (Sentimento: {sentimento:.2f})\n", append=True)
            else:
                status, detalhes = "Não respondeu", ""
                update_text_resultados(f"❌ Sem resposta de: {email_remetente}\n", append=True)

            resultados.append((email_remetente, email_versao_map.get(email_remetente, "N/D"), status, detalhes))
        except Exception as e:
            logging.error(f"Erro ao monitorar e-mail {email_remetente}: {e}", exc_info=True)
            resultados.append((email_remetente, email_versao_map.get(email_remetente, "N/D"), "Erro ao buscar", str(e)))

    if resultados:
        df_resultados = pd.DataFrame(resultados, columns=["Email Remetente", "Versão Enviado", "Status Resposta", "Detalhes"])
        df_resultados["Sugestão de Ação"] = df_resultados["Status Resposta"].apply(gerar_sugestao_resposta)
        relatorio_path = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel", "*.xlsx")], title="Salvar Relatório de Monitoramento")
        if relatorio_path:
            try:
                with pd.ExcelWriter(relatorio_path, engine='openpyxl') as writer:
                    df_resultados.to_excel(writer, index=False, sheet_name='Respostas')
                    for i, col in enumerate(df_resultados.columns):
                        width = max(len(col), 20) + (10 if col in ["Detalhes", "Sugestão de Ação"] else 0)
                        writer.sheets['Respostas'].column_dimensions[chr(65+i)].width = width
            except Exception as e:
                messagebox.showerror("Erro ao Salvar Relatório", f"Falha ao salvar o relatório:\n{e}")

# --- Funções Auxiliares da UI ---

def gerar_sugestao_resposta(status):
    if not isinstance(status, str): return "N/A"
    status_lower = status.lower()
    if "demonstrou interesse" in status_lower: return "Positivo! ✅ Sugerir próximos passos/marcar reunião."
    elif "negativa" in status_lower: return "Negativo ⛔ Agradecer e considerar remover da lista futura."
    elif "neutra" in status_lower: return "Neutro ☑️ Tentar entender melhor a necessidade (follow-up de sondagem)."
    elif "não respondeu" in status_lower: return "Silêncio ⏳ Considerar follow-up ou contato por outro canal."
    else: return "Revisar manualmente."

def update_text_resultados(new_content, append=False):
    text_resultados.configure(state="normal")
    if not append: text_resultados.delete(1.0, tk.END)
    text_resultados.insert(tk.END, new_content)
    text_resultados.see(tk.END)
    text_resultados.configure(state="disabled")
    root.update_idletasks()

api_key_warning_label_ia = None

def toggle_show_api_key_ia():
    current_show = entry_gemini_api_key_ia.cget('show')
    new_show = '' if current_show == '*' else '*'
    entry_gemini_api_key_ia.config(show=new_show)
    btn_show_hide_key_ia.config(text="Ocultar" if new_show == '' else "Mostrar")

def apply_api_key_from_gui():
    global CURRENT_GEMINI_API_KEY
    key = entry_gemini_api_key_ia.get().strip()
    if len(key) > 30 and 'AIza' in key:
        CURRENT_GEMINI_API_KEY = key
        messagebox.showinfo("Sucesso", "Chave API definida para esta sessão.")
    else: 
        messagebox.showerror("Erro", "Chave API parece ser inválida ou muito curta.")
        CURRENT_GEMINI_API_KEY = os.getenv("GEMINI_API_KEY") 
        entry_gemini_api_key_ia.delete(0, tk.END)
        entry_gemini_api_key_ia.insert(0, CURRENT_GEMINI_API_KEY or "")
        
    check_api_key_status_and_update_ui()

def load_initial_api_key():
    global CURRENT_GEMINI_API_KEY
    if not CURRENT_GEMINI_API_KEY and os.getenv("GEMINI_API_KEY"):
        CURRENT_GEMINI_API_KEY = os.getenv("GEMINI_API_KEY")
    
    if CURRENT_GEMINI_API_KEY:
        entry_gemini_api_key_ia.delete(0, tk.END)
        entry_gemini_api_key_ia.insert(0, CURRENT_GEMINI_API_KEY)
        entry_gemini_api_key_ia.config(show='*')
        btn_show_hide_key_ia.config(text="Mostrar")
        
    check_api_key_status_and_update_ui()

def check_api_key_status_and_update_ui():
    has_key = bool(CURRENT_GEMINI_API_KEY and len(CURRENT_GEMINI_API_KEY) > 30)
    btn_selecionar_prospecto.config(state="normal" if has_key else "disabled")
    
    if api_key_warning_label_ia:
        if has_key:
            api_key_warning_label_ia.pack_forget()
        else:
            api_key_warning_label_ia.pack(pady=5, anchor="w", fill="x")
            
    set_status("Pronto. API Key configurada." if has_key else "Pronto. API Key do Gemini ausente.", "info" if has_key else "warning")

def set_status(message, level="info"):
    style_map = {"info": INFO, "success": SUCCESS, "warning": WARNING, "error": DANGER}
    status_bar.config(text=message, bootstyle=style_map.get(level, DEFAULT))
    root.update_idletasks()

def create_file_input_row(parent, label_text, command):
    """Cria uma linha com Label, Entry e Button para seleção de arquivo."""
    row_frame = ttk.Frame(parent)
    row_frame.pack(fill="x", pady=5, padx=5)
    ttk.Label(row_frame, text=label_text, width=25).pack(side=tk.LEFT)
    entry = ttk.Entry(row_frame, state="readonly")
    entry.pack(side=tk.LEFT, fill="x", expand=True, padx=5)
    ttk.Button(row_frame, text="Selecionar...", command=command, style="Outline.TButton").pack(side=tk.LEFT)
    return entry

# --- INTERFACE GRÁFICA PRINCIPAL ---
root = ttk.Window(themename="cosmo")
root.title("AutoMail Pro v1.7 - Estável")
root.geometry("1100x850")
root.minsize(950, 750)

style = ttk.Style()
style.configure("Custom.TLabelframe", padding=10)
style.configure("Custom.TLabelframe.Label", font="-weight bold")
style.configure("Warning.TLabel", foreground="orange", font="-size 9")
style.configure("Small.TLabel", font="-size 9")

notebook = ttk.Notebook(root)
notebook.pack(fill="both", expand=True, padx=10, pady=(10,0))

# --- Aba 1: Gerar E-mail com IA ---
frame_ia = ttk.Frame(notebook, padding=15)
notebook.add(frame_ia, text=" 🤖 Gerar E-mail com IA ")

key_frame_ia = ttk.LabelFrame(frame_ia, text="Configuração API Google Gemini", style="Custom.TLabelframe")
key_frame_ia.pack(fill="x", pady=(0, 15))
key_input_frame = ttk.Frame(key_frame_ia)
key_input_frame.pack(fill="x", padx=5, pady=5)
ttk.Label(key_input_frame, text="Chave API:", width=10).pack(side=tk.LEFT)
entry_gemini_api_key_ia = ttk.Entry(key_input_frame, width=60)
entry_gemini_api_key_ia.pack(side=tk.LEFT, fill="x", expand=True, padx=5)
btn_show_hide_key_ia = ttk.Button(key_input_frame, text="Mostrar", width=8, style="Outline.TButton", command=toggle_show_api_key_ia)
btn_show_hide_key_ia.pack(side=tk.LEFT, padx=(0,5))
btn_apply_key_ia = ttk.Button(key_input_frame, text="Aplicar", style="Outline.TButton", command=apply_api_key_from_gui)
btn_apply_key_ia.pack(side=tk.LEFT)
api_key_warning_label_ia = ttk.Label(key_frame_ia, text="⚠️ Chave API não configurada. Insira e clique 'Aplicar'.", style="Warning.TLabel")

generation_frame = ttk.LabelFrame(frame_ia, text="Geração do E-mail", style="Custom.TLabelframe")
generation_frame.pack(fill="both", expand=True)
style_kw_frame = ttk.Frame(generation_frame)
style_kw_frame.pack(fill="x", pady=5, padx=5)
ttk.Label(style_kw_frame, text="Estilo:", width=10).pack(side=tk.LEFT)
estilo_var = tk.StringVar(value="E-mail Promocional")
combo_estilo = ttk.Combobox(style_kw_frame, textvariable=estilo_var, values=["E-mail Promocional", "Newsletter", "Follow-up"], state="readonly", width=25)
combo_estilo.pack(side=tk.LEFT, padx=(0,15))
combo_estilo.current(0)
ttk.Label(style_kw_frame, text="Palavras-chave:").pack(side=tk.LEFT, padx=(0,5))
entry_palavras_chave = ttk.Entry(style_kw_frame)
entry_palavras_chave.pack(side=tk.LEFT, fill="x", expand=True)
ttk.Label(style_kw_frame, text="(sep. vírgula)", style="Small.TLabel").pack(side=tk.LEFT, padx=5)
pdf_gen_frame = ttk.Frame(generation_frame)
pdf_gen_frame.pack(fill="x", pady=10, padx=5)
ttk.Label(pdf_gen_frame, text="Prospecto (PDF):", width=15).pack(side=tk.LEFT)
entry_prospecto = ttk.Entry(pdf_gen_frame, state="readonly")
entry_prospecto.pack(side=tk.LEFT, fill="x", expand=True, padx=5)
btn_selecionar_prospecto = ttk.Button(pdf_gen_frame, text="Selecionar e Gerar", style="success.TButton", command=selecionar_pdf_e_gerar)
btn_selecionar_prospecto.pack(side=tk.LEFT)
ttk.Label(generation_frame, text="Título Gerado:", anchor="w").pack(fill="x", padx=5, pady=(10,2))
entry_titulo = ttk.Entry(generation_frame, state="readonly")
entry_titulo.pack(fill="x", padx=5, pady=(0,10))
ttk.Label(generation_frame, text="Corpo Gerado (Editável):", anchor="w").pack(fill="x", padx=5, pady=(5,2))
text_corpo_ia_frame = ttk.Frame(generation_frame)
text_corpo_ia_frame.pack(fill="both", expand=True, padx=5, pady=5)
text_corpo_ia = tk.Text(text_corpo_ia_frame, height=10, wrap=tk.WORD, relief=tk.FLAT, undo=True, font=("Segoe UI",10))
scrollbar_ia = ttk.Scrollbar(text_corpo_ia_frame, orient="vertical", command=text_corpo_ia.yview, style="Round.Vertical.TScrollbar")
text_corpo_ia.config(yscrollcommand=scrollbar_ia.set)
scrollbar_ia.pack(side="right", fill="y")
text_corpo_ia.pack(side="left", fill="both", expand=True)

# --- Aba 2: Envio em Lote (Layout Limpo e Funcional) ---
frame_lote_container = ttk.Frame(notebook, padding=0)
notebook.add(frame_lote_container, text=" 📧 Envio em Lote ")

canvas_lote = tk.Canvas(frame_lote_container, highlightthickness=0, bd=0)
scrollbar_lote_y = ttk.Scrollbar(frame_lote_container, orient="vertical", command=canvas_lote.yview, style="Round.Vertical.TScrollbar")
scrollable_frame_lote = ttk.Frame(canvas_lote, padding=15)
scrollable_frame_lote.bind("<Configure>", lambda e: canvas_lote.configure(scrollregion=canvas_lote.bbox("all")))
canvas_lote.bind('<Configure>', lambda e: canvas_lote.itemconfig(canvas_lote.find_withtag("frame_lote"), width=e.width))
canvas_lote.create_window((0,0), window=scrollable_frame_lote, anchor="nw", tags="frame_lote")
canvas_lote.config(yscrollcommand=scrollbar_lote_y.set)
canvas_lote.pack(side="left", fill="both", expand=True)
scrollbar_lote_y.pack(side="right", fill="y")

config_envio_frame = ttk.LabelFrame(scrollable_frame_lote, text="Configurações Gerais", style="Custom.TLabelframe")
config_envio_frame.pack(fill="x", pady=(0,15))
entry_arquivo = create_file_input_row(config_envio_frame, "Planilha de Contatos:", selecionar_planilha)
entry_anexo = create_file_input_row(config_envio_frame, "Anexo (Opcional):", selecionar_anexo_envio)
entry_imagem = create_file_input_row(config_envio_frame, "Imagem no Corpo (Opcional):", selecionar_imagem_envio)
extra_options_frame = ttk.Frame(config_envio_frame)
extra_options_frame.pack(fill="x", pady=(10,5))
posicao_frame = ttk.Frame(extra_options_frame)
posicao_frame.pack(side=tk.LEFT, padx=(0,20))
ttk.Label(posicao_frame, text="Posição Imagem:").pack(side=tk.LEFT, padx=(0,10))
var_posicao_imagem = tk.StringVar(value="Inferior")
ttk.Radiobutton(posicao_frame, text="Superior", variable=var_posicao_imagem, value="Superior", style="Toolbutton").pack(side=tk.LEFT)
ttk.Radiobutton(posicao_frame, text="Inferior", variable=var_posicao_imagem, value="Inferior", style="Toolbutton").pack(side=tk.LEFT)
cc_cco_frame = ttk.Frame(extra_options_frame)
cc_cco_frame.pack(side=tk.LEFT, fill="x", expand=True)
ttk.Label(cc_cco_frame, text="CC:").pack(side=tk.LEFT, padx=(0,5))
entry_cc = ttk.Entry(cc_cco_frame)
entry_cc.pack(side=tk.LEFT, fill="x", expand=True, padx=(0,10))
ttk.Label(cc_cco_frame, text="CCO:").pack(side=tk.LEFT, padx=(0,5))
entry_cco = ttk.Entry(cc_cco_frame)
entry_cco.pack(side=tk.LEFT, fill="x", expand=True)

estrategia_conteudo_frame = ttk.LabelFrame(scrollable_frame_lote, text="Estratégia e Conteúdo", style="Custom.TLabelframe")
estrategia_conteudo_frame.pack(fill="x", pady=(0,15))
estrategia_options_frame = ttk.Frame(estrategia_conteudo_frame)
estrategia_options_frame.pack(fill="x", pady=(5,10))
ttk.Label(estrategia_options_frame, text="Estratégia:").pack(side=tk.LEFT, padx=(0,10))
estrategia_envio_var = tk.StringVar(value="Envio Padrão")

def toggle_ab_fields():
    is_ab = estrategia_envio_var.get() == "Teste A/B (Assunto/Corpo)"
    state = "normal" if is_ab else "disabled"
    entry_assunto_b.config(state=state)
    text_corpo_b.config(state=state)
    if not is_ab:
        entry_assunto_b.delete(0, tk.END)
        text_corpo_b.delete(1.0, tk.END)


ttk.Radiobutton(estrategia_options_frame, text="Envio Padrão", variable=estrategia_envio_var, value="Envio Padrão", command=toggle_ab_fields, style="Toolbutton").pack(side=tk.LEFT)
ttk.Radiobutton(estrategia_options_frame, text="Teste A/B (Assunto/Corpo)", variable=estrategia_envio_var, value="Teste A/B (Assunto/Corpo)", command=toggle_ab_fields, style="Toolbutton").pack(side=tk.LEFT)

btn_copiar_ia = ttk.Button(estrategia_conteudo_frame, 
    text="📋 Copiar da Aba IA para Conteúdo A", 
    style="info.Outline.TButton", 
    command=lambda: (
        entry_assunto.delete(0,tk.END), 
        entry_assunto.insert(0, entry_titulo.get()), 
        text_corpo.delete(1.0,tk.END), 
        text_corpo.insert(1.0, text_corpo_ia.get(1.0,tk.END).strip())
    )
)
btn_copiar_ia.pack(pady=(0,10), fill="x")

ab_container = ttk.Frame(estrategia_conteudo_frame)
ab_container.pack(fill="both", expand=True)

# Conteúdo A
conteudo_a_frame = ttk.LabelFrame(ab_container, text="Conteúdo A", style="Custom.TLabelframe")
conteudo_a_frame.pack(side=tk.LEFT, fill="both", expand=True, padx=(0,5))
ttk.Label(conteudo_a_frame, text="Assunto A (use {{nome}}):").pack(anchor="w", padx=5)
entry_assunto = ttk.Entry(conteudo_a_frame)
entry_assunto.pack(pady=(0,5), fill="x", padx=5)
ttk.Label(conteudo_a_frame, text="Corpo A (HTML/Texto):").pack(anchor="w", padx=5)
text_corpo = tk.Text(conteudo_a_frame, height=10, wrap=tk.WORD, undo=True, font=("Segoe UI",10))
toolbar_a = create_rich_editor_toolbar(conteudo_a_frame, text_corpo)
toolbar_a.pack(fill="x", padx=5, pady=2)
editor_frame_a = ttk.Frame(conteudo_a_frame)
editor_frame_a.pack(fill="both", expand=True, padx=5, pady=5)
scrollbar_a = ttk.Scrollbar(editor_frame_a, orient="vertical", command=text_corpo.yview, style="Round.Vertical.TScrollbar")
text_corpo.config(yscrollcommand=scrollbar_a.set)
scrollbar_a.pack(side="right", fill="y")
text_corpo.pack(side="left", fill="both", expand=True)

# Conteúdo B
conteudo_b_frame = ttk.LabelFrame(ab_container, text="Conteúdo B", style="Custom.TLabelframe")
conteudo_b_frame.pack(side=tk.LEFT, fill="both", expand=True, padx=(5,0))
ttk.Label(conteudo_b_frame, text="Assunto B (use {{nome}}):").pack(anchor="w", padx=5)
entry_assunto_b = ttk.Entry(conteudo_b_frame, state="disabled")
entry_assunto_b.pack(pady=(0,5), fill="x", padx=5)
ttk.Label(conteudo_b_frame, text="Corpo B (HTML/Texto):").pack(anchor="w", padx=5)
text_corpo_b = tk.Text(conteudo_b_frame, height=10, wrap=tk.WORD, undo=True, state="disabled", font=("Segoe UI",10))
toolbar_b = create_rich_editor_toolbar(conteudo_b_frame, text_corpo_b)
toolbar_b.pack(fill="x", padx=5, pady=2)
editor_frame_b = ttk.Frame(conteudo_b_frame)
editor_frame_b.pack(fill="both", expand=True, padx=5, pady=5)
scrollbar_b = ttk.Scrollbar(editor_frame_b, orient="vertical", command=text_corpo_b.yview, style="Round.Vertical.TScrollbar")
text_corpo_b.config(yscrollcommand=scrollbar_b.set)
scrollbar_b.pack(side="right", fill="y")
text_corpo_b.pack(side="left", fill="both", expand=True)

action_frame = ttk.LabelFrame(scrollable_frame_lote, text="Ação", style="Custom.TLabelframe")
action_frame.pack(fill="x", pady=10)
btn_enviar = ttk.Button(action_frame, text="🚀 Iniciar Envio", command=enviar_emails, style="success.TButton")
btn_enviar.pack(pady=10, ipady=8, fill="x")
progress_bar = ttk.Progressbar(action_frame, mode="determinate")
progress_bar.pack(pady=(0,10), fill="x")

# --- Aba 3: Monitorar Respostas ---
frame_monitorar = ttk.Frame(notebook, padding=15)
notebook.add(frame_monitorar, text=" 📊 Monitorar Respostas ")
monitor_config_frame = ttk.LabelFrame(frame_monitorar, text="Configuração", style="Custom.TLabelframe")
monitor_config_frame.pack(fill="x", pady=(0,15))
entry_monitorar = create_file_input_row(monitor_config_frame, "Planilha de Envio:", selecionar_planilha_monitorar)
filter_frame = ttk.Frame(monitor_config_frame)
filter_frame.pack(fill="x", pady=(5,10))
ttk.Label(filter_frame, text="Filtrar por Assunto:").pack(side=tk.LEFT, padx=(0,5))
entry_assunto_monitorar = ttk.Entry(filter_frame)
entry_assunto_monitorar.pack(side=tk.LEFT, fill="x", expand=True)
btn_monitorar = ttk.Button(frame_monitorar, text="🔎 Iniciar Monitoramento", command=monitorar_emails, style="info.TButton")
btn_monitorar.pack(pady=(0,10), ipady=8, fill="x")
progress_bar_monitor = ttk.Progressbar(frame_monitorar, mode="determinate")
progress_bar_monitor.pack(pady=(0,10), fill="x")
results_frame = ttk.LabelFrame(frame_monitorar, text="Resultados", style="Custom.TLabelframe")
results_frame.pack(fill="both", expand=True)
text_resultados_frame = ttk.Frame(results_frame)
text_resultados_frame.pack(fill="both", expand=True, padx=5, pady=5)
text_resultados = tk.Text(text_resultados_frame, wrap=tk.WORD, state="disabled", font=("Consolas",9))
scrollbar_res = ttk.Scrollbar(text_resultados_frame, orient="vertical", command=text_resultados.yview, style="Round.Vertical.TScrollbar")
text_resultados.config(yscrollcommand=scrollbar_res.set)
scrollbar_res.pack(side="right", fill="y")
text_resultados.pack(side="left", fill="both", expand=True)

# --- Barra de Status ---
status_bar = ttk.Label(root, text="Pronto.", relief=tk.SUNKEN, anchor=tk.W, padding=(5, 2))
status_bar.pack(side=tk.BOTTOM, fill=tk.X)

# --- Inicialização ---
if __name__ == "__main__":
    def check_nltk_data():
        """Baixa os dados NLTK necessários para TextBlob (vader_lexicon)."""
        required_data = ['punkt', 'vader_lexicon']
        missing_data = []
        
        for data_id in required_data:
            try:
                nltk.data.find(f'tokenizers/{data_id}') if data_id == 'punkt' else nltk.data.find(f'sentiment/{data_id}.zip')
            except (nltk.downloader.DownloadError, LookupError):
                missing_data.append(data_id)

        if missing_data:
            set_status(f"Baixando dados NLTK: {', '.join(missing_data)}...", "info")
            try:
                for data_id in missing_data:
                    nltk.download(data_id, quiet=True)
                set_status("Pronto. Dados NLTK baixados.", "success")
            except Exception as e:
                msg = f"Falha ao baixar dados NLTK. Funcionalidade de Sentimento pode falhar.\nErro: {e}"
                messagebox.showwarning("Download NLTK", msg)
                set_status(msg, "warning")
        else:
            set_status("Pronto. Dados NLTK verificados.", "info")
    
    root.after(100, check_nltk_data)
    load_initial_api_key()
    toggle_ab_fields()
    notebook.select(frame_ia)
    root.mainloop()