import customtkinter as ctk
from tkinter import filedialog, messagebox
import PyPDF2
from pdf2docx import Converter
from docx2pdf import convert
import fitz  # PyMuPDF
from PIL import Image
import os
import threading
import io

# --- CONFIGURAÇÃO VISUAL ---
ctk.set_appearance_mode("dark")
ctk.set_default_color_theme("blue")

app = ctk.CTk()
app.title("LockerPDF - Processamento Offline Pro")
app.geometry("950x750")

# --- FUNÇÃO AUXILIAR DE CARREGAMENTO (UX) ---
def executar_com_tela_carregamento(tarefa_func, mensagem):
    loading_win = ctk.CTkToplevel(app)
    loading_win.title("Processando")
    loading_win.geometry("350x150")
    loading_win.transient(app)
    loading_win.grab_set()

    label = ctk.CTkLabel(loading_win, text=mensagem, font=("Arial", 14))
    label.pack(expand=True)

    def thread_target():
        try:
            tarefa_func()
            loading_win.destroy()
            messagebox.showinfo("Sucesso", "Operação concluída com sucesso!")
        except Exception as e:
            loading_win.destroy()
            messagebox.showerror("Erro", f"Ocorreu um erro:\n{str(e)}")

    threading.Thread(target=thread_target, daemon=True).start()

# --- FUNÇÕES DE PROCESSAMENTO ---

def juntar_pdf():
    arquivos = filedialog.askopenfilenames(title="Selecione os PDFs para juntar", filetypes=[("Arquivos PDF", "*.pdf")])
    if not arquivos: return
    
    salvar_em = filedialog.asksaveasfilename(defaultextension=".pdf", initialfile="arquivo_unificado.pdf", filetypes=[("PDF", "*.pdf")])
    if not salvar_em: return

    def tarefa():
        escritor = PyPDF2.PdfWriter()
        for arq in arquivos:
            leitor = PyPDF2.PdfReader(arq)
            for pagina in leitor.pages:
                escritor.add_page(pagina)
        with open(salvar_em, "wb") as f:
            escritor.write(f)

    executar_com_tela_carregamento(tarefa, "Mesclando documentos...")

def dividir_pdf():
    caminho = filedialog.askopenfilename(title="Selecione o PDF", filetypes=[("Arquivos PDF", "*.pdf")])
    if not caminho: return
    
    dialog = ctk.CTkInputDialog(text="Quais páginas extrair? (Ex: 1-5 ou 3):", title="Dividir PDF")
    intervalo = dialog.get_input()
    if not intervalo: return
    
    salvar_em = filedialog.asksaveasfilename(defaultextension=".pdf", initialfile="arquivo_dividido.pdf", filetypes=[("PDF", "*.pdf")])
    if not salvar_em: return

    def tarefa():
        leitor = PyPDF2.PdfReader(caminho)
        escritor = PyPDF2.PdfWriter()
        
        if "-" in intervalo:
            inicio, fim = map(int, intervalo.split("-"))
            for i in range(inicio - 1, fim):
                escritor.add_page(leitor.pages[i])
        else:
            pagina = int(intervalo)
            escritor.add_page(leitor.pages[pagina - 1])
            
        with open(salvar_em, "wb") as f:
            escritor.write(f)

    executar_com_tela_carregamento(tarefa, f"Extraindo páginas {intervalo}...")

def pdf_para_word():
    caminho = filedialog.askopenfilename(title="Selecione o PDF", filetypes=[("Arquivos PDF", "*.pdf")])
    if not caminho: return
    
    salvar_em = filedialog.asksaveasfilename(defaultextension=".docx", initialfile="documento_convertido.docx", filetypes=[("Word", "*.docx")])
    if not salvar_em: return

    def tarefa():
        cv = Converter(caminho)
        cv.convert(salvar_em)
        cv.close()

    executar_com_tela_carregamento(tarefa, "Convertendo para Word...")

def word_para_pdf():
    caminho = filedialog.askopenfilename(title="Selecione o Word", filetypes=[("Word", "*.docx")])
    if not caminho: return
    
    salvar_em = filedialog.asksaveasfilename(defaultextension=".pdf", initialfile="documento_convertido.pdf", filetypes=[("PDF", "*.pdf")])
    if not salvar_em: return

    def tarefa():
        convert(caminho, salvar_em)

    executar_com_tela_carregamento(tarefa, "Convertendo para PDF...")

def pdf_para_jpg():
    caminho = filedialog.askopenfilename(title="Selecione o PDF", filetypes=[("Arquivos PDF", "*.pdf")])
    if not caminho: return
    
    pasta_saida = filedialog.askdirectory(title="Onde salvar as imagens?")
    if not pasta_saida: return

    def tarefa():
        doc = fitz.open(caminho)
        for i in range(len(doc)):
            pagina = doc.load_page(i)
            pix = pagina.get_pixmap(dpi=150)
            pix.save(os.path.join(pasta_saida, f"pagina_{i+1}.jpg"))
        doc.close()

    executar_com_tela_carregamento(tarefa, "Renderizando imagens em alta qualidade...")

def jpg_para_pdf():
    arquivos = filedialog.askopenfilenames(title="Selecione as imagens", filetypes=[("Imagens", "*.jpg;*.jpeg;*.png")])
    if not arquivos: return
    
    salvar_em = filedialog.asksaveasfilename(defaultextension=".pdf", initialfile="imagens_agrupadas.pdf", filetypes=[("PDF", "*.pdf")])
    if not salvar_em: return

    def tarefa():
        imagens = [Image.open(arq).convert('RGB') for arq in arquivos]
        if imagens:
            imagens[0].save(salvar_em, save_all=True, append_images=imagens[1:])

    executar_com_tela_carregamento(tarefa, "Gerando PDF com as imagens...")

def comprimir_pdf():
    caminho = filedialog.askopenfilename(title="Selecione o PDF", filetypes=[("Arquivos PDF", "*.pdf")])
    if not caminho: return

    # --- JANELA DE ESCOLHA DE COMPRESSÃO AUMENTADA ---
    win_comp = ctk.CTkToplevel(app)
    win_comp.title("Opções de Compressão")
    win_comp.geometry("550x380") # Janela maior para caber todas as opções
    win_comp.transient(app)
    win_comp.grab_set()

    ctk.CTkLabel(win_comp, text="Escolha o nível de compressão:", font=("Arial", 16, "bold"), text_color="#4da6ff").pack(pady=20)

    nivel_var = ctk.StringVar(value="Media")

    ctk.CTkRadioButton(win_comp, text="Média (Limpeza de código e metadados)", variable=nivel_var, value="Media").pack(pady=10, anchor="w", padx=40)
    ctk.CTkRadioButton(win_comp, text="Máxima (Limpeza profunda e otimização)", variable=nivel_var, value="Maxima").pack(pady=10, anchor="w", padx=40)
    ctk.CTkRadioButton(win_comp, text="Extrema (Achatamento colorido - Perde qualidade)", variable=nivel_var, value="Extrema").pack(pady=10, anchor="w", padx=40)
    
    # NOVA OPÇÃO: ULTRA PJE (Preto e Branco)
    ctk.CTkRadioButton(win_comp, text="PJe / e-SAJ (Preto e Branco - Achatamento Máximo)", variable=nivel_var, value="Ultra").pack(pady=10, anchor="w", padx=40)

    def confirmar():
        nivel = nivel_var.get()
        win_comp.destroy()
        
        salvar_em = filedialog.asksaveasfilename(defaultextension=".pdf", initialfile=f"comprimido_{nivel.lower()}.pdf", filetypes=[("PDF", "*.pdf")])
        if not salvar_em: return

        def tarefa():
            doc = fitz.open(caminho)
            
            if nivel == "Media":
                doc.save(salvar_em, garbage=3, deflate=True)
                doc.close()
                
            elif nivel == "Maxima":
                doc.save(salvar_em, garbage=4, deflate=True, clean=True)
                doc.close()
                
            elif nivel == "Extrema":
                novo_doc = fitz.open()
                for page_num in range(len(doc)):
                    page = doc.load_page(page_num)
                    pix = page.get_pixmap(dpi=100)
                    img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
                    
                    img_byte_arr = io.BytesIO()
                    img.save(img_byte_arr, format='JPEG', quality=40, optimize=True)
                    
                    nova_pagina = novo_doc.new_page(width=page.rect.width, height=page.rect.height)
                    nova_pagina.insert_image(nova_pagina.rect, stream=img_byte_arr.getvalue())
                
                novo_doc.save(salvar_em, garbage=4, deflate=True)
                novo_doc.close()
                doc.close()

            elif nivel == "Ultra":
                # MODO DEVASTADOR: Preto e Branco, Resolução Baixa, Compressão Alta
                novo_doc = fitz.open()
                for page_num in range(len(doc)):
                    page = doc.load_page(page_num)
                    pix = page.get_pixmap(dpi=75) # Resolução menor
                    
                    # Converte para Modo "L" (Luminance / Escala de Cinza) do Pillow
                    img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples).convert("L")
                    
                    img_byte_arr = io.BytesIO()
                    # Salva em JPEG com qualidade super reduzida
                    img.save(img_byte_arr, format='JPEG', quality=30, optimize=True)
                    
                    nova_pagina = novo_doc.new_page(width=page.rect.width, height=page.rect.height)
                    nova_pagina.insert_image(nova_pagina.rect, stream=img_byte_arr.getvalue())
                
                novo_doc.save(salvar_em, garbage=4, deflate=True)
                novo_doc.close()
                doc.close()

        executar_com_tela_carregamento(tarefa, f"Aplicando compressão {nivel}...")

    # Botão Laranja
    ctk.CTkButton(win_comp, text="Iniciar Compressão", command=confirmar, fg_color="#FF8C00", hover_color="#CC7000", font=("Arial", 14, "bold")).pack(pady=20)

# --- CONSTRUÇÃO DOS CARTÕES NA INTERFACE ---

titulo_label = ctk.CTkLabel(app, text="LockerPDF - Ferramentas Seguras", font=("Arial", 26, "bold"), text_color="#4da6ff")
titulo_label.pack(pady=20)

frame_scroll = ctk.CTkScrollableFrame(app, width=850, height=600, fg_color="transparent")
frame_scroll.pack(pady=10, padx=20, fill="both", expand=True)

ferramentas = [
    {"nome": "Juntar PDF", "desc": "Selecione múltiplos PDFs e unifique-os em um único documento.", "cmd": juntar_pdf},
    {"nome": "Dividir PDF", "desc": "Extraia páginas específicas de um PDF. Ideal para limitar tamanhos.", "cmd": dividir_pdf},
    {"nome": "PDF para Word", "desc": "Converta contratos e petições em PDF para formato DOCX editável.", "cmd": pdf_para_word},
    {"nome": "Word para PDF", "desc": "Transforme seus documentos Word em PDF com máxima fidelidade.", "cmd": word_para_pdf},
    {"nome": "PDF para JPG", "desc": "Extraia as páginas do processo em imagens JPG de alta resolução.", "cmd": pdf_para_jpg},
    {"nome": "JPG para PDF", "desc": "Junte várias fotos ou capturas de tela em um único PDF.", "cmd": jpg_para_pdf},
    {"nome": "Comprimir PDF", "desc": "Reduza drasticamente o tamanho dos processos (com escolha de nível).", "cmd": comprimir_pdf},
]

for ferramenta in ferramentas:
    card = ctk.CTkFrame(frame_scroll, fg_color="#262626", corner_radius=12)
    card.pack(pady=8, padx=10, fill="x")
    
    card.grid_columnconfigure(0, weight=0, minsize=160)
    card.grid_columnconfigure(1, weight=1)
    card.grid_columnconfigure(2, weight=0, minsize=130)
    
    lbl_nome = ctk.CTkLabel(card, text=ferramenta["nome"], font=("Arial", 16, "bold"), text_color="#4da6ff", anchor="w")
    lbl_nome.grid(row=0, column=0, padx=20, pady=20, sticky="w")
    
    lbl_desc = ctk.CTkLabel(card, text=ferramenta["desc"], font=("Arial", 14), text_color="#cccccc", anchor="w", justify="left")
    lbl_desc.grid(row=0, column=1, padx=10, pady=20, sticky="ew")
    
    btn = ctk.CTkButton(card, text="Abrir", width=110, height=35, corner_radius=8, 
                        fg_color="#FF8C00", hover_color="#CC7000", text_color="white",
                        command=ferramenta["cmd"], font=("Arial", 14, "bold"))
    btn.grid(row=0, column=2, padx=20, pady=20, sticky="e")

app.mainloop()