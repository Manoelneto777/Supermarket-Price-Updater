import customtkinter as ctk
from tkinter import Label, filedialog, messagebox
from openpyxl import load_workbook

ctk.set_appearance_mode("dark")
ctk.set_default_color_theme("blue")
arquivo_selecionado = ""

def selecionar_arquivo():
    global arquivo_selecionado
    arquivo_selecionado = filedialog.askopenfilename(
        filetypes=[("Arquivos Excel", "*.xlsx")]
    )

    if arquivo_selecionado:
        label_arquivo.configure(text=f"Arquivo: {arquivo_selecionado}")
def atualizar_precos():
    global barra_progresso  # Adicione esta linha
    if not arquivo_selecionado:
        resultado_label.configure(text="Selecione um arquivo primeiro!")
        return

    arquivo = load_workbook(arquivo_selecionado)
    planilha = arquivo.active

    frutas = 0
    cereais = 0
    limpeza = 0

    barra_progresso.set(0)

    total = planilha.max_row

    for linha in range(2, total + 1):

        tipo = planilha.cell(row=linha, column=2).value
        preco = planilha.cell(row=linha, column=4).value

        if preco is not None:

            if tipo == "fruta":
                preco *= 1.20
                frutas += 1

            elif tipo == "cereal":
                preco *= 1.10
                cereais += 1

            elif tipo == "limpeza":
                preco *= 1.11
                limpeza += 1

            planilha.cell(row=linha, column=4).value = round(preco, 2)

        progresso = linha / total
        barra_progresso.set(progresso)
        app.update()

    novo_arquivo = arquivo_selecionado.replace(".xlsx", "_atualizado.xlsx")
    arquivo.save(novo_arquivo)

    resultado = f"""
Atualização concluída!

Frutas atualizadas: {frutas}
Cereais atualizados: {cereais}
Limpeza atualizados: {limpeza}

Novo arquivo salvo:
{novo_arquivo}
"""

    messagebox.showinfo("Relatório", resultado)


# Interface gráfica
janela = ctk.CTk()
janela.title("Atualizador de Preços - Supermercado")
janela.geometry("500x300")

# Componente ctk.CTkLabel diretamente
titulo = ctk.CTkLabel(janela, text="Sistema de Atualização de Preços", font=("Arial", 16))
titulo.pack(pady=20)


botao_selecionar = ctk.CTkButton(janela, text="Selecionar Planilha Excel", command=selecionar_arquivo)
botao_selecionar.pack(pady=10)

label_arquivo = ctk.CTkLabel(janela, text="Nenhum arquivo selecionado")
label_arquivo.pack()

botao_atualizar = ctk.CTkButton(janela, text="Atualizar Preços", command=atualizar_precos)
botao_atualizar.pack(pady=20)

barra_progresso = ctk.CTkProgressBar(janela)
barra_progresso.pack(pady=10, padx=20, fill="x")

resultado_label = ctk.CTkLabel(janela, text="", text_color="white")
resultado_label.pack(pady=10)

janela.mainloop()