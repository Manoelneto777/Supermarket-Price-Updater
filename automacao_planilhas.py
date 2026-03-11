import customtkinter as ctk
from tkinter import filedialog, messagebox
from openpyxl import load_workbook
import matplotlib.pyplot as plt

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
Frutas: {frutas}
Cereais: {cereais}
Limpeza: {limpeza}

Arquivo salvo:
{novo_arquivo}
"""

    resultado_label.configure(text=resultado)

    # gráfico
    categorias = ["Frutas", "Cereais", "Limpeza"]
    valores = [frutas, cereais, limpeza]

    plt.bar(categorias, valores)
    plt.title("Produtos Atualizados")
    plt.show()


# Janela principal
app = ctk.CTk()
app.title("Sistema de Atualização de Preços")
app.geometry("600x400")

titulo = ctk.CTkLabel(app, text="Sistema de Supermercado", font=("Arial", 22))
titulo.pack(pady=20)

botao_arquivo = ctk.CTkButton(app, text="Selecionar Planilha Excel", command=selecionar_arquivo)
botao_arquivo.pack(pady=10)

label_arquivo = ctk.CTkLabel(app, text="Nenhum arquivo selecionado")
label_arquivo.pack()

botao_atualizar = ctk.CTkButton(app, text="Atualizar Preços", command=atualizar_precos)
botao_atualizar.pack(pady=20)

barra_progresso = ctk.CTkProgressBar(app, width=400)
barra_progresso.pack(pady=10)
barra_progresso.set(0)

resultado_label = ctk.CTkLabel(app, text="")
resultado_label.pack(pady=20)

app.mainloop()