# mongodb://localhost:27017/
# Importando bibliotecas necessárias
import tkinter as tk

from tkinter import ttk, messagebox
# Importando bibliotecas para interface gráfica com Tkinter com estilo moderno e messagem box para caixas de diálogo

from pymongo import MongoClient

from bson.objectid import ObjectId
# Importando bibliotecas para conexão com MongoDB e manipulação de dados

#Importando bibliotecas para conexão com MongoDB objectId para manipulação de IDs únicos

import openpyxl


import pandas as pd
# Importando biblioteca pandas para manipulação de dados em DataFrames


# coneção com o MongoDB
client = MongoClient('mongodb://localhost:27017/')

banco = client['cadastro_db']

colecao = banco['usuarios']


def carregar_dados(filtros=None):

    for item in tree.get_children():
        tree.delete(item)
    # Limpa a tabela antes de carregar novos dados
    consulta = filtros if filtros else {}

    registros = colecao.find(consulta)
    
    for doc in registros:
        # Adiciona cada documento da coleção à tabela
         tree.insert("", "end", values=(str(doc.get("_id")), doc.get("nome"), doc.get("idade"), 
                                       doc.get("email"), doc.get("telefone")))
    atualizar_total()

def atualizar_total():
    total = len(tree.get_children())
    lbl_total.config(text=f"Total de registros: {total}")


# Inicia a definição da função adicionar_dados
# Esta função será chamada quando o usuário clicar no botão "Adicionar"
# Adiciona dados à coleção MongoDB e atualiza a interface gráfica
def adicionar_dados():
    nome = entrada_nome.get() # Obtém o valor do campo de entrada "Nome"
    idade = entrada_idade.get()# Obtém o valor do campo de entrada "Idade"
    email = entrada_email.get()# Obtém o valor do campo de entrada "Email"
    telefone = entrada_telefone.get()# Obtém o valor do campo de entrada "Telefone"

    # Verifica se todos os campos foram preenchidos
    # Se algum campo estiver vazio, exibe uma mensagem de erro
    if not nome and not idade and email and not telefone:
       # Exibe uma mensagem de erro se algum campo estiver vazio
       

       messagebox.showerror("Erro", "Por favor, preencha todos os campos.")

       # Encerra a função sem as etapas subsequentes
       # impedido a  inserção de dados incompletos
       return
    # Verifica se a idade é um número inteiro
    # Se não for, exibe uma mensagem de erro
    try:
        idade = int(idade)

    except ValueError:
        messagebox.showerror("Erro", "Idade deve ser um número.")

        return    
    colecao.insert_one({
        "nome": nome,
        "idade": idade,
        "email": email,
        "telefone": telefone
    })
    messagebox.showinfo("Sucesso", "Dados adicionados com sucesso!")

    carregar_dados()
    # Aqui você pode implementar a lógica de adição de dados, por exemplo, usando uma consulta MongoDB
    # Exemplo: colecao.insert_one({"nome": nome, "idade": idade, "email": email, "telefone": telefone})
    # E exibir uma mensagem de sucesso ou erro na interface gráfica
    limpar_campos()

def limpar_campos():
    entrada_nome.delete(0, tk.END)
    entrada_idade.delete(0, tk.END)
    entrada_email.delete(0, tk.END)
    entrada_telefone.delete(0, tk.END)
    # Limpa os campos de entrada após adicionar os dados        



def alterar_dados():
    selicionado = tree.selection()

    if not selicionado:
        messagebox.showerror("Aviso", "Selecione um item para alterar.")
        return 
    item = tree.item(selicionado)
    doc_item = item["values"] [0]

    nome = entrada_nome.get()
    idade = entrada_idade.get()
    email = entrada_email.get()
    telefone = entrada_telefone.get()

    if not nome or not idade or not email or not telefone:
        messagebox.showerror("Erro", "Por favor, preencha pelo menos um campo para alterar.")
        return
    try:
        idade = int(idade)
    except ValueError:
        messagebox.showerror("Erro", "Idade deve ser um número!.")

        return
    colecao.update_one({"_id": ObjectId(doc_item)},
                       {"$set": {
                           "nome": nome,
                           "idade": idade,
                           "email": email,
                           "telefone": telefone
                       }})
    messagebox.showinfo("Sucesso", "Dados alterados com sucesso!")
    carregar_dados()

    limpar_campos()

    
def excluir_dados():
    selecionado = tree.selection()

    if not selecionado:
        messagebox.showerror("Aviso", "Selecione um item para excluir.")
        return

    item = tree.item(selecionado)
    doc_item = item["values"][0]

    resposta = messagebox.askyesno("Confirmação", "Você tem certeza que deseja excluir este registro?")

    if resposta:
        colecao.delete_one({"_id": ObjectId(doc_item)})
        messagebox.showinfo("Sucesso", "Dados excluídos com sucesso!")
        carregar_dados()
        limpar_campos()

def filtrar_dados():
    nome = entrada_nome.get()
    idade = entrada_idade.get()
    email = entrada_email.get()
    telefone = entrada_telefone.get()
    filtros = {}

    if nome:
        filtros["nome"] = { "$regex": nome, "$options": "i" }
    if idade:

        try:
            idade = int(idade)
            filtros["idade"] = idade
        except ValueError:
            messagebox.showerror("Erro", "Idade deve ser um número.")
            return
    # Verifica se a idade é um número inteiro, se não for, exibe uma mensagem de erro

        
    if email:
        filtros["email"] = { "$regex": email, "$options": "i" }

        carregar_dados(filtros)
    if telefone:
        filtros["telefone"] = { "$regex": telefone, "$options": "i" }

    carregar_dados(filtros)

def exportar_dados():
    
    registros = []

    for item in tree.get_children():
       
       registros.append(tree.item(item, "values"))

    df= pd.DataFrame(registros, columns=["ID", "Nome", "Idade", "Email", "Telefone"])   

    arquivo = "dados_exportados.xlsx"
    df.to_excel(arquivo, index=False)

    messagebox.showinfo("Sucesso", f"Dados exportados para {arquivo} com sucesso!")
        

def selecionar_item(evento):
    selicionador = tree.selection()
    if selicionador:
        item = tree.item(selicionador)

        valores = tree.item(item, "values")

        entrada_nome.delete(0, tk.END)

        entrada_nome.insert(0, valores[1])

        entrada_idade.delete(0, tk.END)

        entrada_idade.insert(0, valores[2])

        entrada_email.delete(0, tk.END)

        entrada_email.insert(0, valores[3])

        entrada_telefone.delete(0, tk.END)

        entrada_telefone.insert(0, valores[4])
   


janela = tk.Tk()

janela.title("Gerenciador de dados com MongoDB")

janela.geometry("800x650")

janela.resizable(False, False)

frame_topo= tk.Frame(janela, bg="#2a9d8f", height=50)

frame_topo.pack(fill='x')

lbl_titulo = tk.Label(frame_topo, text="Gerenciador de Dados", bg="#2a9d8f", fg="white", font=("helvetica", 16, "bold"))

lbl_titulo.pack(pady=10)

frame_dados = tk.Frame(janela, padx=20, pady=10)

frame_dados.pack(fill='x')



tk.Label(frame_dados, text="Nome:", font=("helvetica", 12)).grid(row=0, column=0, sticky='e')

entrada_nome = tk.Entry(frame_dados, font=("helvetica", 12))

entrada_nome.grid(row=0, column=1, padx=10, pady=5,)



tk.Label(frame_dados, text="Idade:", font=("helvetica", 12)).grid(row=1, column=0, sticky='e')

entrada_idade = tk.Entry(frame_dados, font=("helvetica", 12))

entrada_idade.grid(row=1, column=1, padx=10, pady=5,)


tk.Label(frame_dados, text="Email:", font=("helvetica", 12)).grid(row=2, column=0, sticky='e')

entrada_email = tk.Entry(frame_dados, font=("helvetica", 12))

entrada_email.grid(row=2, column=1, padx=10, pady=5,)



tk.Label(frame_dados, text="Telefone:", font=("helvetica", 12)).grid(row=3, column=0, sticky='e')

entrada_telefone = tk.Entry(frame_dados, font=("helvetica", 12))

entrada_telefone.grid(row=3, column=1, padx=10, pady=5,)


frame_botoes = tk.Frame(janela, pady=10)

frame_botoes.pack(fill='x')

btn_adicionar = tk.Button(frame_botoes, text="Adicionar", command=adicionar_dados, bg="#2a9d8f", fg="white",
                           font=("helvetica", 12), width=10)

btn_adicionar.pack(side='left', padx=10)




btn_alterar = tk.Button(frame_botoes, text="Alterar", command=alterar_dados, bg="#f4a261", fg="white",
                           font=("helvetica", 12), width=10)

btn_alterar.pack(side='left', padx=10)




btn_excluir = tk.Button(frame_botoes, text="Excluir", command=excluir_dados, bg="#e76f51", fg="white",
                           font=("helvetica", 12), width=10)

btn_excluir.pack(side='left', padx=10)


btn_filtrar = tk.Button(frame_botoes, text="Filtrar", command=filtrar_dados, bg="#264653", fg="white",
                           font=("helvetica", 12), width=10)

btn_filtrar.pack(side='left', padx=10)



btn_exportar = tk.Button(frame_botoes, text="Exportar para Excel", command=exportar_dados, bg="#6a994e", fg="white",
                           font=("helvetica", 12), width=15)

btn_exportar.pack(side='left', padx=10)



lbl_total = tk.Label(janela, text="Total de itens: 0", font=("helvetica", 12),pady=10, bg="#f0f0f0")

lbl_total.pack()



frame_lista = tk.Frame(janela, pady=10) 
frame_lista .pack(fill='both', expand=True) 


estilo = ttk.Style()
estilo.configure("Treeview", font=("helvetica", 12))
estilo.configure("Treeview.Heading", font=("helvetica", 12, "bold"))


tree = ttk.Treeview(frame_lista, columns=("ID","Nome", "Idade", "Email", "Telefone"), show="headings", style="Treeview")


scroll_y = ttk.Scrollbar(frame_lista, orient="vertical", command=tree.yview)

tree.configure(yscrollcommand=scroll_y.set)

scroll_y.pack(side='right', fill='y')

tree.pack(fill='both', expand=True)

tree.heading("ID", text="ID")
tree.heading("Nome", text="Nome")
tree.heading("Idade", text="Idade")
tree.heading("Email", text="Email")
tree.heading("Telefone", text="Telefone")

tree.column("ID", width=50, anchor='center')
tree.column("Nome", width=200, anchor='w')
tree.column("Idade", width=100, anchor='center')
tree.column("Email", width=200, anchor='w')
tree.column("Telefone", width=150, anchor='center')

tree.bind("<ButtonRelease-1>", selecionar_item)

carregar_dados()





janela.mainloop()



