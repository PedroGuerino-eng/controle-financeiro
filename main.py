import os
import sqlite3
from datetime import datetime
from typing import List, Tuple, Optional
import pandas as pd
import tkinter as tk
from tkinter import messagebox

# =========================
# Banco de dados (SQLite)
# =========================

DB_NAME = "financeiro.db"

def conectar():
    return sqlite3.connect(DB_NAME)

def criar_tabela():
    with conectar() as conn:
        cur = conn.cursor()
        cur.execute(
            """
            CREATE TABLE IF NOT EXISTS despesas (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                descricao TEXT NOT NULL,
                valor REAL NOT NULL,
                data TEXT NOT NULL
            )
            """
        )
        cur.execute(
            """
            CREATE TABLE IF NOT EXISTS receitas (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                descricao TEXT NOT NULL,
                valor REAL NOT NULL,
                data TEXT NOT NULL
            )
            """
        )
        conn.commit()

# =========================
# Funções do Menu (CRUD e Relatórios)
# =========================

def parse_data_ddmmaaaa(data_str: str) -> str:
    try:
        dt = datetime.strptime(data_str, "%d/%m/%Y")
        return dt.strftime("%Y-%m-%d")
    except ValueError:
        raise ValueError("Data inválida. Use o formato dd/mm/aaaa (ex.: 25/08/2025).")

def data_iso_para_br(data_iso: str) -> str:
    try:
        return datetime.strptime(data_iso, "%Y-%m-%d").strftime("%d/%m/%Y")
    except Exception:
        return data_iso

def adicionar_transacao(tipo: str, descricao: str, valor: float, data_ddmmaa: str) -> None:
    if not descricao or valor is None:
        messagebox.showerror("Erro", "⚠️ Preencha descrição e valor.")
        return
    try:
        data_iso = parse_data_ddmmaaaa(data_ddmmaa)
        with conectar() as conn:
            cur = conn.cursor()
            tabela = "despesas" if tipo == "despesa" else "receitas"
            cur.execute(
                f"INSERT INTO {tabela} (descricao, valor, data) VALUES (?, ?, ?)",
                (descricao.strip(), float(valor), data_iso),
            )
            conn.commit()
        if tipo == "despesa":
            messagebox.showinfo("Sucesso", "✅ Despesa adicionada com sucesso!")
        else:
            messagebox.showinfo("Sucesso", "💰 Receita adicionada com sucesso!")
    except ValueError as e:
        messagebox.showerror("Erro", f"⚠️ {e}")
    except Exception as e:
        messagebox.showerror("Erro", f"❌ Erro ao adicionar transação: {e}")

def remover_transacao(tipo: str, id_transacao: int) -> bool:
    with conectar() as conn:
        cur = conn.cursor()
        tabela = "despesas" if tipo == "despesa" else "receitas"
        cur.execute(f"DELETE FROM {tabela} WHERE id = ?", (id_transacao,))
        conn.commit()
        return cur.rowcount > 0

def listar_transacoes() -> List[Tuple]:
    with conectar() as conn:
        cur = conn.cursor()
        cur.execute("SELECT id, descricao, valor, data, 'despesa' as tipo FROM despesas UNION ALL SELECT id, descricao, valor, data, 'receita' as tipo FROM receitas ORDER BY data DESC")
        rows = cur.fetchall()
    return rows

def calcular_saldo() -> float:
    with conectar() as conn:
        cur = conn.cursor()
        cur.execute("SELECT SUM(valor) FROM receitas")
        total_receitas = cur.fetchone()[0] or 0.0
        cur.execute("SELECT SUM(valor) FROM despesas")
        total_despesas = cur.fetchone()[0] or 0.0
    return total_receitas - total_despesas

# =========================
# Funções de Relatórios
# =========================

def obter_df_transacoes() -> Optional[pd.DataFrame]:
    with conectar() as conn:
        df_despesas = pd.read_sql_query("SELECT id, descricao, valor, data, 'Despesa' as Tipo FROM despesas", conn)
        df_receitas = pd.read_sql_query("SELECT id, descricao, valor, data, 'Receita' as Tipo FROM receitas", conn)
    if df_despesas.empty and df_receitas.empty:
        return None
    
    df = pd.concat([df_despesas, df_receitas])
    df["Data"] = pd.to_datetime(df["data"], format="%Y-%m-%d", errors="coerce")
    df.drop(columns=["data"], inplace=True)
    df.rename(columns={"id": "ID", "descricao": "Descrição", "valor": "Valor"}, inplace=True)
    df = df[["ID", "Descrição", "Valor", "Data", "Tipo"]].sort_values(by="Data", ascending=False)
    return df

def exportar_relatorios():
    df_transacoes = obter_df_transacoes()
    if df_transacoes is None or df_transacoes.empty:
        messagebox.showinfo("Aviso", "⚠️ Não há dados para exportar.")
        return

    df_despesas = df_transacoes[df_transacoes['Tipo'] == 'Despesa'].drop(columns=['Tipo'])
    df_receitas = df_transacoes[df_transacoes['Tipo'] == 'Receita'].drop(columns=['Tipo'])

    caminho_xlsx = "relatorio.xlsx"
    with pd.ExcelWriter(caminho_xlsx, engine="xlsxwriter", datetime_format="dd/mm/yyyy") as writer:
        
        # Formatos de célula
        fmt_header = writer.book.add_format({"bold": True, "bg_color": "#D9E1F2", "border": 1})
        fmt_money_despesa = writer.book.add_format({"font_color": "red", "num_format": u'R$ #,##0.00', "border": 1})
        fmt_money_receita = writer.book.add_format({"font_color": "green", "num_format": u'R$ #,##0.00', "border": 1})
        fmt_date = writer.book.add_format({"num_format": "dd/mm/yyyy", "border": 1})
        fmt_text = writer.book.add_format({"border": 1})
        fmt_total_saldo = writer.book.add_format({"num_format": u'R$ #,##0.00', "bold": True, "border": 1})
        
        # Aba de Despesas
        sheet_name_despesas = "Despesas"
        if not df_despesas.empty:
            df_despesas.to_excel(writer, sheet_name=sheet_name_despesas, index=False)
            ws_despesas = writer.sheets[sheet_name_despesas]
            
            for col_idx, col_name in enumerate(df_despesas.columns):
                max_len = max([len(str(col_name))] + [len(str(x)) if not pd.isna(x) else 0 for x in df_despesas[col_name].astype(str).tolist()])
                # Ajustado o limite de largura da coluna de 50 para 70
                ws_despesas.set_column(col_idx, col_idx, min(max_len + 2, 70))
            
            ws_despesas.set_row(0, None, fmt_header)
            ws_despesas.set_column(0, 0, None, fmt_text)
            ws_despesas.set_column(1, 1, None, fmt_text)
            ws_despesas.set_column(2, 2, None, fmt_money_despesa)
            ws_despesas.set_column(3, 3, None, fmt_date)

        # Aba de Receitas
        sheet_name_receitas = "Receitas"
        if not df_receitas.empty:
            df_receitas.to_excel(writer, sheet_name=sheet_name_receitas, index=False)
            ws_receitas = writer.sheets[sheet_name_receitas]
            
            for col_idx, col_name in enumerate(df_receitas.columns):
                max_len = max([len(str(col_name))] + [len(str(x)) if not pd.isna(x) else 0 for x in df_receitas[col_name].astype(str).tolist()])
                # Ajustado o limite de largura da coluna de 50 para 70
                ws_receitas.set_column(col_idx, col_idx, min(max_len + 2, 70))
            
            ws_receitas.set_row(0, None, fmt_header)
            ws_receitas.set_column(0, 0, None, fmt_text)
            ws_receitas.set_column(1, 1, None, fmt_text)
            ws_receitas.set_column(2, 2, None, fmt_money_receita)
            ws_receitas.set_column(3, 3, None, fmt_date)

        # Aba de Resumo Geral
        df_resumo = df_transacoes.groupby("Tipo")["Valor"].sum().reset_index()
        resumo_sheet = "Resumo Geral"
        df_resumo.to_excel(writer, sheet_name=resumo_sheet, index=False)
        ws_resumo = writer.sheets[resumo_sheet]
        
        ws_resumo.write(0, 0, "Tipo", fmt_header)
        ws_resumo.write(0, 1, "Valor", fmt_header)

        for idx, row in df_resumo.iterrows():
            row_num = idx + 1
            ws_resumo.write(row_num, 0, row['Tipo'], fmt_text)
            if row['Tipo'] == 'Despesa':
                ws_resumo.write(row_num, 1, row['Valor'], fmt_money_despesa)
            else:
                ws_resumo.write(row_num, 1, row['Valor'], fmt_money_receita)
        
        ws_resumo.write(len(df_resumo) + 1, 0, "Saldo Total", fmt_header)
        ws_resumo.write(len(df_resumo) + 1, 1, calcular_saldo(), fmt_total_saldo)
        
        ws_resumo.set_column(0, 0, 15)
        ws_resumo.set_column(1, 1, 15)

    messagebox.showinfo("Sucesso", f"✅ Relatório Excel gerado:\n- {os.path.abspath('relatorio.xlsx')}")

# =========================
# Funções da Interface Gráfica
# =========================

def atualizar_tela():
    saldo_total = calcular_saldo()
    label_saldo.config(text=f"Saldo Atual: R$ {saldo_total:,.2f}".replace(",", "X").replace(".", ",").replace("X", "."))

    listbox_transacoes.delete(0, tk.END)
    transacoes = listar_transacoes()
    if not transacoes:
        listbox_transacoes.insert(tk.END, "Nenhuma transação cadastrada.")
    else:
        for t in transacoes:
            id, descricao, valor, data, tipo = t
            prefixo = "💰" if tipo == "receita" else "❌"
            item_formatado = f"{prefixo} ID: {id} | {data_iso_para_br(data)} | {tipo.upper()} | {descricao} | R$ {valor:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
            listbox_transacoes.insert(tk.END, item_formatado)
            
def adicionar_despesa_gui():
    descricao = entry_despesa_desc.get()
    valor_str = entry_despesa_valor.get().replace(",", ".")
    data_str = entry_despesa_data.get()

    if not descricao or not valor_str or not data_str:
        messagebox.showerror("Erro", "Por favor, preencha todos os campos da despesa.")
        return

    try:
        valor = float(valor_str)
        adicionar_transacao("despesa", descricao, valor, data_str)
        entry_despesa_desc.delete(0, tk.END)
        entry_despesa_valor.delete(0, tk.END)
        entry_despesa_data.delete(0, tk.END)
        atualizar_tela()
    except ValueError:
        messagebox.showerror("Erro", "Valor deve ser um número válido.")

def adicionar_receita_gui():
    descricao = entry_receita_desc.get()
    valor_str = entry_receita_valor.get().replace(",", ".")
    data_str = entry_receita_data.get()

    if not descricao or not valor_str or not data_str:
        messagebox.showerror("Erro", "Por favor, preencha todos os campos da receita.")
        return

    try:
        valor = float(valor_str)
        adicionar_transacao("receita", descricao, valor, data_str)
        entry_receita_desc.delete(0, tk.END)
        entry_receita_valor.delete(0, tk.END)
        entry_receita_data.delete(0, tk.END)
        atualizar_tela()
    except ValueError:
        messagebox.showerror("Erro", "Valor deve ser um número válido.")

def remover_transacao_gui():
    id_str = entry_remover.get()
    tipo_remocao = tipo_remocao_var.get()

    if not id_str or not tipo_remocao:
        messagebox.showerror("Erro", "Selecione o tipo e digite o ID para remover.")
        return

    try:
        id_transacao = int(id_str)
        if remover_transacao(tipo_remocao, id_transacao):
            messagebox.showinfo("Sucesso", f"🗑️ {tipo_remocao.capitalize()} removida com sucesso!")
            atualizar_tela()
        else:
            messagebox.showerror("Erro", "⚠️ ID não encontrado ou tipo incorreto.")
    except ValueError:
        messagebox.showerror("Erro", "ID inválido. Por favor, digite um número inteiro.")
    finally:
        entry_remover.delete(0, tk.END)

def exportar_relatorios_gui():
    try:
        exportar_relatorios()
    except Exception as e:
        messagebox.showerror("Erro", f"❌ Erro ao gerar relatórios: {e}")

# =========================
# Interface Gráfica (Tkinter)
# =========================

def iniciar_gui():
    global entry_despesa_desc, entry_despesa_valor, entry_despesa_data
    global entry_receita_desc, entry_receita_valor, entry_receita_data
    global entry_remover, tipo_remocao_var, listbox_transacoes, label_saldo

    janela = tk.Tk()
    janela.title("Sistema de Controle Financeiro")
    
    main_frame = tk.Frame(janela, padx=10, pady=10)
    main_frame.pack(fill=tk.BOTH, expand=True)

    frame_despesas = tk.Frame(main_frame, borderwidth=2, relief="groove")
    frame_despesas.pack(side=tk.LEFT, fill=tk.Y, padx=10, pady=10)

    frame_receitas = tk.Frame(main_frame, borderwidth=2, relief="groove")
    frame_receitas.pack(side=tk.LEFT, fill=tk.Y, padx=10, pady=10)

    tk.Label(frame_despesas, text="Adicionar Despesa", font=("Helvetica", 14, "bold")).pack(pady=5)
    tk.Label(frame_despesas, text="Descrição:").pack()
    entry_despesa_desc = tk.Entry(frame_despesas, width=30)
    entry_despesa_desc.pack()
    tk.Label(frame_despesas, text="Valor (R$):").pack()
    entry_despesa_valor = tk.Entry(frame_despesas, width=30)
    entry_despesa_valor.pack()
    tk.Label(frame_despesas, text="Data (dd/mm/aaaa):").pack()
    entry_despesa_data = tk.Entry(frame_despesas, width=30)
    entry_despesa_data.pack()
    tk.Button(frame_despesas, text="Adicionar Despesa", command=adicionar_despesa_gui).pack(pady=10)

    tk.Label(frame_receitas, text="Adicionar Receita", font=("Helvetica", 14, "bold")).pack(pady=5)
    tk.Label(frame_receitas, text="Descrição:").pack()
    entry_receita_desc = tk.Entry(frame_receitas, width=30)
    entry_receita_desc.pack()
    tk.Label(frame_receitas, text="Valor (R$):").pack()
    entry_receita_valor = tk.Entry(frame_receitas, width=30)
    entry_receita_valor.pack()
    tk.Label(frame_receitas, text="Data (dd/mm/aaaa):").pack()
    entry_receita_data = tk.Entry(frame_receitas, width=30)
    entry_receita_data.pack()
    tk.Button(frame_receitas, text="Adicionar Receita", command=adicionar_receita_gui).pack(pady=10)
    
    frame_exibicao = tk.Frame(main_frame)
    frame_exibicao.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=10, pady=10)
    
    frame_saldo_botoes = tk.Frame(frame_exibicao)
    frame_saldo_botoes.pack(pady=10)
    label_saldo = tk.Label(frame_saldo_botoes, text="Saldo Atual: R$ 0,00", font=("Helvetica", 16, "bold"), fg="blue")
    label_saldo.pack(side=tk.LEFT, padx=20)
    tk.Button(frame_saldo_botoes, text="Gerar Relatório Excel", command=exportar_relatorios_gui).pack(side=tk.LEFT, padx=20)
    
    frame_remocao = tk.Frame(frame_exibicao)
    frame_remocao.pack(pady=10)
    tk.Label(frame_remocao, text="Remover por ID:").pack(side=tk.LEFT)
    tipo_remocao_var = tk.StringVar(value="despesa")
    tk.Radiobutton(frame_remocao, text="Despesa", variable=tipo_remocao_var, value="despesa").pack(side=tk.LEFT)
    tk.Radiobutton(frame_remocao, text="Receita", variable=tipo_remocao_var, value="receita").pack(side=tk.LEFT)
    entry_remover = tk.Entry(frame_remocao, width=10)
    entry_remover.pack(side=tk.LEFT, padx=5)
    tk.Button(frame_remocao, text="Remover", command=remover_transacao_gui).pack(side=tk.LEFT)
    
    listbox_transacoes = tk.Listbox(frame_exibicao, width=100, height=25)
    listbox_transacoes.pack(pady=5, fill=tk.BOTH, expand=True)

    atualizar_tela()
    janela.mainloop()

# =========================
# Iniciar o programa
# =========================

if __name__ == "__main__":
    criar_tabela()
    iniciar_gui()
    