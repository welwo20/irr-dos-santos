import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from tkinter import Button, Frame
import pandas as pd
from datetime import datetime, timedelta
from ttkthemes import ThemedTk
import pywhatkit as kit

class relatorios:
    @staticmethod
    def calcular_previsao_media(df):
        if "Cliente" not in df.columns or "Data" not in df.columns:
            messagebox.showwarning("Erro", "A planilha precisa ter as colunas 'Cliente' e 'Data'.")
            return pd.DataFrame()

        df["Data"] = pd.to_datetime(df["Data"], errors="coerce", dayfirst=True)
        previsoes = []

        for cliente, dados in df.groupby("Cliente"):
            dados = dados.sort_values("Data")

            if len(dados) < 2:
                continue

            datas = dados["Data"].tolist()
            intervalos = []

            for i in range(1, len(datas)):
                dias = (datas[i] - datas[i - 1]).days
                intervalos.append(dias)

            media_dias = round(sum(intervalos) / len(intervalos))
            ultima_compra = dados["Data"].max()
            previsao = ultima_compra + timedelta(days=media_dias)

            previsoes.append({
                "Cliente": cliente,
                "Telefone": dados["Telefone"].iloc[-1] if "Telefone" in dados else "",
                "Previsão de Vencimento": previsao.strftime("%d/%m/%Y")
            })

        return pd.DataFrame(previsoes)
   
    @staticmethod
    def filtrar_previsao_semanal(df_prev):
        if df_prev is None or df_prev.empty:
            return pd.DataFrame()

        df = df_prev.copy()
        df["DataPrev_dt"] = pd.to_datetime(df["Previsão de Vencimento"], format="%d/%m/%Y", errors="coerce").dt.date

        hoje_date = datetime.today().date()
        limite_date = (datetime.today() + timedelta(days=7)).date()

        df_semana = df[(df["DataPrev_dt"] >= hoje_date) & (df["DataPrev_dt"] <= limite_date)].copy()
        df_semana.drop(columns=["DataPrev_dt"], inplace=True)
        return df_semana


    @staticmethod
    def gerar_relatorio_mensal(df, data_inicio, data_fim):
        """
        Gera um DataFrame agrupado por Cliente e Mes/Ano.
        Retorna df_mensal ou df vazio.
        """

        if df is None or df.empty:
            return pd.DataFrame()

        try:
            d_inicio = datetime.strptime(data_inicio, "%d/%m/%Y")
            d_fim = datetime.strptime(data_fim, "%d/%m/%Y") + timedelta(hours=23, minutes=59)
        except:
            messagebox.showerror("Erro", "Datas inválidas. Use DD/MM/AAAA.")
            return pd.DataFrame()

        df = df.copy()

        # --- Filtrar período ---
        df = df[(df["Data"] >= d_inicio) & (df["Data"] <= d_fim)]
        if df.empty:
            return pd.DataFrame()

        # --- Criar coluna Mês/Ano ---
        df["MesAno"] = df["Data"].dt.strftime("%m/%Y")

        # --- Agrupar por cliente + mês ---
        tabela = (
            df.groupby(["Cliente", "MesAno"])
            .agg(Qtd=("quantidade", "sum"))
            .reset_index()
        )

        # --- Ordenar por mês real ---
        tabela["Mes_Aux"] = tabela["MesAno"].apply(lambda x: datetime.strptime(x, "%m/%Y"))
        tabela = tabela.sort_values(["Cliente", "Mes_Aux"])
        tabela = tabela.drop(columns=["Mes_Aux"])

        return tabela


    @staticmethod
    def exportar_relatorio_mensal(df_mensal, caminho):
        """
        Exporta o relatório mensal para Excel.
        """

        try:
            df_mensal.to_excel(caminho, index=False)
            messagebox.showinfo("Sucesso", "Relatório mensal exportado com sucesso!")
        except Exception as e:
            messagebox.showerror("Erro ao Exportar", f"Erro: {e}")


class AplicativoGas:
    def __init__(self):
        self.janela = ThemedTk(theme="clam")
        self.janela.title("Controle de Gás - IRR DOS SANTOS")
        self.janela.geometry("1150x600")
        self.janela.configure(background="#f5f5f5")
        self.df = None

        self.frame_topo()
        self.botoes_superior()
        self.tela_inicial()

        self.janela.mainloop()

    def frame_topo(self):
        self.header = Frame(self.janela, height=80, bg="#c60000")
        self.header.pack(side="top", fill="x")
        for i in range(8):  
            self.header.grid_columnconfigure(i, weight=1)

    def botoes_superior(self):
        btn_estilo = {
            "bd": 0,
            "relief": "flat",
            "bg": "#c60000",
            "fg": "#ffffff",
            "activebackground": "#9b0000",
            "activeforeground": "#ffffff",
            "font": ("Segoe UI", 12, "bold"),
            "cursor": "hand2",
            "height": 2
        }

        self.btn_importar = Button(self.header, text="Importar Dados", command=self.importar_dados, **btn_estilo)
        self.btn_previsao = Button(self.header, text="Previsão da Semana", command=self.previsao_semanal, **btn_estilo)
        self.btn_exportar = Button(self.header, text="Exportar Previsão", command=self.exportar_previsao, **btn_estilo)
        self.btn_historico = Button(self.header, text="Histórico Cliente", command=self.historico_cliente, **btn_estilo)
        self.btn_relatorio = Button(self.header, text="vendas por periodo", command=self.relatorio_periodo, **btn_estilo)
        self.btn_adicionar = Button(self.header, text="Adicionar Venda", command=self.adicionar_venda, **btn_estilo)
        self.btn_criar = Button(self.header, text="Criar Planilha", command=self.criar_planilha_base, **btn_estilo)
        
        self.btn_importar.grid(row=0, column=0, sticky="nsew")
        self.btn_previsao.grid(row=0, column=1, sticky="nsew")
        self.btn_exportar.grid(row=0, column=2, sticky="nsew")
        self.btn_historico.grid(row=0, column=3, sticky="nsew")
        self.btn_relatorio.grid(row=0, column=4, sticky="nsew")
        self.btn_adicionar.grid(row=0, column=5, sticky="nsew")
        self.btn_criar.grid(row=0, column=6, sticky="nsew")

    def tela_inicial(self):
        colunas = ("Cliente", "Telefone", "Previsão de Vencimento")

        self.tree = ttk.Treeview(self.janela, columns=colunas, show="headings")

        self.tree.heading("Cliente", text="Cliente")
        self.tree.heading("Telefone", text="Telefone")
        self.tree.heading("Previsão de Vencimento", text="Previsão de Vencimento")

        self.tree.column("Cliente", width=300, anchor="center")
        self.tree.column("Telefone", width=150, anchor="center")
        self.tree.column("Previsão de Vencimento", width=200, anchor="center")

        self.tree.pack(fill="both", expand=True, pady=10, padx=10)

  
    def importar_dados(self):
        caminho = filedialog.askopenfilename(
            title="Selecione a planilha de vendas",
            filetypes=[
                ("Planilhas Excel", "*.xlsx *.xls"),
                ("Arquivos CSV", "*.csv"),
                ("Todos os arquivos", "*.*")
            ]
        )

        if not caminho:
            return

        try:
            if caminho.lower().endswith(".csv"):
                self.df = pd.read_csv(caminho)
            else:
                self.df = pd.read_excel(caminho)

            
            self.caminho_arquivo = caminho

            if "Data" in self.df.columns:
                self.df["Data"] = pd.to_datetime(self.df["Data"], errors="coerce", dayfirst=True)

            self.df_prev = relatorios.calcular_previsao_media(self.df)

            messagebox.showinfo("Sucesso", "Dados importados e previsões calculadas!")
            self.atualizar_tabela(self.df_prev)

        except Exception as e:
            messagebox.showerror("Erro", f"Erro ao importar:\n\n{e}")


    def atualizar_tabela(self, df_mostrar=None):
        for item in self.tree.get_children():
            self.tree.delete(item)

        if df_mostrar is None:
            return

        for _, row in df_mostrar.iterrows():
            cliente = row.get("Cliente", "")
            telefone = row.get("Telefone", "")
            previsao = row.get("Previsão de Vencimento", "")
            self.tree.insert("", "end", values=(cliente, telefone, previsao))

    def previsao_semanal(self):
        if not hasattr(self, "df_prev") or self.df_prev is None or self.df_prev.empty:
            messagebox.showwarning("Aviso", "Importe os dados antes de ver a previsão da semana.")
            return

        df_semana = relatorios.filtrar_previsao_semanal(self.df_prev)

        pop = tk.Toplevel(self.janela)
        pop.title("Previsão da Semana")
        pop.geometry("800x800")

        treeview = ttk.Treeview(pop, columns=("Cliente", "Telefone", "Previsão de Vencimento"), show='headings')
        treeview.heading("Cliente", text="Cliente")
        treeview.heading("Telefone", text="Telefone")
        treeview.heading("Previsão de Vencimento", text="Previsão de Vencimento")
        treeview.pack(fill="both", expand=True, pady=10)

        for _, row in df_semana.iterrows():
            treeview.insert("", "end", values=(row["Cliente"], row["Telefone"], row["Previsão de Vencimento"]))

        if df_semana.empty:
            messagebox.showinfo("Informação", "Nenhum cliente com previsão de vencimento nesta semana.")
            return

        
        btn_whats = tk.Button(
            pop,
            text="Enviar WhatsApp",
            bg="#c60000",
            fg="white",
            font=("Segoe UI", 12, "bold"),
            command=self.enviar_mensagens_semanais
        )
        btn_whats.pack(pady=15)



    def enviar_mensagens_semanais(self):
        if not hasattr(self, "df_prev") or self.df_prev is None or self.df_prev.empty:
            messagebox.showwarning("Aviso", "Importe os dados antes de enviar mensagens.")
            return

        df_semana = relatorios.filtrar_previsao_semanal(self.df_prev)

        if df_semana.empty:
            messagebox.showinfo("Informação", "Nenhum cliente vence nesta semana.")
            return

        enviados = 0
        pulados = 0
        falhas = 0

        for _, row in df_semana.iterrows():
            try:
                cliente = str(row["Cliente"])
                telefone_raw = str(row["Telefone"]).strip()

                        
                telefone = telefone_raw.replace(" ", "").replace("-", "").replace("(", "").replace(")", "")

                
                if telefone == "" or telefone.lower() in ("nan", "none"):
                    print(f"[PULADO] {cliente}: telefone vazio")
                    pulados += 1
                    continue

               
                if not telefone.isdigit():
                    print(f"[PULADO] {cliente}: telefone inválido ({telefone_raw})")
                    pulados += 1
                    continue
           
                if len(telefone) < 10 or len(telefone) > 11:
                    print(f"[PULADO] {cliente}: telefone fora do padrão ({telefone})")
                    pulados += 1
                    continue

                previsao = row["Previsão de Vencimento"]

                mensagem = (
                    f"Olá {cliente}, tudo bem?\n\n"
                    f"Estamos lembrando que seu gás deve vencer em *{previsao}*.\n"
                    f"Se precisar repor, estamos à disposição! 🔥🧯"
                )

                
                kit.sendwhatmsg_instantly(f"+55{telefone}", mensagem, wait_time=10, tab_close=True)
                enviados += 1

            except Exception as e:

                print("Erro ao enviar:", e)
                falhas += 1

        messagebox.showinfo(
            "Envio Concluído",
            f"Mensagens Enviadas: {enviados}\n"
            f"Sem telefone (pulados): {pulados}\n"
            f"Falhas: {falhas}"
        )

    def exportar_previsao(self):
        if not hasattr(self, "df_prev") or self.df_prev is None or self.df_prev.empty:
            messagebox.showwarning("Aviso", "Nenhuma previsão disponível para exportar.")
            return

        caminho = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Arquivo Excel", "*.xlsx")],
            title="Salvar Previsão"
        )

        if not caminho:
            return  

        try:
            
            self.df_prev.to_excel(caminho, index=False)
            messagebox.showinfo("Sucesso", "Previsão exportada com sucesso!")

        except Exception as e:
            messagebox.showerror("Erro", f"Erro ao exportar arquivo:\n\n{e}")


    def filtrar_historico(self, texto, apenas_vencendo, tree, lbl_total):
        if self.df is None:
            return

        texto = texto.strip().lower()

      
        tree.delete(*tree.get_children())

        df = self.df.copy()

        
        if texto != "":
            df = df[df["Cliente"].astype(str).str.lower().str.contains(texto)]

   
        if apenas_vencendo:
            hoje = datetime.today().date()
            limite = hoje + timedelta(days=7)

            clientes_vencendo = []
            for cliente, dados in df.groupby("Cliente"):
                datas = dados["Data"].dropna().sort_values()

                if len(datas) >= 2:
                    intervalos = [(datas.iloc[i] - datas.iloc[i - 1]).days for i in range(1, len(datas))]
                    media = sum(intervalos) / len(intervalos)
                    previsao = datas.iloc[-1].date() + timedelta(days=round(media))

                    if hoje <= previsao <= limite:
                        clientes_vencendo.append(cliente)

            df = df[df["Cliente"].isin(clientes_vencendo)]

        # ----- Ordenar -----
        df = df.sort_values(by="Data", ascending=False)

        # ----- Preencher tabela -----
        total_itens = df["quantidade"].sum() if "quantidade" in df.columns else 0
        lbl_total.config(text=f"Total de Itens Vendidos: {total_itens}")

        for _, row in df.iterrows():
            data_fmt = row["Data"].strftime("%d/%m/%Y") if pd.notnull(row["Data"]) else ""
            tree.insert("", "end", values=(
                row["Cliente"],
                data_fmt,
                row.get("Tipo de Gás", ""),
                row.get("quantidade", "")
            ))

    
    def historico_cliente(self):
        if self.df is None:
            messagebox.showwarning("Aviso", "Importe os dados primeiro.")
            return

        win = tk.Toplevel(self.janela)
        win.title("Histórico de Compras por Cliente")
        win.geometry("700x500")

        frame = tk.Frame(win, padx=10, pady=10)
        frame.pack(fill="both", expand=True)

        # ----- Campo de busca -----
        filtro_frame = tk.Frame(frame)
        filtro_frame.pack(fill="x")

        tk.Label(filtro_frame, text="Buscar Cliente:").pack(side="left")
        entrada_busca = tk.Entry(filtro_frame, width=30)
        entrada_busca.pack(side="left", padx=5)

        usar_vencimento = tk.BooleanVar()
        check = tk.Checkbutton(filtro_frame, text="Apenas vencendo na semana", variable=usar_vencimento)
        check.pack(side="left", padx=5)

        
        colunas = ("Cliente", "Data", "Produto", "Qtd")
        tree = ttk.Treeview(frame, columns=colunas, show="headings")

        for col in colunas:
            tree.heading(col, text=col)
            tree.column(col, anchor="center", width=150)

        tree.pack(fill="both", expand=True, pady=10)

        lbl_total = tk.Label(frame, text="Total de Itens Vendidos: 0", font=("Segoe UI", 12, "bold"))
        lbl_total.pack(pady=5)

        
        entrada_busca.bind("<KeyRelease>", lambda event: self.filtrar_historico(entrada_busca.get(), usar_vencimento.get(), tree, lbl_total))
        check.config(command=lambda: self.filtrar_historico(entrada_busca.get(), usar_vencimento.get(), tree, lbl_total))

        
        self.filtrar_historico("", False, tree, lbl_total)


    def relatorio_periodo(self):
        if self.df is None:
            messagebox.showwarning("Aviso", "Importe os dados primeiro.")
            return

        win = tk.Toplevel(self.janela)
        win.title("Relatório por período")
        win.geometry("900x600")

        frame = tk.Frame(win, padx=10, pady=10)
        frame.pack(fill="both", expand=True)

        filtro = tk.Frame(frame)
        filtro.pack(fill="x")

        tk.Label(filtro, text="Início:").pack(side="left")
        entrada_inicio = tk.Entry(filtro, width=12)
        entrada_inicio.pack(side="left", padx=5)

        tk.Label(filtro, text="Fim:").pack(side="left")
        entrada_fim = tk.Entry(filtro, width=12)
        entrada_fim.pack(side="left", padx=5)

        entrada_inicio.insert(0, self.df["Data"].min().strftime("%d/%m/%Y"))
        entrada_fim.insert(0, self.df["Data"].max().strftime("%d/%m/%Y"))

        colunas = ("Cliente", "Mes/Ano", "Qtd")
        tree = ttk.Treeview(frame, columns=colunas, show="headings")

        for col in colunas:
            tree.heading(col, text=col)
            tree.column(col, width=180, anchor="center")

        tree.pack(fill="both", expand=True, pady=10)

        self.lbl_total_mensal = tk.Label(frame, text="Total Geral: 0", font=("Segoe UI", 12, "bold"))
        self.lbl_total_mensal.pack()

        def exportar():
            caminho = filedialog.asksaveasfilename(
                defaultextension=".xlsx",
                initialfile="relatorio_mensal.xlsx",
                filetypes=[("Excel", "*.xlsx")]
            )

            if caminho:
                relatorios.exportar_relatorio_mensal(self.df_mensal, caminho)

        btn_exportar = tk.Button(frame, text="Exportar", command=exportar)
        btn_exportar.pack(pady=5)

        def gerar():
            df_mensal = relatorios.gerar_relatorio_mensal(
                self.df,
                entrada_inicio.get(),
                entrada_fim.get()
            )

            self.df_mensal = df_mensal

            tree.delete(*tree.get_children())

            if df_mensal.empty:
                self.lbl_total_mensal.config(text="Total Geral: 0")
                return

            total = df_mensal["Qtd"].sum()
            self.lbl_total_mensal.config(text=f"Total Geral: {total}")

            for _, row in df_mensal.iterrows():
                tree.insert("", "end", values=(row["Cliente"], row["MesAno"], row["Qtd"]))

        tk.Button(filtro, text="Gerar Relatório", command=gerar).pack(side="left", padx=10)

        gerar()  

    @staticmethod
    def registrar_venda(df, nova_linha):
        """
        Recebe o DataFrame original e um dicionário contendo a nova venda.
        Retorna o DataFrame atualizado com a nova linha adicionada.
        """

        try:
            nova_df = pd.DataFrame([nova_linha])
            df_atualizado = pd.concat([df, nova_df], ignore_index=True)
            return df_atualizado

        except Exception as e:
            messagebox.showerror("Erro ao registrar venda", f"{e}")
            return df

    def adicionar_venda(self):
        if self.df is None:
            messagebox.showwarning("Aviso", "Importe os dados antes de adicionar vendas.")
            return

        win = tk.Toplevel(self.janela)
        win.title("Adicionar Venda")
        win.geometry("420x420")

        frame = tk.Frame(win, padx=10, pady=10)
        frame.pack(fill="both", expand=True)

        # ---- CAMPO CLIENTE ----
        tk.Label(frame, text="Cliente:").grid(row=0, column=0, sticky="w", pady=5)
        lista_clientes = sorted(self.df["Cliente"].astype(str).unique())
        cliente_box = ttk.Combobox(frame, values=lista_clientes, width=30)
        cliente_box.grid(row=0, column=1, pady=5)

        # ---- TELEFONE ----
        tk.Label(frame, text="Telefone:").grid(row=1, column=0, sticky="w", pady=5)
        tel_entry = tk.Entry(frame, width=20)
        tel_entry.grid(row=1, column=1, pady=5)

        def preencher_telefone(event=None):
            cli = cliente_box.get()
            if cli == "":
                return
            dados = self.df[self.df["Cliente"] == cli]
            tel = dados["Telefone"].dropna().astype(str).str.strip()
            if not tel.empty:
                tel_entry.delete(0, tk.END)
                tel_entry.insert(0, tel.iloc[-1])

        cliente_box.bind("<<ComboboxSelected>>", preencher_telefone)

        tk.Label(frame, text="Data:").grid(row=2, column=0, sticky="w", pady=5)
        data_entry = tk.Entry(frame, width=20)
        data_entry.grid(row=2, column=1, pady=5)
        data_entry.insert(0, datetime.now().strftime("%d/%m/%Y"))

        # ---- PRODUTO ----
        tk.Label(frame, text="Produto:").grid(row=3, column=0, sticky="w", pady=5)
        produtos = ["Gás P13", "Gás P20", "Carvão", "Água"]
        produto_box = ttk.Combobox(frame, values=produtos, width=20)
        produto_box.grid(row=3, column=1, pady=5)

        # ---- QUANTIDADE ----
        tk.Label(frame, text="Quantidade:").grid(row=4, column=0, sticky="w", pady=5)
        qtd_var = tk.IntVar(value=1)
        qtd_entry = tk.Spinbox(frame, from_=1, to=99, textvariable=qtd_var, width=5)
        qtd_entry.grid(row=4, column=1, sticky="w", pady=5)

        # ---- VALORES ----
        tk.Label(frame, text="Valor Unitário (R$):").grid(row=5, column=0, sticky="w", pady=5)
        valor_unit = tk.Entry(frame, width=10)
        valor_unit.grid(row=5, column=1, pady=5)

        tk.Label(frame, text="Valor Total (R$):").grid(row=6, column=0, sticky="w", pady=5)
        valor_total = tk.Entry(frame, width=10, state="readonly")
        valor_total.grid(row=6, column=1, pady=5)

        def atualizar_total(*args):
            try:
                q = qtd_var.get()
                v = float(valor_unit.get())
                valor_total.config(state="normal")
                valor_total.delete(0, tk.END)
                valor_total.insert(0, f"{q * v:.2f}")
                valor_total.config(state="readonly")
            except:
                pass

        valor_unit.bind("<KeyRelease>", atualizar_total)
        qtd_entry.config(command=atualizar_total)

        # ---- BOTÃO SALVAR ----
        def salvar_venda():
            try:
                nova_linha = {
                    "Data": pd.to_datetime(data_entry.get(), dayfirst=True),
                    "Cliente": cliente_box.get(),
                    "Telefone": tel_entry.get(),
                    "Tipo de Gás": produto_box.get(),
                    "quantidade": int(qtd_var.get()),
                    "Valor Unitario": float(valor_unit.get()),
                    "Valor Total": float(valor_total.get()),
                    "Observações": ""
                }

                   
                self.df = pd.concat([self.df, pd.DataFrame([nova_linha])], ignore_index=True)

                try:
                    if self.caminho_arquivo.lower().endswith(".csv"):
                        self.df.to_csv(self.caminho_arquivo, index=False)
                    else:
                        self.df.to_excel(self.caminho_arquivo, index=False)
                except Exception as e:
                    messagebox.showerror("Erro ao salvar na planilha", f"Ocorreu um erro:\n{e}")

                
                self.df_prev = relatorios.calcular_previsao_media(self.df)

              
                self.atualizar_tabela(self.df_prev)

                messagebox.showinfo("Sucesso", "Venda registrada e salva na planilha!")
                win.destroy()

            except Exception as e:
                messagebox.showerror("Erro", f"Falha ao salvar venda:\n{e}")

        tk.Button(frame, text="Salvar Venda", command=salvar_venda,
                bg="#c60000", fg="white", font=("Segoe UI", 11, "bold")).grid(row=7, column=0, columnspan=2, pady=20)
        



    def criar_planilha_base(self):
        caminho = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Arquivo Excel", "*.xlsx")],
            title="Salvar nova planilha de vendas"
        )

        if not caminho:
            return

        # Estrutura básica da planilha
        df_base = pd.DataFrame({
            "Data": [],
            "Cliente": [],
            "Telefone": [],
            "Tipo de Gás": [],
            "quantidade": [],
            "Valor Unitario": [],
            "Valor Total": [],
            "Observações": []
        })

        try:
            df_base.to_excel(caminho, index=False)
            messagebox.showinfo("Sucesso", "Planilha criada com sucesso!")
        except Exception as e:
            messagebox.showerror("Erro", f"Erro ao criar a planilha:\n{e}")




AplicativoGas()
