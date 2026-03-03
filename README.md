# ==============================================================================
# ETAPA 1: IMPORTAÇÕES E CONFIGURAÇÕES VISUAIS DE ALTO NÍVEL
# ==============================================================================

# Importa a biblioteca base de interface gráfica do Python (Tkinter). 'tk' é o apelido que usaremos para chamá-la.
import tkinter as tk

# Importa ferramentas extras do Tkinter:
# ttk: Traz botões e caixas com design mais moderno.
# messagebox: Cria janelas pop-up de aviso (ex: "Sucesso!", "Erro!").adicionar_funcionario
# filedialog: Abre a janela do Windows/Mac para procurar ficheiros (ex: fotos).
# simpledialog: Abre uma caixinha pequena para o utilizador digitar algo rápido.
from tkinter import ttk, messagebox, filedialog, simpledialog 

# Importa o SQLite3. É o motor de banco de dados nativo do Python, responsável por guardar tudo sem precisar de internet.
import sqlite3

# Importa a ferramenta de manipulação de datas e horas (necessária para saber o dia de hoje).
from datetime import datetime, timedelta

# Importa a ferramenta para criar ficheiros CSV (que abrem no Excel).
import csv

# Importa o 'shutil', que faz operações de sistema operativo como copiar ficheiros (usado no Backup).
import shutil

# Importa o 'os', que permite ao Python conversar com o sistema operativo (ex: verificar se um ficheiro existe).
import os

# --- VARIÁVEIS DE CORES CORPORATIVAS (CÓDIGOS HEXADECIMAIS) ---
# Justificativa: Centralizar as cores aqui permite mudar o visual de todo o programa alterando apenas uma linha.
COR_FUNDO = "#F7F7F7"        # Fundo geral do programa (Cinza muito claro).
COR_CARD = "#EFEFEF"         # Fundo das caixas e tabelas (Branco puro).
COR_BORDA = "#D1D5DB"        # Linhas de separação e bordas (Cinza médio).
COR_PRIMARIA = "#4B5563"     # Cor de destaque padrão (Cinza chumbo).
COR_SUCESSO = "#059669"      # Cor para botões de salvar e saldos positivos (Verde).
COR_ALERTA = "#D97706"       # Cor para edições e avisos (Laranja/Amarelo).
COR_PERIGO = "#DC2626"       # Cor para deletar coisas e saldos negativos (Vermelho).
COR_TEXTO = "#111827"        # Cor do texto principal (Quase preto).
COR_TEXTO_LEVE = "#6B7280"   # Cor de textos secundários/dicas (Cinza).
COR_AVATAR_BG = "#E0E7FF"    # Fundo do círculo do Avatar sem foto (Azul claro).
COR_AVATAR_FG = "#3730A3"    # Cor da letra dentro do Avatar (Azul escuro).

# --- VARIÁVEIS DE TIPOGRAFIA (FONTES) ---
# Justificativa: Mantém o tamanho e estilo das letras padronizados.
FONTE_TITULO = ("Segoe UI", 14, "bold")      # Fonte grande e em negrito para títulos.
FONTE_SUBTITULO = ("Segoe UI", 11, "bold")   # Fonte média em negrito para subtítulos.
FONTE_NORMAL = ("Segoe UI", 10)              # Fonte padrão para textos comuns.
FONTE_PEQUENA = ("Segoe UI", 9)              # Fonte menor para dicas e legendas.

# --- VARIÁVEIS DE MEMÓRIA DO SISTEMA (GLOBAIS) ---
# Justificativa: O Tkinter precisa associar os nomes que aparecem no ecrã aos IDs numéricos do banco de dados.
mapa_funcionarios = {}       # Dicionário que guarda: {"Nome na Tela": ID_do_Banco}.
lista_ids_registros = []     # Lista que guarda os IDs dos registros de horas que estão visíveis no momento.

def criar_label_entry(pai, texto, combo=False, valores=None): # <-- Adicionamos 'valores=None' aqui
    lbl = tk.Label(pai, text=texto, bg=COR_FUNDO, font=FONTE_NORMAL)
    lbl.pack(anchor="w", pady=(5, 0))
    
    if combo:
        caixa = ttk.Combobox(pai, font=FONTE_NORMAL, state="readonly")
        # Se você passar uma lista de valores, a caixa vai recebê-los!
        if valores:
            caixa['values'] = valores
    else:
        caixa = tk.Entry(pai, font=FONTE_NORMAL)
        
    caixa.pack(fill="x", pady=(0, 5))
    return caixa, lbl

#FUNÇÃO QUE CRIA UMA LABEL E UMA CAIXA DE TEXTO OU COMBOX DE FORMA PADRONIZADA
def criar_label_entry(pai, texto, combo=False, valores=None): # <-- Adicionamos 'valores=None' aqui
    lbl = tk.Label(pai, text=texto, bg=COR_FUNDO, font=FONTE_NORMAL)
    lbl.pack(anchor="w", pady=(5, 0))
    
    if combo:
        caixa = ttk.Combobox(pai, font=FONTE_NORMAL, state="readonly")
        # Se você passar uma lista de valores, a caixa vai recebê-los!
        if valores:
            caixa['values'] = valores
    else:
        caixa = tk.Entry(pai, font=FONTE_NORMAL)
        
    caixa.pack(fill="x", pady=(0, 5))
    return caixa, lbl

#FUNÇÃO QUE VERIFICA SE EXISTE ALGUM PLANTONISTA ATIVO PARA ESTA SEMANA E ATUALIZA O CARD DE STATUS NA ABA 5
def atualizar_plantonista_ativo():
    hoje = datetime.now()
    
    conexao, curs = conectar_db()
    curs.execute("SELECT funcionario_nome, data_inicio, data_fim FROM plantoes")
    todos_plantoes = curs.fetchall()
    conexao.close()
    
    texto_atual = "⚪ Nenhum plantão atribuído para esta semana."
    cor_fundo = "gray"
    
    for nome, d_ini, d_fim in todos_plantoes:
        try:
            # Converte as datas de texto para formato calendário
            dt_inicio = datetime.strptime(d_ini, "%d/%m/%Y")
            # Adiciona 23h59min ao dia final para garantir que conta até o fim do domingo
            dt_fim = datetime.strptime(d_fim, "%d/%m/%Y") + timedelta(days=1, seconds=-1)
            
            if dt_inicio <= hoje <= dt_fim:
                texto_atual = f"🟢 EM PLANTÃO ESTA SEMANA: {nome} (Até {d_fim})"
                cor_fundo = COR_SUCESSO
                break
        except ValueError:
            continue
            
    # Atualiza o Card Cinzento da Aba 5
    lbl_status_plantao.config(text=texto_atual, bg=cor_fundo)

    # ==============================================================================
# FUNÇÃO: abrir_gerador_escala
# OBJETIVO: Abre uma janela sobreposta para o utilizador definir a ordem de 
# até 8 plantonistas e a data da primeira segunda-feira do ciclo.
# OBSERVAÇÃO: Esta função contém uma sub-função (executar_matematica) que faz
# o cálculo real das 52 semanas do ano com base na ordem fornecida.
# ==============================================================================
def abrir_gerador_escala():
    # 1. Cria a janela flutuante
    janela_gerador = tk.Toplevel(janela)
    janela_gerador.title("⚙️ Gerar Escala Anual Automática")
    janela_gerador.geometry("450x550")
    janela_gerador.configure(bg=COR_FUNDO)
    janela_gerador.grab_set() # Foca o rato e o teclado apenas nesta janela
    
    # 2. Cria o campo para digitar a data de início
    tk.Label(janela_gerador, text="Data da 1ª Segunda-feira (DD/MM/AAAA):", bg=COR_FUNDO, font=("Segoe UI", 10, "bold")).pack(pady=(15,5))
    entry_data = tk.Entry(janela_gerador, font=FONTE_NORMAL, justify="center")
    entry_data.pack()
    
    # 3. Cria o título da seção das caixas de seleção
    tk.Label(janela_gerador, text="Defina a Ordem dos Plantonistas:", bg=COR_FUNDO, font=("Segoe UI", 10, "bold")).pack(pady=(20, 10))
    
    # 4. Puxa os nomes dos funcionários do Banco de Dados
    conexao, curs = conectar_db()
    curs.execute("SELECT nome FROM funcionarios")
    nomes_disponiveis = [linha[0] for linha in curs.fetchall()]
    conexao.close()
    
    # 5. Cria 8 caixas de seleção numeradas dinamicamente
    combos_ordem = [] # Lista que vai guardar as 8 caixas de seleção
    for i in range(1, 9):
        frame_linha = tk.Frame(janela_gerador, bg=COR_FUNDO)
        frame_linha.pack(fill="x", padx=40, pady=2)
        
        tk.Label(frame_linha, text=f"{i}º:", bg=COR_FUNDO, font=FONTE_NORMAL, width=3).pack(side="left")
        
        cmb = ttk.Combobox(frame_linha, values=nomes_disponiveis, state="readonly", font=FONTE_NORMAL)
        cmb.pack(side="left", fill="x", expand=True)
        combos_ordem.append(cmb) # Guarda a caixa na lista para usarmos depois
        
    # --------------------------------------------------------------------------
    # SUB-FUNÇÃO: executar_matematica
    # OBJETIVO: Lê os nomes escolhidos, gera as datas de 7 em 7 dias para um 
    # ano completo (52 semanas) e grava os 52 ciclos no banco de dados.
    # --------------------------------------------------------------------------
    def executar_matematica():
        data_texto = entry_data.get()
        
        # A. Validação: Verifica se a data foi digitada corretamente
        try:
            data_inicio = datetime.strptime(data_texto, "%d/%m/%Y")
        except:
            messagebox.showerror("Erro", "Data inválida! Use o formato DD/MM/AAAA", parent=janela_gerador)
            return
            
        # B. Recolhe apenas os nomes que o utilizador efetivamente preencheu nas 8 caixas
        lista_ordem = [cmb.get() for cmb in combos_ordem if cmb.get().strip() != ""]
        
        # Validação: Se não escolheu ninguém, avisa e pára
        if len(lista_ordem) == 0:
            messagebox.showwarning("Aviso", "Selecione pelo menos 1 plantonista!", parent=janela_gerador)
            return
            
        # C. Conecta ao banco de dados para iniciar a gravação
        conexao, curs = conectar_db()
        
        # D. O MOTOR MATEMÁTICO: Loop que roda 52 vezes (52 semanas = 1 ano)
        for semana in range(52):
            # Lógica de rodízio (%): Se tivermos 8 pessoas, na semana 9 ele volta à pessoa do índice 0.
            nome_da_vez = lista_ordem[semana % len(lista_ordem)]
            
            # Calcula a data de início (+7 dias por semana) e fim (+6 dias após o início)
            dia_inicio = data_inicio + timedelta(days=semana * 7)
            dia_fim = dia_inicio + timedelta(days=6)
            
            # Grava este ciclo específico no banco de dados
            curs.execute("INSERT INTO plantoes (funcionario_nome, data_inicio, data_fim) VALUES (?, ?, ?)",
                         (nome_da_vez, dia_inicio.strftime("%d/%m/%Y"), dia_fim.strftime("%d/%m/%Y")))
            
        # E. Salva as mudanças e fecha o banco
        conexao.commit()
        conexao.close()
        
        # F. Dá feedback ao utilizador, fecha a janela pop-up e atualiza a tela principal
        messagebox.showinfo("Sucesso", "Escala rodou perfeitamente para as próximas 52 semanas!", parent=janela_gerador)
        janela_gerador.destroy()
        atualizar_plantonista_ativo()

    # 6. Botão que aciona o motor matemático acima
    tk.Button(janela_gerador, text="🚀 Gerar 1 Ano de Rodízio", bg=COR_PRIMARIA, fg="white", font=FONTE_SUBTITULO, command=executar_matematica, cursor="hand2").pack(pady=20)



# ==============================================================================
# ETAPA 2: LIGAÇÃO E MIGRAÇÃO AUTOMÁTICA DO BANCO DE DADOS
# ==============================================================================

# Função que cria ou conecta ao banco de dados e devolve o acesso.

def conectar_db():

    conn = sqlite3.connect('banco_horas_v5.db')
    cursor = conn.cursor()
    
    # Manda o operário criar a tabela SE NÃO EXISTIR. Adicionada a coluna 'obrigacao_temporal' no final.
    cursor.execute('CREATE TABLE IF NOT EXISTS funcionarios (id INTEGER PRIMARY KEY AUTOINCREMENT, nome TEXT UNIQUE, turno TEXT, telefone TEXT, cpf TEXT, email TEXT, cargo TEXT, foto TEXT, obrigacao_temporal TEXT)')
    
    # Criação da tabela de Plantões
    cursor.execute('''CREATE TABLE IF NOT EXISTS plantoes (id INTEGER PRIMARY KEY AUTOINCREMENT, funcionario_nome TEXT NOT NULL, data_inicio TEXT NOT NULL, data_fim TEXT NOT NULL)''')
    
    # Tenta adicionar as colunas caso o seu banco seja de uma versão mais antiga.
    try: cursor.execute('ALTER TABLE funcionarios ADD COLUMN turno TEXT')
    except sqlite3.OperationalError: pass 
    try: cursor.execute('ALTER TABLE funcionarios ADD COLUMN telefone TEXT')
    except sqlite3.OperationalError: pass 
    try: cursor.execute('ALTER TABLE funcionarios ADD COLUMN cpf TEXT')
    except sqlite3.OperationalError: pass 
    try: cursor.execute('ALTER TABLE funcionarios ADD COLUMN email TEXT')
    except sqlite3.OperationalError: pass 
    try: cursor.execute('ALTER TABLE funcionarios ADD COLUMN cargo TEXT')
    except sqlite3.OperationalError: pass 
    try: cursor.execute('ALTER TABLE funcionarios ADD COLUMN foto TEXT')
    except sqlite3.OperationalError: pass 
    try: cursor.execute('ALTER TABLE funcionarios ADD COLUMN foto TEXT')
    except sqlite3.OperationalError: pass 
    try: cursor.execute('ALTER TABLE funcionarios ADD COLUMN obrigacao_temporal TEXT')
    except sqlite3.OperationalError: pass
    try: cursor.execute('ALTER TABLE funcionarios ADD COLUMN obrigacao_temporal TEXT')
    except sqlite3.OperationalError: pass 

    # Cria a tabela de registros vinculando as horas trabalhadas à pessoa.
    cursor.execute('''CREATE TABLE IF NOT EXISTS registros (
                        id INTEGER PRIMARY KEY AUTOINCREMENT, 
                        funcionario_id INTEGER,
                        data TEXT, 
                        tipo TEXT, 
                        horas_trabalhadas REAL,
                        horas_previstas REAL, 
                        saldo REAL,
                        FOREIGN KEY(funcionario_id) REFERENCES funcionarios(id))''')
    
    conn.commit()

    # --- ADICIONAR ESTE TRECHO ABAIXO ---
    try:
        cursor.execute("ALTER TABLE funcionarios ADD COLUMN status TEXT DEFAULT 'Ativo'")
        conn.commit()
    except:
        pass # Ignora se a coluna já existir
    # --- FIM DO ADICIONADO ---
    
    return conn, cursor

    

# ==============================================================================
# ETAPA 3: REGISTO E LÓGICA CORE (7 Campos + Foto)
# ==============================================================================

# Variável global que guarda temporariamente o caminho da foto no PC enquanto o cadastro não é salvo.
caminho_foto_temporaria = ""

# Função que abre o explorador do Windows para escolher a foto.
def procurar_foto_cadastro():
    # Avisa ao Python que vamos modificar a variável global 'caminho_foto_temporaria' definida acima.
    global caminho_foto_temporaria
    
    # Abre a janela de pesquisa. 'filetypes' obriga o utilizador a escolher apenas ficheiros PNG ou GIF.
    ficheiro = filedialog.askopenfilename(title="Selecionar Fotografia de Perfil", filetypes=[("Imagens (PNG/GIF)", "*.png *.gif")])
    
    # Se o utilizador realmente escolheu um ficheiro (não cancelou a janela):
    if ficheiro:
        # Guarda o caminho (ex: C:/Imagens/foto.png) na variável.
        caminho_foto_temporaria = ficheiro
        # Muda o texto e a cor da etiqueta na tela para avisar que deu certo.
        lbl_status_foto.config(text="✓ Fotografia carregada com sucesso", fg=COR_SUCESSO)

# Função disparada pelo botão "Registrar Nova Entrada".
# Função disparada pelo botão "Registrar Nova Entrada".
def adicionar_funcionario():
    global caminho_foto_temporaria
    
    try:
        # Coleta os dados usando 'globals().get' para evitar que o programa feche se o nome estiver errado
        nome_f  = entry_nome_func.get().strip() if 'entry_nome_func' in globals() else ""
        turno_f = combo_turno_func.get() if 'combo_turno_func' in globals() else ""
        
        # AQUI ESTAVA O ERRO: Vamos tentar pegar o telefone ou cpf com nomes alternativos
        tel_f   = entry_tel_func.get().strip() if 'entry_tel_func' in globals() else ""
        cpf_f   = entry_cpf_func.get().strip() if 'entry_cpf_func' in globals() else ""
        
        email_f = entry_email_func.get().strip() if 'entry_email_func' in globals() else ""
        cargo_f = entry_cargo_func.get().strip() if 'entry_cargo_func' in globals() else ""
        obrig_f = entry_obrigacao_func.get().strip() if 'entry_obrigacao_func' in globals() else "8.0"

        if not nome_f:
            messagebox.showwarning("Atenção", "O nome do funcionário é obrigatório!")
            return

        # --- PARTE DO BANCO DE DADOS ---
        conn, cursor = conectar_db()
        sql = """
            INSERT INTO funcionarios 
            (nome, turno, telefone, cpf, email, cargo, foto, obrigacao_temporal) 
            VALUES (?, ?, ?, ?, ?, ?, ?, ?)
        """
        cursor.execute(sql, (nome_f, turno_f, tel_f, cpf_f, email_f, cargo_f, caminho_foto_temporaria, obrig_f))
        conn.commit()
        conn.close()
        
        messagebox.showinfo("Sucesso", f"Funcionário {nome_f} cadastrado!")
        carregar_funcionarios()

    except Exception as e:
        messagebox.showerror("Erro", f"Falha ao registrar: {e}")

# Função que lê todos os funcionários do Banco de Dados e os coloca nas listas do programa.
def carregar_funcionarios(*args):
    global mapa_funcionarios
    mapa_funcionarios.clear()

    conn, cursor = conectar_db()
    cursor.execute('SELECT id, nome, status FROM funcionarios ORDER BY nome')
    lista_do_banco = cursor.fetchall()
    conn.close()

    lista_func_visual.delete(0, tk.END)
    textos_formatados = []

    # Tenta descobrir qual o filtro selecionado (se ainda não existir, assume "Todos")
    try:
        filtro_atual = var_filtro_status.get()
    except NameError:
        filtro_atual = "Todos"

    for linha in lista_do_banco:
        id_func, nome, status = linha
        
        # Prevenção: se o status estiver vazio no banco, consideramos "Ativo"
        status_real = status if status else "Ativo" 
        
        if status_real == "Inativo":
            display_str = f"{nome} (INATIVO)"
        else:
            display_str = nome

        # Guardamos sempre TODOS nas caixas de seleção e no sistema (para não quebrar nada)
        textos_formatados.append(display_str)
        mapa_funcionarios[display_str] = id_func

        # --- LÓGICA DO FILTRO APENAS PARA A LISTA VISUAL ---
        mostrar_na_lista = False
        if filtro_atual == "Todos":
            mostrar_na_lista = True
        elif filtro_atual == "Ativos" and status_real != "Inativo":
            mostrar_na_lista = True
        elif filtro_atual == "Inativos" and status_real == "Inativo":
            mostrar_na_lista = True

        # Se passar no filtro, adicionamos à lista e pintamos a cor certa
        if mostrar_na_lista:
            lista_func_visual.insert(tk.END, display_str)
            if status_real == "Inativo":
                lista_func_visual.itemconfig(tk.END, fg="red") # Mantém o inativo a vermelho
            else:
                lista_func_visual.itemconfig(tk.END, fg="black") # Cor normal para ativos

    combo_func_lancamento['values'] = textos_formatados
    combo_func_cal['values'] = textos_formatados

    if textos_formatados:
        combo_func_lancamento.set(textos_formatados[0])
        combo_func_cal.set(textos_formatados[0])
        # Adiciona os nomes à caixa da Nova Aba 5
        
    atualizar_planilha_geral()
    atualizar_calendario()

# --- FUNÇÕES DE CÁLCULO DE HORAS (ABA 1) ---

# Função disparada automaticamente quando o utilizador escolhe um tipo de lançamento na Aba 1.
# ==============================================================================
# VARIÁVEIS GLOBAIS DO RELÓGIO DE PONTO
# ==============================================================================
frame_horarios = None
entry_ent1 = None
entry_sai1 = None
entry_ent2 = None
entry_sai2 = None
entry_ent3 = None # NOVO: Entrada da Noite
entry_sai3 = None # NOVO: Saída da Noite
layout_manager = None
layout_info_lbl = None
layout_info_entry = None
layout_info_lbl_prev = None
layout_info_entry_prev = None

# ==============================================================================
# FUNÇÃO: ao_mudar_tipo_aba1 (DESIGN COMPACTO COM 3 TURNOS)
# ==============================================================================
# ==============================================================================
# FUNÇÃO 1: ao_mudar_tipo_aba1
# OBJETIVO: Controlar o visual da tela. Esconder e mostrar os campos (Relógios ou Caixas)
# de acordo com o tipo de registo que o utilizador escolheu no menu.
# ==============================================================================
# ==============================================================================
# FUNÇÃO 1: ao_mudar_tipo_aba1 (TELA 100% LIMPA, APENAS COM RELÓGIOS)
# ==============================================================================
def ao_mudar_tipo_aba1(event=None):
    global frame_horarios_auto, ent1_a, sai1_a, ent2_a, sai2_a, ent3_a, sai3_a
    global frame_horarios_extra, ent1_e, sai1_e, ent2_e, sai2_e, ent3_e, sai3_e
    global frame_cliente_extra, entry_cliente_extra
    global frame_folgas_layout
    global frame_horarios_folga, ent1_f, sai1_f
    global widget_ancora
    global var_plantao, chk_plantao, entry_cliente_extra
    global var_plantao
    
    tipo_selecionado = combo_tipo.get()

    

    try: cor_fundo = entry_trab.master.cget("bg")
    except: cor_fundo = "white"

    vars_interface = []
    for nome in ['lbl_prev', 'entry_prev', 'lbl_trab', 'entry_trab']:
        if nome in globals():
            vars_interface.append(globals()[nome])

    if 'widget_ancora' not in globals() or widget_ancora is None:
        if 'entry_trab' in globals():
            filhos = entry_trab.master.pack_slaves()
            if entry_trab in filhos:
                idx = filhos.index(entry_trab)
                if idx + 1 < len(filhos):
                    widget_ancora = filhos[idx + 1]
                else:
                    widget_ancora = None

    def pack_no_lugar(widget, **kwargs):
        if 'widget_ancora' in globals() and widget_ancora is not None:
            widget.pack(**kwargs, before=widget_ancora)
        else:
            widget.pack(**kwargs)

    # ==========================================================================
    # LIMPEZA DO ECRÃ
    # ==========================================================================
    for w in vars_interface:
        try:
            w.pack_forget()
            w.grid_forget()   
            w.place_forget()
        except: pass

    # Incluímos o 'frame_cliente_extra' na lista de limpeza
    for frame in ['frame_horarios_auto', 'frame_horarios_extra', 'frame_folgas_layout', 'frame_horarios_folga', 'frame_cliente_extra']:
        if frame in globals() and globals()[frame] is not None:
            try:
                globals()[frame].pack_forget()
                globals()[frame].grid_forget()
            except: pass

    if 'entry_trab' in globals():
        entry_trab.config(state="normal")
        entry_trab.delete(0, tk.END)

    fonte_bold = ("Segoe UI", 9, "bold")
    fonte_entry = ("Segoe UI", 9)

    # ==========================================================================
    # CENÁRIOS DE TRABALHO
    # ==========================================================================
    if tipo_selecionado == "Trabalho - Cálculo Automático":
        # ... (MANTER O CÓDIGO DE TRABALHO AUTOMÁTICO INTACTO AQUI) ...
        if 'frame_horarios_auto' not in globals() or frame_horarios_auto is None:
            frame_horarios_auto = tk.Frame(entry_trab.master, bg=cor_fundo)
            tk.Label(frame_horarios_auto, text="Horários:", font=fonte_bold, bg=cor_fundo).pack(side="left", padx=(0, 10))

            tk.Label(frame_horarios_auto, text=" ☀️ ", bg=cor_fundo).pack(side="left")
            ent1_a = ttk.Entry(frame_horarios_auto, width=5, justify="center", font=fonte_entry); ent1_a.pack(side="left", padx=2)
            tk.Label(frame_horarios_auto, text="às", bg=cor_fundo).pack(side="left")
            sai1_a = ttk.Entry(frame_horarios_auto, width=5, justify="center", font=fonte_entry); sai1_a.pack(side="left", padx=(2, 15))

            tk.Label(frame_horarios_auto, text=" 🌤️ ", bg=cor_fundo).pack(side="left")
            ent2_a = ttk.Entry(frame_horarios_auto, width=5, justify="center", font=fonte_entry); ent2_a.pack(side="left", padx=2)
            tk.Label(frame_horarios_auto, text="às", bg=cor_fundo).pack(side="left")
            sai2_a = ttk.Entry(frame_horarios_auto, width=5, justify="center", font=fonte_entry); sai2_a.pack(side="left", padx=(2, 15))

            tk.Label(frame_horarios_auto, text=" 🌙 ", bg=cor_fundo).pack(side="left")
            ent3_a = ttk.Entry(frame_horarios_auto, width=5, justify="center", font=fonte_entry); ent3_a.pack(side="left", padx=2)
            tk.Label(frame_horarios_auto, text="às", bg=cor_fundo).pack(side="left")
            sai3_a = ttk.Entry(frame_horarios_auto, width=5, justify="center", font=fonte_entry); sai3_a.pack(side="left", padx=2)

        pack_no_lugar(frame_horarios_auto, anchor="w", pady=(10, 10))

         # ==============================================================================
        # VARIÁVEIS E FUNÇÕES DA CAIXA DE PLANTÃO
        # ==============================================================================
        global var_plantao, chk_plantao, entry_cliente_extra
        
        # Inicia a variável global caso ainda não exista (0 = Desmarcado)
        # ==============================================================================
        # VARIÁVEIS E FUNÇÕES DA CAIXA DE PLANTÃO
        # ==============================================================================
        # Inicia a variável caso ainda não exista (0 = Desmarcado)
        if 'var_plantao' not in globals() or var_plantao is None:
            var_plantao = tk.IntVar(value=0) 

        # Função responsável por mudar a cor da caixa ao clicar
        def atualizar_cor_plantao():
            if var_plantao.get() == 1:
                chk_plantao.config(fg="#059669") # Verde = Plantão Ativado
            else:
                chk_plantao.config(fg="#DC2626") # Vermelho = Plantão Desativado

        # ==============================================================================
        # MONTAGEM DO BLOCO VISUAL (CLIENTE + CAIXA DE PLANTÃO)
        # ==============================================================================
        if 'frame_cliente_extra' not in globals() or frame_cliente_extra is None:
            frame_cliente_extra = tk.Frame(entry_trab.master, bg=cor_fundo)
            
            # 1. Rótulo (Label) do Cliente
            tk.Label(frame_cliente_extra, text="Cliente/Atividade:", font=fonte_bold, bg=cor_fundo).pack(side="left", padx=(0, 10))
            
            # 2. Caixa de Texto para a Atividade
            entry_cliente_extra = ttk.Entry(frame_cliente_extra, width=30, font=fonte_entry)
            entry_cliente_extra.pack(side="left", padx=(0, 15))
            
            # 3. A Caixa de Seleção Simples e Objetiva
            chk_plantao = tk.Checkbutton(
                frame_cliente_extra, 
                text="É Plantão?", # Legenda mínima solicitada
                variable=var_plantao,
                font=fonte_bold,
                bg=cor_fundo,
                fg="#DC2626", # Começa Vermelho porque inicia desmarcado
                activebackground=cor_fundo,
                command=atualizar_cor_plantao # Aciona a mudança de cor
            )
            chk_plantao.pack(side="left")

        # Exibe o bloco inteiro abaixo dos relógios
        pack_no_lugar(frame_cliente_extra, anchor="w", pady=(5, 10))

    elif tipo_selecionado == "Trabalho - Apenas Horas Extras":
        if 'frame_horarios_extra' not in globals() or frame_horarios_extra is None:
            frame_horarios_extra = tk.Frame(entry_trab.master, bg=cor_fundo)
            tk.Label(frame_horarios_extra, text="Horários Extras:", font=fonte_bold, bg=cor_fundo).pack(side="left", padx=(0, 10))

            tk.Label(frame_horarios_extra, text=" ☀️ ", bg=cor_fundo).pack(side="left")
            ent1_e = ttk.Entry(frame_horarios_extra, width=5, justify="center", font=fonte_entry); ent1_e.pack(side="left", padx=2)
            tk.Label(frame_horarios_extra, text="às", bg=cor_fundo).pack(side="left")
            sai1_e = ttk.Entry(frame_horarios_extra, width=5, justify="center", font=fonte_entry); sai1_e.pack(side="left", padx=(2, 15))

            tk.Label(frame_horarios_extra, text=" 🌤️ ", bg=cor_fundo).pack(side="left")
            ent2_e = ttk.Entry(frame_horarios_extra, width=5, justify="center", font=fonte_entry); ent2_e.pack(side="left", padx=2)
            tk.Label(frame_horarios_extra, text="às", bg=cor_fundo).pack(side="left")
            sai2_e = ttk.Entry(frame_horarios_extra, width=5, justify="center", font=fonte_entry); sai2_e.pack(side="left", padx=(2, 15))

            tk.Label(frame_horarios_extra, text=" 🌙 ", bg=cor_fundo).pack(side="left")
            ent3_e = ttk.Entry(frame_horarios_extra, width=5, justify="center", font=fonte_entry); ent3_e.pack(side="left", padx=2)
            tk.Label(frame_horarios_extra, text="às", bg=cor_fundo).pack(side="left")
            sai3_e = ttk.Entry(frame_horarios_extra, width=5, justify="center", font=fonte_entry); sai3_e.pack(side="left", padx=2)
            
        pack_no_lugar(frame_horarios_extra, anchor="w", pady=(10, 5))

        # ==============================================================================
        # VARIÁVEIS E FUNÇÕES DA CAIXA DE PLANTÃO
        # ==============================================================================
       
        
        # Inicia a variável global caso ainda não exista (0 = Desmarcado)
        if 'var_plantao' not in globals() or var_plantao is None:
            var_plantao = tk.IntVar(value=0) 

        # Função responsável por mudar a cor da caixa ao clicar
        def atualizar_cor_plantao():
            if var_plantao.get() == 1:
                chk_plantao.config(fg="#059669") # Verde = Plantão Ativado
            else:
                chk_plantao.config(fg="#DC2626") # Vermelho = Plantão Desativado

        # ==============================================================================
        # MONTAGEM DO BLOCO VISUAL (CLIENTE + CAIXA DE PLANTÃO)
        # ==============================================================================
        if 'frame_cliente_extra' not in globals() or frame_cliente_extra is None:
            frame_cliente_extra = tk.Frame(entry_trab.master, bg=cor_fundo)
            
            # 1. Rótulo (Label) do Cliente
            tk.Label(frame_cliente_extra, text="Cliente/Atividade:", font=fonte_bold, bg=cor_fundo).pack(side="left", padx=(0, 10))
            
            # 2. Caixa de Texto para a Atividade
            entry_cliente_extra = ttk.Entry(frame_cliente_extra, width=30, font=fonte_entry)
            entry_cliente_extra.pack(side="left", padx=(0, 15))
            
            # 3. A Caixa de Seleção Simples e Objetiva
            chk_plantao = tk.Checkbutton(
                frame_cliente_extra, 
                text="É Plantão?", # Legenda mínima solicitada
                variable=var_plantao,
                font=fonte_bold,
                bg=cor_fundo,
                fg="#DC2626", # Começa Vermelho porque inicia desmarcado
                activebackground=cor_fundo,
                command=atualizar_cor_plantao # Aciona a mudança de cor
            )
            chk_plantao.pack(side="left") # Fica perfeitamente ao lado do campo cliente

        # Exibe o bloco inteiro abaixo dos relógios
        pack_no_lugar(frame_cliente_extra, anchor="w", pady=(5, 10))
  
    # ==========================================================================
    # CENÁRIO C: FOLGAS / MANUAIS
    # ==========================================================================
    else:
        if 'frame_folgas_layout' not in globals() or frame_folgas_layout is None:
            frame_folgas_layout = tk.Frame(entry_trab.master, bg=cor_fundo)

        pack_no_lugar(frame_folgas_layout, anchor="w", pady=(10, 0))

        if 'lbl_trab' in globals():
            lbl_trab.config(font=fonte_bold)
            lbl_trab.pack(in_=frame_folgas_layout, side="left", padx=(0, 5))
            
        if 'entry_trab' in globals():
            entry_trab.config(width=10, justify="center")
            entry_trab.pack(in_=frame_folgas_layout, side="left", padx=(0, 25)) 

        # Relógio de Folgas (MANTIDO INTACTO)
        if 'frame_horarios_folga' not in globals() or frame_horarios_folga is None:
            frame_horarios_folga = tk.Frame(entry_trab.master, bg=cor_fundo)
            tk.Label(frame_horarios_folga, text="Período da Ausência:", font=fonte_bold, bg=cor_fundo).pack(side="left", padx=(0, 10))
            tk.Label(frame_horarios_folga, text="🕒", bg=cor_fundo).pack(side="left")
            ent1_f = ttk.Entry(frame_horarios_folga, width=5, justify="center", font=fonte_entry); ent1_f.pack(side="left", padx=2)
            tk.Label(frame_horarios_folga, text="às", bg=cor_fundo).pack(side="left")
            sai1_f = ttk.Entry(frame_horarios_folga, width=5, justify="center", font=fonte_entry); sai1_f.pack(side="left", padx=2)

        if tipo_selecionado in ["Folga - Meio Período", "Folga - Horas Manuais"]:
            pack_no_lugar(frame_horarios_folga, anchor="w", pady=(5, 10))

        #FUNÇÃO PARA FOLGA - PERIODO COMPLETO E FOLGA - MEIO PERIODO
        try:
            if tipo_selecionado == "Folga - Período Completo":
                if 'lbl_trab' in globals(): lbl_trab.config(text="Folga Integral:")
                if 'entry_trab' in globals():
                    entry_trab.insert(0, "Auto")  # Fica visualmente bonito e claro
                    entry_trab.config(state="readonly")


            elif tipo_selecionado == "Folga - Meio Período":
                if 'lbl_trab' in globals(): lbl_trab.config(text="Folga Parcial:")
                if 'entry_trab' in globals():
                    entry_trab.insert(0, "Auto")
                    entry_trab.config(state="readonly")
            else:
                if 'lbl_trab' in globals(): lbl_trab.config(text="Abatimento Manual:")
        except: pass


# ==============================================================================
# FUNÇÃO 2: adicionar_registro (AGORA O CÁLCULO PUXA DIRETO DO BANCO DE DADOS!)
# ==============================================================================
# ==============================================================================
# FUNÇÃO 2: adicionar_registro (REALIZA A MATEMÁTICA E GUARDA NO BD)
# ==============================================================================

def adicionar_registro():
    nome_selecionado = combo_func_lancamento.get()
    if not nome_selecionado or "(INATIVO)" in nome_selecionado:
        messagebox.showerror("Ação Bloqueada", "Selecione um funcionário ativo.")
        return  
        
    func_id = mapa_funcionarios[nome_selecionado]
    data_digitada = entry_data.get()

    conn, cursor = conectar_db()
    try:
        cursor.execute("SELECT jornada FROM funcionarios WHERE id = ?", (func_id,))
        resultado = cursor.fetchone()
        val_obrigacao_db = float(resultado[0].replace(",", ".")) if resultado and resultado[0] else 8.0
    except: 
        val_obrigacao_db = 8.0
    conn.close()

    try: 
        tipo_escolhido = combo_tipo.get()
        tipo_final_bd = tipo_escolhido 
        
        from datetime import datetime
        fmt = "%H:%M"
        def calcular_horas(entrada, saida):
            if not entrada or not saida: return 0.0 
            t_ent = datetime.strptime(entrada, fmt)
            t_sai = datetime.strptime(saida, fmt)
            diferenca = (t_sai - t_ent).total_seconds() / 3600
            return diferenca if diferenca >= 0 else diferenca + 24.0

        # [FORÇA A CAPTURA DO CLIENTE/ATIVIDADE]
        texto_cliente = ""
        try:
            txt_cli = entry_cliente.get().strip()
            if txt_cli:
                texto_cliente = f" [Atividade: {txt_cli}]"
        except Exception:
            pass

       # Verifica se a caixa de Plantão foi marcada (1 = Sim, 0 = Não)
        marcou_plantao = var_plantao.get() if 'var_plantao' in globals() else 0
        tag_plantao = " [PLANTÃO]" if marcou_plantao == 1 else ""

        # ==========================================================
        # CÁLCULOS A: TRABALHO AUTOMÁTICO
        # ==========================================================
        if tipo_escolhido == "Trabalho - Cálculo Automático":
            texto_cliente = ""
            try:
                if 'entry_cliente_extra' in globals() and entry_cliente_extra.winfo_exists():
                    txt_cli = entry_cliente_extra.get().strip()
                    if txt_cli != "":
                        texto_cliente = f" [Cliente/Atividade: {txt_cli}]"
            except Exception:
                pass

            e1, s1 = ent1_a.get().strip(), sai1_a.get().strip()
            e2, s2 = ent2_a.get().strip(), sai2_a.get().strip()
            e3, s3 = ent3_a.get().strip(), sai3_a.get().strip()
            try: 
                horas_trabalhadas = calcular_horas(e1, s1) + calcular_horas(e2, s2) + calcular_horas(e3, s3)
            except ValueError:
                messagebox.showerror("Erro", "Formato inválido (Use HH:MM).")
                return
            
            horas_previstas = val_obrigacao_db
            saldo_final = horas_trabalhadas - horas_previstas 
            turnos = [f"{e}-{s}" for e, s in [(e1,s1), (e2,s2), (e3,s3)] if e and s]
            
            # Adiciona o texto do cliente e a tag do plantão (se marcada)
            if turnos: 
                tipo_final_bd = f"{tipo_escolhido} ({' | '.join(turnos)}){texto_cliente}{tag_plantao}"
            else: 
                tipo_final_bd = f"{tipo_escolhido}{texto_cliente}{tag_plantao}"

        # ==========================================================
        # CÁLCULOS B: HORAS EXTRAS
        # ==========================================================
        elif tipo_escolhido == "Trabalho - Apenas Horas Extras":
            texto_cliente = ""
            try:
                if 'entry_cliente_extra' in globals() and entry_cliente_extra.winfo_exists():
                    txt_cli = entry_cliente_extra.get().strip()
                    if txt_cli != "":
                        texto_cliente = f" [Cliente/Atividade: {txt_cli}]"
            except Exception:
                pass

            e1, s1 = ent1_e.get().strip(), sai1_e.get().strip()
            e2, s2 = ent2_e.get().strip(), sai2_e.get().strip()
            e3, s3 = ent3_e.get().strip(), sai3_e.get().strip()
            try: 
                horas_trabalhadas = calcular_horas(e1, s1) + calcular_horas(e2, s2) + calcular_horas(e3, s3)
            except ValueError:
                messagebox.showerror("Erro", "Formato inválido (Use HH:MM).")
                return
            
            horas_previstas = 0.0 
            saldo_final = horas_trabalhadas 
            turnos = [f"{e}-{s}" for e, s in [(e1,s1), (e2,s2), (e3,s3)] if e and s]
            
            # Adiciona o texto do cliente e a tag do plantão (se marcada)
            if turnos: 
                tipo_final_bd = f"{tipo_escolhido} ({' | '.join(turnos)}){texto_cliente}{tag_plantao}"
            else: 
                tipo_final_bd = f"{tipo_escolhido}{texto_cliente}{tag_plantao}"

        # CÁLCULOS B: HORAS EXTRAS
        elif tipo_escolhido == "Trabalho - Apenas Horas Extras":
            e1, s1 = ent1_e.get().strip(), sai1_e.get().strip()
            e2, s2 = ent2_e.get().strip(), sai2_e.get().strip()
            e3, s3 = ent3_e.get().strip(), sai3_e.get().strip()
            try: horas_trabalhadas = calcular_horas(e1, s1) + calcular_horas(e2, s2) + calcular_horas(e3, s3)
            except ValueError:
                messagebox.showerror("Erro", "Formato inválido (Use HH:MM).")
                return
            
            horas_previstas = 0.0 
            saldo_final = horas_trabalhadas 
            turnos = [f"{e}-{s}" for e, s in [(e1,s1), (e2,s2), (e3,s3)] if e and s]
            
            if turnos: tipo_final_bd = f"{tipo_escolhido} ({' | '.join(turnos)}){texto_cliente}"
            else: tipo_final_bd = f"{tipo_escolhido}{texto_cliente}"

        # CÁLCULOS C: FOLGAS
        else:
            horas_previstas = val_obrigacao_db
            horas_relogio_folga = 0.0
            turno_folga = ""
            
            if tipo_escolhido in ["Folga - Meio Período", "Folga - Horas Manuais"]:
                ef, sf = ent1_f.get().strip(), sai1_f.get().strip()
                if ef and sf:
                    try:
                        horas_relogio_folga = calcular_horas(ef, sf)
                        turno_folga = f"{ef}-{sf}"
                    except ValueError:
                        messagebox.showerror("Erro", "Formato de hora inválido na folga.")
                        return
            
            if tipo_escolhido == "Folga - Período Completo":
                valor_capturado = val_obrigacao_db
            elif tipo_escolhido == "Folga - Meio Período":
                if horas_relogio_folga > 0: valor_capturado = horas_relogio_folga
                else: valor_capturado = val_obrigacao_db / 2.0
            elif tipo_escolhido == "Folga - Horas Manuais":
                if horas_relogio_folga > 0: valor_capturado = horas_relogio_folga
                else:
                    try: valor_capturado = float(ent_folga_val.get().replace(",", ".")) if ent_folga_val and ent_folga_val.get() else 0.0
                    except: valor_capturado = 0.0

            horas_trabalhadas = 0.0 
            saldo_final = -valor_capturado 
            
            if turno_folga: tipo_final_bd = f"{tipo_escolhido} ({turno_folga}){texto_cliente}"
            else: tipo_final_bd = f"{tipo_escolhido} (S/ Horário){texto_cliente}"
            
    except Exception as e:
        messagebox.showerror("Erro de Cálculo", f"Ocorreu um erro ao calcular: {e}")
        return

    # GRAVAR NO BANCO E LIMPAR TELA
    conn, cursor = conectar_db()
    cursor.execute('INSERT INTO registros (funcionario_id, data, tipo, horas_trabalhadas, horas_previstas, saldo) VALUES (?,?,?,?,?,?)',
                   (func_id, data_digitada, tipo_final_bd, horas_trabalhadas, horas_previstas, saldo_final))
    conn.commit()
    conn.close()

    atualizar_historico_individual()
    atualizar_planilha_geral()
    atualizar_calendario()
    try: atualizar_aba_plantao() 
    except: pass
    
    try:
        for w in [ent1_a, sai1_a, ent2_a, sai2_a, ent3_a, sai3_a, ent1_e, sai1_e, ent2_e, sai2_e, ent3_e, sai3_e, ent1_f, sai1_f]: 
            w.delete(0, tk.END)
    except: pass
        
    try:
        entry_trab.config(state="normal")
        entry_trab.delete(0, tk.END)
    except: pass
    
    # Limpa o cliente
    try:
        entry_cliente.delete(0, tk.END)
    except: pass
    
    messagebox.showinfo("Confirmação", "O seu registo foi processado e gravado no cofre do sistema.")
    

# =============================================================================
# FUNÇÃO: ATUALIZAR HISTÓRICO INDIVIDUAL (A Listinha em baixo do formulário)
# =============================================================================
def atualizar_historico_individual(*args):
    string_alvo = combo_func_lancamento.get()
    if not string_alvo: return
    
    func_id = mapa_funcionarios[string_alvo]
    
    # 1. Limpa a lista visual da tela
    lista_registros.delete(0, tk.END)
    # 2. Limpa a memória global dos IDs
    lista_ids_registros.clear()
    
    conn, cursor = conectar_db()
    # 3. Puxa do banco os dados DESSA PESSOA, do lançamento mais recente para o mais antigo (DESC)
    cursor.execute('SELECT id, data, tipo, horas_trabalhadas, saldo FROM registros WHERE funcionario_id = ? ORDER BY data DESC, id DESC', (func_id,))
    
    somatorio_banco = 0.0
    total_extras = 0.0
    total_folgas = 0.0
    
    # 4. Percorre as linhas que vieram do banco de dados
    for linha in cursor.fetchall():
        id_banco, dt, tp, tr, sl = linha
        
        # tp.split('(')[0][:15] faz com que nomes enormes fiquem curtos, mas mantém o visual limpo
        tipo_curto = tp.split('(')[0][:15].strip() 
        horarios = f"({tp.split('(')[-1]}" if "(" in tp else ""
        
        # Cria a string formatada para a listinha da tela
        texto_formatado = f" {dt} | {tipo_curto} {horarios} | Bruto: {tr}h | Saldo: {sl:+.2f}h"
        
        # Insere o texto na lista visual do Tkinter
        lista_registros.insert(tk.END, texto_formatado)
        # Guarda o ID real escondido na memória para podermos apagar depois, se precisarmos
        lista_ids_registros.append(id_banco)
        
        # 5. Cálculos para o rodapé (Estatísticas)
        somatorio_banco += sl
        if "Trabalho" in tp and sl > 0:
            total_extras += sl
        if "Folga" in tp:
            total_folgas += abs(sl) # Transforma número negativo em positivo para a soma
            
    conn.close()
            
    conn.close()
    
    # Muda a cor da letra do saldo final: Se for maior ou igual a zero, cor normal. Se menor, cor de Perigo (Vermelho).
    cor_saldo = COR_TEXTO if somatorio_banco >= 0 else COR_PERIGO
    
    # Constrói o texto do balanço e atualiza a Label no ecrã.
    texto_balanco = f"Extras Produzidas: {total_extras:.2f}h   |   Folgas Extraídas: {total_folgas:.2f}h   |   Balanço Geral: {somatorio_banco:+.2f}h"
    label_saldo_individual.config(text=texto_balanco, fg=cor_saldo)

# Função disparada pelo botão "Anular Evento Selecionado" na Aba 1.
def deletar_registro():
    # .curselection() devolve o índice (número da linha) que o utilizador clicou na caixinha.
    linha_clicada = lista_registros.curselection()
    if not linha_clicada: return
    
    # Pergunta de segurança (Sim ou Não).
    if messagebox.askyesno("Alerta", "Deseja remover permanentemente o registo selecionado?"):
        
        # Usa o índice clicado para buscar o ID real na nossa lista de memória.
        id_verdadeiro = lista_ids_registros[linha_clicada[0]]
        
        conn, cursor = conectar_db()
        # Comando SQL de DELEÇÃO.
        cursor.execute("DELETE FROM registros WHERE id = ?", (id_verdadeiro,))
        conn.commit()
        conn.close()
        
        # Atualiza tudo para remover a linha da vista do utilizador.
        atualizar_historico_individual()
        atualizar_planilha_geral()
        atualizar_calendario()

# Função disparada pelo botão de Backup na Aba 3.
def fazer_backup_sistema():
    nome_banco_atual = 'banco_horas_v5.db'
    
    # Verifica se o ficheiro original sequer existe.
    if not os.path.exists(nome_banco_atual):
        messagebox.showerror("Falha Crítica", "O ficheiro do banco de dados ainda não foi gerado.")
        return
        
    # Pega o momento exato de agora e formata num texto (Ano-Mês-Dia_Hora-Minuto-Segundo) para evitar nomes repetidos.
    timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
    nome_sugerido = f"Backup_Banco_de_Horas_{timestamp}.db"
    
    # Abre a janela do Windows perguntando onde o utilizador quer guardar o ficheiro e com que nome.
    caminho_destino = filedialog.asksaveasfilename(defaultextension=".db", initialfile=nome_sugerido, title="Salvar Cópia de Segurança", filetypes=[("Banco de Dados SQLite", "*.db")])
    
    # Se ele escolheu um local e não cancelou:
    if caminho_destino:
        try:
            # shutil.copy2 copia o ficheiro A para o destino B preservando os metadados.
            shutil.copy2(nome_banco_atual, caminho_destino)
            messagebox.showinfo("Backup Concluído", f"Cópia de segurança salva com máxima segurança em:\n{caminho_destino}")
        except Exception as e:
            messagebox.showerror("Erro no Backup", f"Houve uma falha do sistema operativo ao tentar copiar o ficheiro:\n{str(e)}")

# --- ADICIONE ESTA FUNÇÃO AQUI (ETAPA 3) ---
def excluir_funcionario_completo():
    try:
        selecao = lista_func_visual.curselection()
        if not selecao:
            messagebox.showwarning("Atenção", "Selecione um funcionário na lista para inativar.")
            return

        nome_sel = lista_func_visual.get(selecao[0])
        id_func = mapa_funcionarios.get(nome_sel)

        if messagebox.askyesno("Confirmar Inativação", f"Deseja inativar {nome_sel}?\nEle será mantido no sistema, mas não poderá ser editado."):
            conn, cursor = conectar_db()
            # MÁGICA: Apenas atualizamos o status para 'Inativo', sem deletar os registos!
            cursor.execute("UPDATE funcionarios SET status = 'Inativo' WHERE id = ?", (id_func,))
            conn.commit()
            conn.close()

            messagebox.showinfo("Sucesso", "Funcionário inativado com sucesso.")
            
            # Atualiza todas as abas para refletir a nova cor vermelha
            carregar_funcionarios()

            

    except Exception as e:
        messagebox.showerror("Erro", f"Falha ao inativar: {e}")

# ==============================================================================
# FUNÇÕES DE LÓGICA DA ABA 5 (AGORA NO LUGAR CERTO)
# ==============================================================================
def atualizar_combos_escala():
    """Lê os funcionários e coloca-os nas 8 caixas."""
    conexao, curs = conectar_db()
    curs.execute("SELECT nome FROM funcionarios ORDER BY nome")
    nomes = [linha[0] for linha in curs.fetchall()]
    conexao.close()
    for cmb in combos_ordem:
        cmb['values'] = nomes

def gerar_escala_automatica():
    """Gera 52 semanas ignorando caixas vazias."""
    data_texto = entry_data_inicio_escala.get()
    try:
        data_inicio = datetime.strptime(data_texto, "%d/%m/%Y")
    except ValueError:
        messagebox.showerror("Erro de Data", "Data inválida! Use o formato DD/MM/AAAA.")
        return
        
    lista_ordem = [cmb.get() for cmb in combos_ordem if cmb.get().strip() != ""]
    if len(lista_ordem) == 0:
        messagebox.showwarning("Aviso", "Tem de selecionar pelo menos 1 plantonista!")
        return
        
    conexao, curs = conectar_db()
    curs.execute("DELETE FROM plantoes")
    
    for semana in range(52):
        nome_da_vez = lista_ordem[semana % len(lista_ordem)]
        dia_inicio = data_inicio + timedelta(days=semana * 7)
        dia_fim = dia_inicio + timedelta(days=6)
        
        curs.execute("INSERT INTO plantoes (funcionario_nome, data_inicio, data_fim) VALUES (?, ?, ?)",
                     (nome_da_vez, dia_inicio.strftime("%d/%m/%Y"), dia_fim.strftime("%d/%m/%Y")))
                     
    conexao.commit()
    conexao.close()
    messagebox.showinfo("Sucesso", f"Escala de 52 semanas gerada usando {len(lista_ordem)} plantonistas!")
    carregar_escala_completa()



#CARREGA PLANTONISTA ATIVO NO LETREIRO
def atualizar_plantonista_ativo():
    """Verifica a data de hoje e compara com a tabela para ver quem está de plantão."""
    hoje = datetime.now()
    conexao, curs = conectar_db()
    curs.execute("SELECT funcionario_nome, data_inicio, data_fim FROM plantoes")
    plantoes = curs.fetchall()
    conexao.close()
    
    # Textos e cores padrão caso ninguém esteja escalado hoje
    texto_atual = "🔴 NENHUM PLANTÃO ATIVO HOJE"
    cor_fundo = "#F8D7DA" # Fundo Vermelho claro
    cor_texto = "#721C24" # Letra Vermelha escura
    
    for nome, d_in, d_out in plantoes:
        try:
            inicio = datetime.strptime(d_in, "%d/%m/%Y")
            # O plantão acaba às 23:59:59 do último dia (Domingo)
            fim = datetime.strptime(d_out, "%d/%m/%Y") + timedelta(days=1, seconds=-1)
            
            # Se o dia de hoje estiver dentro da janela deste plantão:
            if inicio <= hoje <= fim:
                texto_atual = f"🟢 EM PLANTÃO AGORA: {nome} (Até {d_out})"
                cor_fundo = "#D4EDDA" # Fundo Verde claro
                cor_texto = "#155724" # Letra Verde escura
                break # Para de procurar, já achou!
        except ValueError:
            continue
            
    # Atualiza o letreiro que criámos no Passo 1
    lbl_plantonista_ativo.config(text=texto_atual, bg=cor_fundo, fg=cor_texto, pady=5)

#CARREGA EXCALA COMPLETA DO PLANTÃO
def carregar_escala_completa():
    """Exibe as 52 semanas na tabela."""
    for item in tabela_plantao.get_children():
        tabela_plantao.delete(item)

    atualizar_plantonista_ativo()
        
    conexao, curs = conectar_db()
    curs.execute("SELECT id, funcionario_nome, data_inicio, data_fim FROM plantoes ORDER BY id ASC")
    todos_plantoes = curs.fetchall()
    conexao.close()
    
    for indice, linha in enumerate(todos_plantoes, start=1):
        id_semana = f"Semana {indice}"
        nome, data_in, data_out = linha[1], linha[2], linha[3]
        tabela_plantao.insert("", "end", values=(id_semana, nome, data_in, data_out))

# ==============================================================================
# FUNÇÃO: abrir_detalhes_sobrepostos
# OBJETIVO: Exibir a janela de detalhes no duplo clique da Aba 2 (Formato Cartões)
# ==============================================================================

# ==============================================================================
# FUNÇÃO: abrir_detalhes_sobrepostos (ABA 5 - JANELA PADRÃO)
# OBJETIVO: Exibir plantões separados, com horários e clientes (Sem folgas)
# ==============================================================================

def abrir_detalhes_sobrepostos(event):
    
    
    # 1. IDENTIFICAÇÃO DO FUNCIONÁRIO (O Radar)
    try:
        planilha_clicada = event.widget
        item_selecionado = planilha_clicada.selection()[0]
        valores = planilha_clicada.item(item_selecionado, "values")
        
        nome_func = None
        for valor in valores:
            if valor in mapa_funcionarios:
                nome_func = valor
                break
                
        if not nome_func:
            return
    except IndexError:
        return 

    func_id = mapa_funcionarios[nome_func]

    # 2. DEFINIR ONDE O PAINEL VAI ABRIR (Cobre a Aba 5 inteira)
    # Tenta usar a 'aba5' diretamente para cobrir todo o espaço, senão usa o frame pai
    local_sobreposicao = aba5 if 'aba5' in globals() else planilha_clicada.master

    painel_detalhes = tk.Frame(local_sobreposicao, bg="#F0F4F8")
    painel_detalhes.place(relx=0, rely=0, relwidth=1, relheight=1)

    # 3. CABEÇALHO ELEGANTE (Fundo branco, botão menor e discreto)
    header = tk.Frame(painel_detalhes, bg="#FFFFFF", height=60)
    header.pack(fill="x")
    header.pack_propagate(False) # Mantém a altura fixa

    # Botão menor, moderno e discreto
    btn_voltar = tk.Button(header, text="⬅ Voltar", font=("Segoe UI", 9, "bold"), 
                           bg="#E2E8F0", fg="#475569", activebackground="#CBD5E1", 
                           activeforeground="#0F172A", cursor="hand2", relief="flat", 
                           padx=12, pady=4, command=painel_detalhes.destroy)
    btn_voltar.pack(side="left", padx=20, pady=15)

    tk.Label(header, text=f"Histórico de Plantões: {nome_func}", font=("Segoe UI", 15, "bold"), bg="#FFFFFF", fg="#1E293B").pack(side="left", padx=10)

    # 4. ÁREA DE TEXTO DO RELATÓRIO (Design limpo)
    frame_texto = tk.Frame(painel_detalhes, bg="#F0F4F8")
    frame_texto.pack(fill="both", expand=True, padx=30, pady=20)

    scroll_y = ttk.Scrollbar(frame_texto)
    scroll_y.pack(side="right", fill="y")

    caixa_texto = tk.Text(frame_texto, yscrollcommand=scroll_y.set, bg="#FFFFFF", fg="#334155", wrap="word", relief="flat", padx=30, pady=20)
    caixa_texto.pack(side="left", fill="both", expand=True)
    scroll_y.config(command=caixa_texto.yview)

    # Configuração das Tags para deixar o texto profissional (Negrito, Cores, etc)
    caixa_texto.tag_configure("data", font=("Segoe UI", 12, "bold"), foreground="#0F172A", spacing1=15, spacing3=5)
    caixa_texto.tag_configure("label", font=("Segoe UI", 10, "bold"), foreground="#64748B")
    caixa_texto.tag_configure("valor", font=("Segoe UI", 10), foreground="#334155")
    caixa_texto.tag_configure("saldo_pos", font=("Segoe UI", 10, "bold"), foreground="#059669") # Verde
    caixa_texto.tag_configure("saldo_neg", font=("Segoe UI", 10, "bold"), foreground="#DC2626") # Vermelho
    caixa_texto.tag_configure("linha", foreground="#E2E8F0", spacing1=10, spacing3=10)

    # 5. BUSCA NO BANCO DE DADOS (Excluindo Folgas)
    conn, cursor = conectar_db()
    cursor.execute("SELECT data, tipo, horas_trabalhadas, saldo FROM registros WHERE funcionario_id = ? AND tipo LIKE '%[PLANTÃO]%' ORDER BY data DESC, id DESC", (func_id,))    
    registros_db = cursor.fetchall()
    conn.close()

    import re

    # 6. MONTAGEM ORGANIZADA POR PLANTÃO
    if not registros_db:
        caixa_texto.insert(tk.END, "Nenhum plantão registrado para este funcionário.\n", "valor")
    else:
        for reg in registros_db:
            data_reg, tipo_bruto, h_trab, saldo = reg
            
            # Extrai os dados específicos
            match_horario = re.search(r'\((.*?)\)', tipo_bruto)
            horarios = match_horario.group(1) if match_horario else "Sem Horário Específico"
            
            match_ativ = re.search(r'\[(?:Atividade|Cliente/Atividade|Cliente):\s*(.*?)\]', tipo_bruto)
            atividade = match_ativ.group(1) if match_ativ else "Não informada"
            
            base_tipo = tipo_bruto.split('(')[0].split('[')[0].strip()
            linha_separadora = "━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━\n"
            
            # Monta cada bloco com formatação profissional (usando as tags)
            caixa_texto.insert(tk.END, f"📅 {data_reg}  —  {base_tipo}\n", "data")
            
            caixa_texto.insert(tk.END, "  🕒 HORÁRIOS: ", "label")
            caixa_texto.insert(tk.END, f"{horarios}\n", "valor")
            
            caixa_texto.insert(tk.END, "  🏢 CLIENTE / ATIVIDADE: ", "label")
            caixa_texto.insert(tk.END, f"{atividade}\n", "valor")
            
            caixa_texto.insert(tk.END, "  ⚖️ SALDO DO PLANTÃO: ", "label")
            sinal = "+" if saldo > 0 else ""
            tag_saldo = "saldo_pos" if saldo >= 0 else "saldo_neg"
            caixa_texto.insert(tk.END, f"{sinal}{saldo:.2f}h", tag_saldo)
            caixa_texto.insert(tk.END, f"   (Tempo Trabalhado: {h_trab:.2f}h)\n", "valor")
            
            caixa_texto.insert(tk.END, linha_separadora, "linha")

    # Bloqueia a edição
    caixa_texto.config(state="disabled")




def fechar_detalhes_sobrepostos():
    """Botão Voltar."""
    frame_detalhes_aba5.pack_forget()
    frame_principal_aba5.pack(fill="both", expand=True)

    
# (Mantenha as suas funções adicionar_plantao e atualizar_aba_plantao originais aqui em baixo)

def adicionar_plantao():
    # Recolhe o que foi preenchido nas 3 caixas
    nome = combo_plantao_func.get()
    inicio = entry_plantao_inicio.get().strip()
    fim = entry_plantao_fim.get().strip()

    # Se faltar algum dado, para a execução e exibe aviso
    if not nome or not inicio or not fim:
        messagebox.showwarning("Aviso", "Preencha todos os campos do plantão (Nome, Início e Fim).")
        return

# Atualiza a tabela imediatamente
    atualizar_aba_plantao()
    messagebox.showinfo("Sucesso", "O plantão foi adicionado à escala oficial!")

def calcular_saldo_ponto(ent1, sai1, ent2, sai2, jornada_padrao=8.0):
    """Calcula o tempo trabalhado nos 2 turnos e devolve o saldo (extra ou devedor)"""
    from datetime import datetime
    fmt = "%H:%M"
    total_trabalhado = 0.0
    
    try:
        # Turno 1 (Manhã)
        if ent1 and sai1:
            t_ent1 = datetime.strptime(ent1, fmt)
            t_sai1 = datetime.strptime(sai1, fmt)
            total_trabalhado += (t_sai1 - t_ent1).total_seconds() / 3600
            
        # Turno 2 (Tarde)
        if ent2 and sai2:
            t_ent2 = datetime.strptime(ent2, fmt)
            t_sai2 = datetime.strptime(sai2, fmt)
            total_trabalhado += (t_sai2 - t_ent2).total_seconds() / 3600
            
        # Calcula o saldo (Ex: Trabalhou 9h, jornada é 8h -> Saldo = +1.0)
        saldo = total_trabalhado - jornada_padrao
        return round(saldo, 2), total_trabalhado
        
    except ValueError:
        return None, None # Retorna erro se o formato não for HH:MM


# ----------------------------------------------------------------------
# FUNÇÃO PARA VER DETALHES DO PLANTÃO (EXTRATO)
# ----------------------------------------------------------------------
def ver_detalhes_plantao(event):
    # 1. Descobre qual plantão foi clicado na tabela
    selecionado = tabela_plantao.selection()
    if not selecionado: 
        return # Se não clicou em nada, não faz nada
        
    # Pega os valores da linha clicada: (ID, Nome, Início, Fim, Total)
    valores = tabela_plantao.item(selecionado[0], "values")
    p_id, p_nome, p_inicio, p_fim, p_total = valores

    # 2. Cria a Janela Pop-up de Detalhes
    janela_detalhes = tk.Toplevel()
    janela_detalhes.title(f"Extrato de Plantão - {p_nome}")
    janela_detalhes.geometry("550x350")
    janela_detalhes.configure(bg=COR_FUNDO)
    
    # Faz a janela aparecer focada na frente das outras
    janela_detalhes.transient() 
    janela_detalhes.grab_set()

    # Título do Extrato
    tk.Label(janela_detalhes, text=f"Plantão: {p_inicio} até {p_fim}", font=FONTE_TITULO, bg=COR_FUNDO, fg=COR_TEXTO).pack(pady=10)
    tk.Label(janela_detalhes, text=f"Colaborador: {p_nome} | Total Registado: {p_total}", font=FONTE_NORMAL, bg=COR_FUNDO).pack(pady=5)

    # 3. Cria a Tabela interna do Extrato
    frame_tabela_det = tk.Frame(janela_detalhes, bg=COR_CARD)
    frame_tabela_det.pack(fill="both", expand=True, padx=20, pady=10)

    colunas_det = ("Data do Registro", "Horas Lançadas")
    tabela_det = ttk.Treeview(frame_tabela_det, columns=colunas_det, show="headings", height=5)
    
    for col in colunas_det:
        tabela_det.heading(col, text=col)
        tabela_det.column(col, anchor="center")
        
    tabela_det.pack(side="left", fill="both", expand=True)
    
    scroll_det = ttk.Scrollbar(frame_tabela_det, orient="vertical", command=tabela_det.yview)
    scroll_det.pack(side="right", fill="y")
    tabela_det.configure(yscrollcommand=scroll_det.set)

    # 4. Busca as horas exatas no Banco de Dados (Puxando da Aba 1)
    conexao, curs = conectar_db()
    func_id = mapa_funcionarios.get(p_nome, 0)
    # Puxa o histórico de horas daquele funcionário
    curs.execute("SELECT data, saldo FROM registros WHERE funcionario_id = ?", (func_id,))
    registros = curs.fetchall()
    conexao.close()

    # 5. Filtra para mostrar APENAS os dias que caem dentro deste plantão
    inicio_dt = datetime.strptime(p_inicio, "%d/%m/%Y")
    fim_dt = datetime.strptime(p_fim, "%d/%m/%Y")

    encontrou_registros = False
    for reg in registros:
        reg_data, saldo = reg
        try:
            reg_dt = datetime.strptime(reg_data, "%d/%m/%Y")
            # Se a data da hora extra estiver DENTRO do período do plantão:
            if inicio_dt <= reg_dt <= fim_dt:
                tabela_det.insert("", "end", values=(reg_data, f"{float(saldo):.2f}h"))
                encontrou_registros = True
        except ValueError:
            pass
            
    # Se ele não fez nenhuma hora extra nesses dias, avisa na tabela
    if not encontrou_registros:
        tabela_det.insert("", "end", values=("Nenhum registo encontrado", "0.00h"))
        
    conexao, curs = conectar_db()
    # Puxa os plantões guardados, do mais recente para o mais antigo
    try:
        curs.execute("SELECT id, funcionario_nome, data_inicio, data_fim FROM plantoes ORDER BY id DESC")
        plantoes = curs.fetchall()
    except sqlite3.OperationalError:
        plantoes = [] # Se a tabela falhar, não quebra o programa
    
    # 'hoje_data' guarda o dia exato de hoje no formato de calendário do Python
    hoje_str = datetime.now().strftime("%d/%m/%Y")
    hoje_data = datetime.strptime(hoje_str, "%d/%m/%Y")
    plantonista_atual = "Nenhum"
    
    # 2. Analisa CADA plantão guardado no sistema
    for p in plantoes:
        p_id, p_nome, p_inicio, p_fim = p
        
        # --- VERIFICAÇÃO: QUEM É O PLANTONISTA ATUAL? ---
        try:
            # Converte textos ("10/10/2026") em datas matemáticas
            data_inicio_dt = datetime.strptime(p_inicio, "%d/%m/%Y")
            data_fim_dt = datetime.strptime(p_fim, "%d/%m/%Y")
            
            # Matemática: "O dia de hoje está entre o início e o fim do plantão?"
            if data_inicio_dt <= hoje_data <= data_fim_dt:
                plantonista_atual = p_nome # Se sim, achámos o ativo!
        except ValueError:
            pass # Ignora erros se a data do banco for mal formatada
            
        # --- CÁLCULO DE HORAS EXTRAS DENTRO DO PLANTÃO ---
        # Descobre o número de identificação da pessoa (ID)
        func_id = mapa_funcionarios.get(p_nome, 0)
        
        # Puxa APENAS registros de horas onde ele trabalhou (saldo positivo)
        curs.execute("SELECT data, saldo FROM registros WHERE funcionario_id = ? AND tipo LIKE '%Trabalho%'", (func_id,))
        registros_func = curs.fetchall()
        
        total_horas_plantao = 0.0 # Começa a contar de zero
        
        for reg in registros_func:
            reg_data_str, saldo_extra = reg
            try:
                reg_data_dt = datetime.strptime(reg_data_str, "%d/%m/%Y")
                # Se a pessoa fez hora extra DEPOIS que o plantão começou e ANTES dele terminar...
                if data_inicio_dt <= reg_data_dt <= data_fim_dt:
                    total_horas_plantao += float(saldo_extra) # ... soma essa hora extra!
            except ValueError:
                pass
                
        # 3. Adiciona a linha final na tabela, com o total já calculado
        tabela_plantao.insert("", "end", values=(p_id, p_nome, p_inicio, p_fim, f"{total_horas_plantao:+.2f}h"))
        
    conexao.close()
    
    # 4. Atualiza o Card Visual (Cor Verde se tiver alguém, Cinza se não)
    if plantonista_atual != "Nenhum":
        lbl_status_plantao.config(text=f"🟢 PLANTONISTA ATIVO AGORA: {plantonista_atual}", bg="green")
        frame_plantonista_ativo.config(bg="green")
    else:
        lbl_status_plantao.config(text="⚪ NENHUM PLANTONISTA ATIVO HOJE", bg="gray")
        frame_plantonista_ativo.config(bg="gray")

# Conecta o botão de Salvar que criámos no Passo 1 à função de Salvar que criámos no Passo 2
# ----------------------------------------------------------------------


# ==============================================================================
# ETAPA 4: MOTOR DO DASHBOARD DETALHADO (PERFIL COMPLETO)
# ==============================================================================

# Função que atualiza a Tabela Grande (Treeview) na Aba 3.
def atualizar_planilha_geral():
    for linha in planilha.get_children(): planilha.delete(linha)

    conn, cursor = conectar_db()
    # Puxamos também o status
    cursor.execute('SELECT id, nome, status FROM funcionarios')

    for id_func, nome_func, status in cursor.fetchall():
        # A consulta correta para calcular o saldo precisa trazer o 'tipo' e o 'saldo' (exatamente nesta ordem)
        cursor.execute("SELECT tipo, saldo FROM registros WHERE funcionario_id = ?", (id_func,))
        horas_pessoa = cursor.fetchall()

        total_geral = sum(registro[1] for registro in horas_pessoa)
        total_positivo = sum(registro[1] for registro in horas_pessoa if "Trabalho" in registro[0] and registro[1] > 0)
        total_gasto = sum(abs(registro[1]) for registro in horas_pessoa if "Folga" in registro[0])

        if status == "Inativo":
            nome_display = f"{nome_func} (INATIVO)"
            # A tag 'inativo' diz à tabela para mudar a cor desta linha
            planilha.insert("", tk.END, values=(nome_display, f"{total_positivo:.2f}h", f"{total_gasto:.2f}h", f"{total_geral:+.2f}h"), tags=('inativo',))
        else:
            planilha.insert("", tk.END, values=(nome_func, f"{total_positivo:.2f}h", f"{total_gasto:.2f}h", f"{total_geral:+.2f}h"))

    conn.close()
    # Dizemos ao programa que tudo o que tiver a tag 'inativo' fica a Vermelho
    planilha.tag_configure('inativo', foreground=COR_PERIGO)


# VARIÁVEL VITAL: O Python sofre de "Garbage Collection" (recolha de lixo). Se não guardarmos a foto numa variável global, 
# mal ela apareça na tela, o sistema "apaga-a" da memória para economizar RAM e ela some. Esta variável impede isso.
foto_mantenedora_memoria = None

# A função GIGANTE que abre o painel e constrói a interface de detalhes.
def abrir_detalhes_funcionario(event=None, string_fornecida=None):
    global foto_mantenedora_memoria
    
    if string_fornecida:
        string_selecionada = string_fornecida
    else:
        selecao = lista_func_visual.curselection()
        if not selecao: return 
        string_selecionada = lista_func_visual.get(selecao[0])
        
    id_selecionado = mapa_funcionarios[string_selecionada]
    
    # AGORA PUXAMOS A OBRIGAÇÃO TEMPORAL DO BANCO!
    conn, cursor = conectar_db()
    cursor.execute('SELECT nome, turno, telefone, cpf, email, cargo, foto, obrigacao_temporal, status FROM funcionarios WHERE id = ?', (id_selecionado,)) 
    perfil_db = cursor.fetchone() 
    
    cursor.execute('SELECT data, tipo, horas_trabalhadas, horas_previstas, saldo FROM registros WHERE funcionario_id = ? ORDER BY id DESC', (id_selecionado,))
    dados_banco = cursor.fetchall()
    conn.close()
    
    nome_puro = perfil_db[0]
    turno_puro = perfil_db[1] if perfil_db[1] else "Regime Não Definido"
    tel_puro = perfil_db[2] if perfil_db[2] else "N/D"
    cpf_puro = perfil_db[3] if perfil_db[3] else "N/D"
    email_puro = perfil_db[4] if perfil_db[4] else "N/D"
    cargo_puro = perfil_db[5] if perfil_db[5] else "Colaborador Operacional"
    foto_puro = perfil_db[6] 
    
    # Recolhe as horas padrão gravadas no banco (se existirem)
    obrigacao_puro = perfil_db[7] if len(perfil_db) > 7 and perfil_db[7] else ""

    total_geral = 0.0
    total_mensal = 0.0
    total_folgas_mensal = 0.0 
    lista_folgas = []
    
    data_hoje = datetime.now()
    mes_atual = f"{data_hoje.month:02d}" 
    ano_atual = str(data_hoje.year)
    estado_tela = {"mes": mes_atual, "ano": ano_atual}

    for linha_banco in dados_banco:
        dt, tp, tr, pr, sl = linha_banco
        total_geral += sl
        if len(dt) == 10:
            mes_reg = dt[3:5] 
            ano_reg = dt[6:10] 
            if mes_reg == mes_atual and ano_reg == ano_atual:
                total_mensal += sl
                if "Folga" in tp: total_folgas_mensal += abs(sl)
        if "Folga" in tp:
            lista_folgas.append((dt, tp, abs(sl)))

    frame_gerenciar_equipe.pack_forget()
    for widget in frame_extrato_funcionario.winfo_children(): widget.destroy()

    frame_perfil = tk.Frame(frame_extrato_funcionario, bg=COR_CARD, relief="flat", highlightbackground=COR_BORDA, highlightthickness=1)
    frame_perfil.pack(fill="x", pady=(0, 15))
    
    frame_esquerda_avatar = tk.Frame(frame_perfil, bg=COR_CARD)
    frame_esquerda_avatar.pack(side="left", padx=20, pady=15)
    
    btn_voltar = tk.Button(frame_esquerda_avatar, text="🔙 Voltar", command=voltar_para_equipe, font=FONTE_PEQUENA, fg=COR_TEXTO_LEVE, bg=COR_FUNDO, relief="flat", cursor="hand2", padx=5, pady=2)
    btn_voltar.pack(anchor="nw", pady=(0, 10))
    
    canvas_avatar = tk.Canvas(frame_esquerda_avatar, width=80, height=80, bg=COR_CARD, highlightthickness=0)
    canvas_avatar.pack()


    # Logo abaixo do pack da lista_func_visual:
    btn_deletar_funcionario = tk.Button(
    frame_gerenciar_equipe, # Certifique-se que este é o nome do seu frame na Aba 2
    text="🗑 Excluir Funcionário Selecionado",
    command=deletar_funcionario_completo, # Chama a função que colamos no passo acima
    bg=COR_PERIGO,
    fg="white",
    font=FONTE_PEQUENA,
    relief="flat",
    cursor="hand2"
    )
    btn_deletar_funcionario.pack(pady=10, fill="x", padx=20)

    btn_deletar_perfil = tk.Button(
    frame_gerenciar_equipe, # Verifique se este é o nome do seu frame da Aba 2
    text="🗑 Excluir Funcionário",
    command=deletar_funcionario_completo,
    bg=COR_PERIGO,
    fg="white",
    font=FONTE_PEQUENA,
    relief="flat",
    cursor="hand2"
    )
    btn_deletar_perfil.pack(pady=10, fill="x")

    # --- E COLE O BOTÃO LOGO ABAIXO DELA ---
    btn_excluir_perfil = tk.Button(
    frame_gerenciar_equipe, # Ou o nome do frame onde está sua lista
    text="🗑 Excluir Funcionário Selecionado",
    command=excluir_funcionario_completo, # Chama a função que colamos acima
    bg=COR_PERIGO,
    fg="white",
    font=FONTE_PEQUENA,
    relief="flat",
    cursor="hand2"
    )
    btn_excluir_perfil.pack(pady=10, fill="x")

    avatar_desenhado = False
    if foto_puro and os.path.exists(foto_puro):
        try:
            imagem = tk.PhotoImage(file=foto_puro).subsample(2, 2)
            canvas_avatar.create_image(40, 40, image=imagem, anchor="center")
            foto_mantenedora_memoria = imagem
            avatar_desenhado = True
        except: pass 
            
    if not avatar_desenhado:
        inicial = nome_puro[0].upper() if nome_puro else "?"
        canvas_avatar.create_oval(5, 5, 75, 75, fill=COR_AVATAR_BG, outline="")
        canvas_avatar.create_text(40, 40, text=inicial, font=("Segoe UI", 30, "bold"), fill=COR_AVATAR_FG)

    frame_dados_pessoais = tk.Frame(frame_perfil, bg=COR_CARD)
    frame_dados_pessoais.pack(side="left", fill="both", expand=True, pady=15)
    
    tk.Label(frame_dados_pessoais, text=nome_puro, font=FONTE_TITULO, bg=COR_CARD, fg=COR_TEXTO).grid(row=0, column=0, sticky="w", columnspan=2)
    # Adicionei a informação visual da "Obrigação" ao lado do Turno no cartão.
    tk.Label(frame_dados_pessoais, text=f"{cargo_puro}   |   Turno: {turno_puro} ({obrigacao_puro}h)", font=FONTE_NORMAL, bg=COR_CARD, fg=COR_PRIMARIA).grid(row=1, column=0, sticky="w", columnspan=2, pady=(0, 10))
    tk.Label(frame_dados_pessoais, text=f"📄 CPF: {cpf_puro}", font=FONTE_PEQUENA, bg=COR_CARD, fg=COR_TEXTO_LEVE).grid(row=2, column=0, sticky="w", padx=(0, 30))
    tk.Label(frame_dados_pessoais, text=f"📞 Telemóvel: {tel_puro}", font=FONTE_PEQUENA, bg=COR_CARD, fg=COR_TEXTO_LEVE).grid(row=2, column=1, sticky="w")
    tk.Label(frame_dados_pessoais, text=f"✉ E-mail: {email_puro}", font=FONTE_PEQUENA, bg=COR_CARD, fg=COR_TEXTO_LEVE).grid(row=3, column=0, sticky="w", pady=(2, 0), columnspan=2)

    frame_botoes_header = tk.Frame(frame_perfil, bg=COR_CARD)
    frame_botoes_header.pack(side="right", padx=20, fill="y", pady=20)

    def abrir_janela_edicao():
        # Verifica se o funcionário está Inativo usando o dado do banco
        status_atual = perfil_db[8] if len(perfil_db) > 8 else "Ativo"
        if status_atual == "Inativo":
            messagebox.showwarning("Acesso Negado", "Este funcionário está inativado. A edição de dados está bloqueada para manter o histórico.")
            return

        janela_edit = tk.Toplevel(janela)
        janela_edit.title("Edição de Perfil")
        janela_edit.geometry("450x650") # Um pouco maior para caber as opções novas.
        janela_edit.configure(bg=COR_FUNDO)
        janela_edit.grab_set()
        
        frame_canvas_edit = tk.Frame(janela_edit, bg=COR_FUNDO)
        frame_canvas_edit.pack(fill="both", expand=True)
        canvas_edit = tk.Canvas(frame_canvas_edit, bg=COR_FUNDO, highlightthickness=0)
        scroll_edit = ttk.Scrollbar(frame_canvas_edit, orient="vertical", command=canvas_edit.yview)
        scroll_edit.pack(side="right", fill="y")
        canvas_edit.pack(side="left", fill="both", expand=True)
        canvas_edit.configure(yscrollcommand=scroll_edit.set)
        
        conteudo_edit = tk.Frame(canvas_edit, bg=COR_FUNDO)
        canvas_edit.create_window((0, 0), window=conteudo_edit, anchor="nw")
        
        def on_configure(event): canvas_edit.configure(scrollregion=canvas_edit.bbox("all"))
        conteudo_edit.bind("<Configure>", on_configure)
        
        tk.Label(conteudo_edit, text="Revisar Dados", font=FONTE_TITULO, bg=COR_FUNDO, fg=COR_TEXTO).pack(pady=(20, 15), padx=25, anchor="w")
        
        tk.Label(conteudo_edit, text="Nome Completo:", font=FONTE_PEQUENA, bg=COR_FUNDO, fg=COR_TEXTO_LEVE).pack(anchor="w", padx=25)
        entry_nome_edit = tk.Entry(conteudo_edit, font=FONTE_NORMAL, relief="solid", bd=1)
        entry_nome_edit.insert(0, nome_puro)
        entry_nome_edit.pack(fill="x", padx=25, pady=(0, 10), ipady=6)
        
        tk.Label(conteudo_edit, text="Título do Cargo/Função:", font=FONTE_PEQUENA, bg=COR_FUNDO, fg=COR_TEXTO_LEVE).pack(anchor="w", padx=25)
        entry_cargo_edit = tk.Entry(conteudo_edit, font=FONTE_NORMAL, relief="solid", bd=1)
        if cargo_puro != "Colaborador Operacional": entry_cargo_edit.insert(0, cargo_puro)
        entry_cargo_edit.pack(fill="x", padx=25, pady=(0, 10), ipady=6)
        
        tk.Label(conteudo_edit, text="Documento (CPF):", font=FONTE_PEQUENA, bg=COR_FUNDO, fg=COR_TEXTO_LEVE).pack(anchor="w", padx=25)
        entry_cpf_edit = tk.Entry(conteudo_edit, font=FONTE_NORMAL, relief="solid", bd=1)
        if cpf_puro != "N/D": entry_cpf_edit.insert(0, cpf_puro)
        entry_cpf_edit.pack(fill="x", padx=25, pady=(0, 10), ipady=6)
        
        tk.Label(conteudo_edit, text="Endereço de E-mail:", font=FONTE_PEQUENA, bg=COR_FUNDO, fg=COR_TEXTO_LEVE).pack(anchor="w", padx=25)
        entry_email_edit = tk.Entry(conteudo_edit, font=FONTE_NORMAL, relief="solid", bd=1)
        if email_puro != "N/D": entry_email_edit.insert(0, email_puro)
        entry_email_edit.pack(fill="x", padx=25, pady=(0, 10), ipady=6)
        
        tk.Label(conteudo_edit, text="Telefone de Contato:", font=FONTE_PEQUENA, bg=COR_FUNDO, fg=COR_TEXTO_LEVE).pack(anchor="w", padx=25)
        entry_tel_edit = tk.Entry(conteudo_edit, font=FONTE_NORMAL, relief="solid", bd=1)
        if tel_puro != "N/D": entry_tel_edit.insert(0, tel_puro)
        entry_tel_edit.pack(fill="x", padx=25, pady=(0, 10), ipady=6)

        tk.Label(conteudo_edit, text="Modificação de Turno:", font=FONTE_PEQUENA, bg=COR_FUNDO, fg=COR_TEXTO_LEVE).pack(anchor="w", padx=25)
        combo_turno_edit = ttk.Combobox(conteudo_edit, values=["Turno Fixo (Manhã)", "Turno Fixo (Tarde)", "Turno Fixo (Noite)", "Comercial (Integral)", "Dois Turnos (Revezamento)"], state="readonly", font=FONTE_NORMAL)
        if turno_puro != "Regime Não Definido": combo_turno_edit.set(turno_puro)
        combo_turno_edit.pack(fill="x", padx=25, pady=(0, 10), ipady=6)
        
        # CAMPO NOVO NA JANELA DE EDIÇÃO
        tk.Label(conteudo_edit, text="Obrigação Temporal Padrão (Horas):", font=FONTE_PEQUENA, bg=COR_FUNDO, fg=COR_TEXTO_LEVE).pack(anchor="w", padx=25)
        entry_obrigacao_edit = tk.Entry(conteudo_edit, font=FONTE_NORMAL, relief="solid", bd=1)
        if obrigacao_puro: entry_obrigacao_edit.insert(0, obrigacao_puro)
        entry_obrigacao_edit.pack(fill="x", padx=25, pady=(0, 10), ipady=6)
        
        # A magia de calcular horas também se aplica na janela de edição.
        def calcular_horas_edicao(event=None):
            turno_selecionado = combo_turno_edit.get()
            entry_obrigacao_edit.config(state="normal")
            entry_obrigacao_edit.delete(0, tk.END)
            
            if turno_selecionado in ["Turno Fixo (Manhã)", "Turno Fixo (Tarde)"]:
                entry_obrigacao_edit.insert(0, "4")
                entry_obrigacao_edit.config(state="readonly")
            elif turno_selecionado == "Comercial (Integral)":
                entry_obrigacao_edit.insert(0, "8")
                entry_obrigacao_edit.config(state="readonly")
            elif turno_selecionado == "Turno Fixo (Noite)":
                entry_obrigacao_edit.insert(0, "12")
                entry_obrigacao_edit.config(state="readonly")
            elif turno_selecionado == "Dois Turnos (Revezamento)":
                pass 
                
        combo_turno_edit.bind("<<ComboboxSelected>>", calcular_horas_edicao)
        if combo_turno_edit.get() != "Dois Turnos (Revezamento)":
            entry_obrigacao_edit.config(state="readonly")

        global caminho_foto_temporaria
        caminho_foto_temporaria = foto_puro 
        
        def trocar_foto_edit():
            global caminho_foto_temporaria
            ficheiro = filedialog.askopenfilename(title="Substituir Fotografia", filetypes=[("Imagens PNG/GIF", "*.png *.gif")])
            if ficheiro:
                caminho_foto_temporaria = ficheiro
                lbl_status_edit.config(text="✓ Fotografia pronta", fg=COR_SUCESSO)
                
        tk.Button(conteudo_edit, text="📷 Alterar Fotografia", command=trocar_foto_edit, bg=COR_BORDA, font=FONTE_PEQUENA, relief="flat", cursor="hand2").pack(fill="x", padx=25, pady=(10, 0), ipady=4)
        lbl_status_edit = tk.Label(conteudo_edit, text="(Opcional)", font=("Segoe UI", 8, "italic"), bg=COR_FUNDO, fg=COR_TEXTO_LEVE)
        lbl_status_edit.pack(pady=(0, 20))
        
        def gravar_alteracoes():
            n_nome = entry_nome_edit.get().strip()
            n_cargo = entry_cargo_edit.get().strip()
            n_cpf = entry_cpf_edit.get().strip()
            n_email = entry_email_edit.get().strip()
            n_turno = combo_turno_edit.get()
            n_tel = entry_tel_edit.get().strip()
            n_obrig = entry_obrigacao_edit.get().strip()
            n_foto = caminho_foto_temporaria
            
            if not n_nome:
                messagebox.showwarning("Aviso", "O nome não pode ser esvaziado.", parent=janela_edit)
                return
                
            conexao, curs = conectar_db()
            try:
                # Modifica também a obrigacao_temporal no banco!
                curs.execute("UPDATE funcionarios SET nome=?, turno=?, telefone=?, cpf=?, email=?, cargo=?, foto=?, obrigacao_temporal=? WHERE id=?", 
                             (n_nome, n_turno, n_tel, n_cpf, n_email, n_cargo, n_foto, n_obrig, id_selecionado))
                conexao.commit()
                messagebox.showinfo("Sucesso", "Registos alterados.", parent=janela_edit)
                janela_edit.destroy()
                carregar_funcionarios()
                abrir_detalhes_funcionario(string_fornecida=n_nome)
            except sqlite3.IntegrityError:
                messagebox.showerror("Erro", "Nome em uso por outro operador.", parent=janela_edit)
            finally:
                conexao.close()
                
        tk.Button(conteudo_edit, text="Gravar Modificações", command=gravar_alteracoes, bg=COR_ALERTA, fg=COR_CARD, font=FONTE_SUBTITULO, relief="flat", cursor="hand2").pack(fill="x", padx=25, ipady=6, pady=(0, 20))

    def apagar_perfil_dashboard():
        if messagebox.askyesno("Confirmar Inativação", f"Deseja inativar {nome_puro}?\nSeus registros de horas serão mantidos, mas o perfil não poderá mais ser editado."):
            conexao, curs = conectar_db()
            
            # Removemos os comandos DELETE e deixamos apenas o UPDATE para mudar o status
            curs.execute("UPDATE funcionarios SET status = 'Inativo' WHERE id = ?", (id_selecionado,))
            
            conexao.commit()
            conexao.close()
            
            carregar_funcionarios()
            voltar_para_equipe()
            messagebox.showinfo("Inativação Concluída", "Colaborador inativado com sucesso. O histórico foi mantido.")

    def reativar_perfil_dashboard():
        if messagebox.askyesno("Confirmar Reativação", f"Deseja reativar {nome_puro}?\nEle voltará a aparecer normalmente e poderá receber horas extras."):
            conexao, curs = conectar_db()
            
            # Muda o status de volta para Ativo
            curs.execute("UPDATE funcionarios SET status = 'Ativo' WHERE id = ?", (id_selecionado,))
            
            conexao.commit()
            conexao.close()
            
            carregar_funcionarios()
            voltar_para_equipe()
            messagebox.showinfo("Sucesso", "Colaborador reativado com sucesso!")

    tk.Button(frame_botoes_header, text="✏️ Modificar Dados", command=abrir_janela_edicao, font=FONTE_PEQUENA, fg=COR_CARD, bg=COR_ALERTA, relief="flat", cursor="hand2", width=18).pack(pady=(0, 8), ipady=2)
# --- LÓGICA DO BOTÃO REATIVAR / INATIVAR ---
    # 1. Verifica qual é o status atual do funcionário no banco de dados
    status_atual = perfil_db[8] if len(perfil_db) > 8 else "Ativo"

    # 2. Mostra o botão correto com base no status, usando o frame e o pack originais
    if status_atual == "Inativo":
        tk.Button(frame_botoes_header, text="🔄 Reativar Utilizador", 
                  command=reativar_perfil_dashboard, 
                  font=FONTE_PEQUENA, fg=COR_CARD, bg="green", 
                  relief="flat", cursor="hand2", width=18).pack(ipady=2)
    else:
        tk.Button(frame_botoes_header, text="❌ Inativar Utilizador", 
                  command=apagar_perfil_dashboard, 
                  font=FONTE_PEQUENA, fg=COR_CARD, bg=COR_PERIGO, 
                  relief="flat", cursor="hand2", width=18).pack(ipady=2)
    # -------------------------------------------    

    
    frame_cards = tk.Frame(frame_extrato_funcionario, bg=COR_FUNDO) # Este frame é o "container" dos cards de resumo (Balanço Mensal e Total Vitalício)
    frame_cards.pack(fill="x", pady=(0, 20)) # Adiciona um espaçamento entre os cards e o restante do conteúdo.
    
    card_mensal = tk.Frame(frame_cards, bg=COR_CARD, relief="flat", bd=0, highlightbackground=COR_BORDA, highlightthickness=1, cursor="hand2") # Este é o card do Balanço Mensal, que tem um clique duplo para mudar o mês/ano.
    card_mensal.pack(side="left", fill="both", expand=True, padx=(0, 10))# Adiciona um pequeno espaço entre os dois cards.
    
    lbl_titulo_mensal = tk.Label(card_mensal, text=f"Balanço Mês ({mes_atual}/{ano_atual})", font=FONTE_SUBTITULO, fg=COR_TEXTO, bg=COR_CARD, cursor="hand2")
    lbl_titulo_mensal.pack(anchor="w", padx=20, pady=(20, 0))
    
    lbl_folgas_mensal = tk.Label(card_mensal, text=f"Folgas neste mês: {total_folgas_mensal:.2f}h", font=FONTE_NORMAL, fg=COR_TEXTO_LEVE, bg=COR_CARD, cursor="hand2")
    lbl_folgas_mensal.pack(anchor="w", padx=20, pady=(5, 0))
    
    cor_mensal = COR_SUCESSO if total_mensal >= 0 else COR_PERIGO
    lbl_valor_mensal = tk.Label(card_mensal, text=f"{total_mensal:+.2f}h", font=("Segoe UI", 24, "bold"), fg=cor_mensal, bg=COR_CARD, cursor="hand2")
    lbl_valor_mensal.pack(anchor="w", padx=20, pady=(0, 20))

    

    def pedir_novo_mes(evento_clique):
        periodo_digitado = simpledialog.askstring("Navegador", "Indique o período (MM/AAAA):", initialvalue=f"{estado_tela['mes']}/{estado_tela['ano']}")
        if not periodo_digitado or len(periodo_digitado) != 7 or "/" not in periodo_digitado: return
        mes_novo, ano_novo = periodo_digitado.split("/")
        novo_total_mensal = 0.0
        novo_total_folgas = 0.0
        for linha_recalculo in dados_banco:
            dt_r, tp_r, _, _, sl_r = linha_recalculo
            if len(dt_r) == 10 and dt_r[3:5] == mes_novo and dt_r[6:10] == ano_novo:
                novo_total_mensal += sl_r
                if "Folga" in tp_r: novo_total_folgas += abs(sl_r)
        lbl_titulo_mensal.config(text=f"Balanço Mês ({mes_novo}/{ano_novo})")
        lbl_folgas_mensal.config(text=f"Folgas neste mês: {novo_total_folgas:.2f}h")
        lbl_valor_mensal.config(text=f"{novo_total_mensal:+.2f}h", fg=COR_SUCESSO if novo_total_mensal >= 0 else COR_PERIGO)
        estado_tela['mes'] = mes_novo
        estado_tela['ano'] = ano_novo

    card_mensal.bind("<Double-1>", pedir_novo_mes)
    lbl_titulo_mensal.bind("<Double-1>", pedir_novo_mes)
    lbl_folgas_mensal.bind("<Double-1>", pedir_novo_mes)
    lbl_valor_mensal.bind("<Double-1>", pedir_novo_mes)
    
    card_total = tk.Frame(frame_cards, bg=COR_CARD, relief="flat", bd=0, highlightbackground=COR_BORDA, highlightthickness=1)
    card_total.pack(side="left", fill="both", expand=True, padx=(10, 0))
    tk.Label(card_total, text="Extrato Vitalício Consolidado", font=FONTE_SUBTITULO, fg=COR_TEXTO, bg=COR_CARD).pack(anchor="w", padx=20, pady=(20, 0))
    tk.Label(card_total, text=f"{total_geral:+.2f}h", font=("Segoe UI", 24, "bold"), fg=COR_SUCESSO if total_geral >= 0 else COR_PERIGO, bg=COR_CARD).pack(anchor="w", padx=20, pady=(15, 20))

    abas_extrato = ttk.Notebook(frame_extrato_funcionario)
    abas_extrato.pack(fill="both", expand=True)
    
    aba_hist = tk.Frame(abas_extrato, bg=COR_CARD)
    aba_folg = tk.Frame(abas_extrato, bg=COR_CARD)
    abas_extrato.add(aba_hist, text=" Listagem de Pontos ")
    abas_extrato.add(aba_folg, text=" Relatório de Ausências ")

    import re

    frame_tabela_hist = tk.Frame(aba_hist, bg=COR_CARD)
    frame_tabela_hist.pack(fill="both", expand=True, padx=2, pady=2)
    
    scroll_hist = ttk.Scrollbar(frame_tabela_hist, orient="vertical")
    scroll_hist.pack(side="right", fill="y")
    
    scroll_hist_x = ttk.Scrollbar(frame_tabela_hist, orient="horizontal")
    scroll_hist_x.pack(side="bottom", fill="x")
    
    tabela_detalhes = ttk.Treeview(frame_tabela_hist, columns=("Data", "Natureza", "Feitas", "Padrao", "Saldo"), show="headings", yscrollcommand=scroll_hist.set, xscrollcommand=scroll_hist_x.set)
    
    # CRIAR A REGRA DE COR VERDE
    tabela_detalhes.tag_configure("cor_verde", foreground="#008000") # Verde escuro
    
    tabela_detalhes.heading("Data", text="Data")
    tabela_detalhes.column("Data", width=100, minwidth=100, anchor="center")
    
    tabela_detalhes.heading("Natureza", text="Detalhes do Trabalho")
    tabela_detalhes.column("Natureza", width=350, minwidth=350, anchor="w") 
    
    tabela_detalhes.heading("Feitas", text="Feitas")
    tabela_detalhes.column("Feitas", width=140, minwidth=140, anchor="center")
    
    tabela_detalhes.heading("Padrao", text="Padrão")
    tabela_detalhes.column("Padrao", width=140, minwidth=140, anchor="center")
    
    tabela_detalhes.heading("Saldo", text="Saldo")
    tabela_detalhes.column("Saldo", width=140, minwidth=140, anchor="center")
    
    tabela_detalhes.pack(side="left", fill="both", expand=True)
    scroll_hist.config(command=tabela_detalhes.yview)
    scroll_hist_x.config(command=tabela_detalhes.xview)
    
    # ==============================================================================
    # LÓGICA DE PREENCHIMENTO: LIMPEZA E INCLUSÃO DO PLANTONISTA
    # ==============================================================================
    for linha_banco in dados_banco:
        dt, tp, tr, pr, sl = linha_banco
        
        tp_str = str(tp)
        
        # 1. Extrai os Horários
        padrao_hora = r'\d{2}:\d{2}\s*(?:as|às|ás|-|ate|até)\s*\d{2}:\d{2}'
        horarios = re.findall(padrao_hora, tp_str, flags=re.IGNORECASE)
        
        turno_1 = horarios[0] if len(horarios) > 0 else "-"
        turno_2 = horarios[1] if len(horarios) > 1 else "-"
        turno_3 = horarios[2] if len(horarios) > 2 else "-"

        # 2. Descobre o Tipo de Trabalho puro e se é Plantão
        tp_lower = tp_str.lower()
        if "calculo" in tp_lower or "cálculo" in tp_lower:
            tipo_trab = "Cálculo Automático"
        elif "extra" in tp_lower or "extras" in tp_lower:
            tipo_trab = "Apenas Horas Extras"
        else:
            tipo_trab = "Trabalho Normal"
            
        # Verifica o plantão e define o texto e a cor
        if "plantão" in tp_lower or "plantao" in tp_lower:
            texto_plantao = "🟢 Plantonista"
            tag_plantao = ("cor_verde",)
        else:
            texto_plantao = ""
            tag_plantao = ()

        # 3. Limpeza brutal para sobrar APENAS o nome do Cliente
        cliente = tp_str
        
        for h in horarios:
            cliente = cliente.replace(h, "")
            
        rotulos_lixo = [
            r"trabalho\s*\(\s*\)", r"trabalho\s*\([^)]*\)", r"trabalho", 
            r"\[\s*cliente\s*/\s*atividade\s*\]", r"cliente\s*/\s*atividade",
            r"cliente", r"atividade", r"apenas horas extras", r"calculo automatico", 
            r"cálculo automático", r"plantão", r"plantao"
        ]
        
        for rotulo in rotulos_lixo:
            cliente = re.sub(f'(?i){rotulo}', '', cliente)
            
        cliente = re.sub(r'[\|\-\:\[\]\(\)]', ' ', cliente)
        cliente = " ".join(cliente.split()) 
        
        if not cliente:
            cliente = "Não informado"

        # 4. INSERÇÃO NA TABELA
        # Linha 1: Data, Tipo de Trabalho, Horas Totais
        tabela_detalhes.insert("", tk.END, values=(dt, tipo_trab, f"{tr}h", f"{pr}h", f"{sl:+.2f}h"))
        
        # Linha 2: Vazio, Nome do Cliente, Cabeçalhos dos Turnos
        tabela_detalhes.insert("", tk.END, values=("", cliente, "1º Turno:", "2º Turno:", "3º Turno:"))
        
        # Linha 3: Vazio, PLANTONISTA (Se houver), e Horários. Aplica a tag de cor se for plantão.
        tabela_detalhes.insert("", tk.END, values=("", texto_plantao, turno_1, turno_2, turno_3), tags=tag_plantao)
            
        # Linha 4: Separador vazio
        tabela_detalhes.insert("", tk.END, values=("", "", "", "", ""))

    tk.Label(aba_folg, text=f"Total de folgas: {len(lista_folgas)}", font=FONTE_PEQUENA, fg=COR_TEXTO_LEVE, bg=COR_CARD).pack(anchor="w", pady=(10, 5), padx=10)
    frame_tabela_folg = tk.Frame(aba_folg, bg=COR_CARD)
    frame_tabela_folg.pack(fill="both", expand=True, padx=2, pady=2)
    scroll_folg = ttk.Scrollbar(frame_tabela_folg, orient="vertical")
    scroll_folg.pack(side="right", fill="y")
    
    tabela_folgas = ttk.Treeview(frame_tabela_folg, columns=("Data", "Dedução", "Montante"), show="headings", yscrollcommand=scroll_folg.set)
    tabela_folgas.heading("Data", text="Data")
    tabela_folgas.column("Data", width=100, anchor="center")
    tabela_folgas.heading("Dedução", text="Dedução")
    tabela_folgas.column("Dedução", width=300, anchor="w")
    tabela_folgas.heading("Montante", text="Montante")
    tabela_folgas.column("Montante", width=100, anchor="center")
    
    tabela_folgas.pack(side="left", fill="both", expand=True)
    scroll_folg.config(command=tabela_folgas.yview)
    
    for folga in lista_folgas:
        dt_f, tp_f, hrs_f = folga
        tabela_folgas.insert("", tk.END, values=(dt_f, tp_f, f"{hrs_f:.2f}h"))

    frame_extrato_funcionario.pack(fill="both", expand=True)

# Função para sair do Painel do Funcionario e voltar à listagem da equipa.
def voltar_para_equipe():
    # .pack_forget() esconde temporariamente o painel visual da tela.
    frame_extrato_funcionario.pack_forget()
    # Mostra novamente o frame base da Aba 2.
    frame_gerenciar_equipe.pack(fill="both", expand=True)

# Botão passivo na Aba 3: Deleta o balanço da pessoa, mas não a demite.
def deletar_funcionario_planilha():
    item_clicado = planilha.selection()
    if not item_clicado: return
    # Descobre o nome da pessoa clicada.
    nome_tabela = planilha.item(item_clicado[0])['values'][0]
    
    if messagebox.askyesno("Anulação Contábil", f"Confirma o ZERAMENTO total do balanço de '{nome_tabela}'?"):
        conn, cursor = conectar_db()
        # Encontra o ID dela.
        cursor.execute("SELECT id FROM funcionarios WHERE nome = ?", (nome_tabela,))
        id_pessoa = cursor.fetchone()[0]
        
        # Apaga TODOS os registos (linhas de ponto) ligados a ela. O funcionário em si continua cadastrado.
        cursor.execute("DELETE FROM registros WHERE funcionario_id = ?", (id_pessoa,))
        conn.commit()
        conn.close()
        carregar_funcionarios()
        messagebox.showinfo("Auditoria Efectuada", "Planilha restabelecida a zeros.")
        

# Função da ABA 4: O famoso "Mapa de Calor" do Calendário Anual.
def atualizar_calendario(*args):
    string_alvo = combo_func_cal.get()
    ano_digitado = entry_ano_cal.get().strip()
    
    # Limpa a tabela para processar novos dados.
    for linha in planilha_cal.get_children(): planilha_cal.delete(linha)
    if not string_alvo or not ano_digitado: return
    
    # Pega o ID numérico.
    id_buscado = mapa_funcionarios.get(string_alvo)
    if not id_buscado: return

    conn, cursor = conectar_db()
    # Puxa só as 3 infos que importam pro calendário.
    cursor.execute('SELECT data, tipo, saldo FROM registros WHERE funcionario_id = ?', (id_buscado,))
    dados_banco = cursor.fetchall()
    conn.close()

    # Dicionário que simula a matriz da folha excel.
    matriz_calendario = {}
    for registro in dados_banco:
        data_banco, tipo_banco, saldo_banco = registro
        # O mapa só se importa com horas EXTRAS trabalhadas.
        if "Trabalho" in tipo_banco and saldo_banco > 0:
            try:
                # Parte a data em três ('20/05/2026' -> '20', '05', '2026').
                d, m, a = data_banco.split('/')
                if a == ano_digitado:
                    # Cria a chave (Mes inteiro, Dia inteiro).
                    chave_matriz = (int(m), int(d))
                    # Soma o valor no dia específico caso ele tenha feito mais de uma extra no mesmo dia!
                    matriz_calendario[chave_matriz] = matriz_calendario.get(chave_matriz, 0) + saldo_banco
            except: pass # Evita crash caso o utilizador tenha metido lixo em texto na data.

    # Criação do corpo da tabela visual (31 dias).
    for num_dia in range(1, 32):
        # A primeira coluna é o dia (ex: 01, 02...).
        valores_da_linha = [f"{num_dia:02d}"] 
        # Loop para percorrer os 12 meses.
        for num_mes in range(1, 13):
            # Procura no dicionário se existe hora no dia e mês combinados.
            hora_feita = matriz_calendario.get((num_mes, num_dia), 0)
            if hora_feita > 0:
                # Se encontrou hora, junta na lista formatado com +.
                valores_da_linha.append(f"+{hora_feita:.1f}h")
            else:
                # Se não tem hora, o dia ganha um traço (-).
                valores_da_linha.append("-")
        # Injeta a linha inteira construída (dia + 12 colunas) na Tabela Visual.
        planilha_cal.insert("", tk.END, values=valores_da_linha)

# Função da ABA 3 que gera o CSV.
def exportar_planilha():
    # Janela onde salvar.
    caminho_salvar = filedialog.asksaveasfilename(defaultextension=".csv", filetypes=[("Documento de Planilha CSV", "*.csv")])
    
    if not caminho_salvar: 
        return
    
    # Cria o arquivo CSV. 'utf-8-sig' garante que não haverá quebra de texto em acentos no Excel.
    with open(caminho_salvar, 'w', newline='', encoding='utf-8-sig') as arquivo:
        # Usa o divisor por ponto e vírgula (;), que é o padrão no Excel em PT.
        escritor_csv = csv.writer(arquivo, delimiter=';')
        # Escreve o cabeçalho.
        escritor_csv.writerow(["Nomenclatura", "Balanço Positivo de Extras", "Custo Total de Folgas", "Soma Final Acumulada"])
        # Loop na tabela visual do sistema copiando exatamente as frases da Treeview linha por linha.
        for linha_visual in planilha.get_children():
            escritor_csv.writerow(planilha.item(linha_visual)['values'])
            
    messagebox.showinfo("Exportação Concluída", "Tabela consolidada com sucesso!")

def deletar_funcionario_completo():
    try:
        # Pega a seleção da lista visual
        selecao = lista_func_visual.curselection()
        if not selecao:
            messagebox.showwarning("Atenção", "Selecione um funcionário na lista para excluir.")
            return
        
        nome_sel = lista_func_visual.get(selecao[0])
        id_func = mapa_funcionarios.get(nome_sel)

        if messagebox.askyesno("Confirmar", f"Deseja excluir {nome_sel}?\nIsso apagará todas as horas em todas as abas."):
            conn, cursor = conectar_db()
            # 1. Apaga os registros de horas primeiro
            cursor.execute("DELETE FROM registros WHERE funcionario_id = ?", (id_func,))
            # 2. Apaga o funcionário
            cursor.execute("DELETE FROM funcionarios WHERE id = ?", (id_func,))
            conn.commit()
            conn.close()

            messagebox.showinfo("Sucesso", "Dados removidos com sucesso.")

            # --- ATUALIZAÇÃO DE TODAS AS ABAS ---
            carregar_funcionarios()      # Atualiza Aba 1 e combos
            atualizar_planilha_geral()   # Atualiza Aba 3
            atualizar_calendario()       # Atualiza Aba 4
            
    except Exception as e:
        messagebox.showerror("Erro", f"Falha ao excluir: {e}")

def deletar_funcionario_completo():
    try:
        # 1. Pega o que está selecionado na lista da Aba 2
        selecao = lista_func_visual.curselection()
        if not selecao:
            messagebox.showwarning("Atenção", "Selecione um funcionário na lista para excluir.")
            return
        
        nome_sel = lista_func_visual.get(selecao[0])
        id_func = mapa_funcionarios.get(nome_sel)

        if messagebox.askyesno("Confirmar Exclusão", f"Deseja apagar '{nome_sel}'?\nIsso removerá o perfil e as horas de TODAS as abas."):
            conn, cursor = conectar_db()
            # Apaga registros de horas (filhos) e depois o funcionário (pai)
            cursor.execute("DELETE FROM registros WHERE funcionario_id = ?", (id_func,))
            cursor.execute("DELETE FROM funcionarios WHERE id = ?", (id_func,))
            conn.commit()
            conn.close()

            messagebox.showinfo("Sucesso", "Funcionário removido com sucesso.")

            # --- O SEGREDO PARA LIMPAR TODAS AS ABAS ---
            carregar_funcionarios()      # Limpa Comboboxes da Aba 1 e 4
            atualizar_planilha_geral()   # Limpa a Tabela da Aba 3
            if 'atualizar_calendario' in globals():
                atualizar_calendario()   # Limpa o Calendário da Aba 4
            
    except Exception as e:
        messagebox.showerror("Erro", f"Falha ao excluir: {e}")


# ==============================================================================
# ETAPA 5: CONSTRUÇÃO GRÁFICA DE JANELAS E FORMS (A CARENAGEM)
# ==============================================================================

# Cria a super janela raiz principal.
janela = tk.Tk()
janela.title("Portal de Gestão Operacional de Equipa")
# Define o tamanho estático recomendado.
janela.geometry("1000x820") 
janela.configure(bg=COR_FUNDO)

# A classe Style aplica um estilo geral, impedindo o programa de parecer uma aplicação velha do Windows 95.
style = ttk.Style()
style.theme_use("clam") # Tema Clam é mais limpo.
style.configure("TNotebook", background=COR_FUNDO, borderwidth=0)
style.configure("TNotebook.Tab", padding=[25, 14], font=FONTE_NORMAL, background=COR_BORDA, foreground=COR_TEXTO_LEVE, borderwidth=0)
style.map("TNotebook.Tab", background=[("selected", COR_PRIMARIA)], foreground=[("selected", COR_CARD)])
style.configure("Treeview", font=FONTE_NORMAL, rowheight=35, borderwidth=0, background=COR_CARD, fieldbackground=COR_CARD)
style.configure("Treeview.Heading", font=("Segoe UI", 9, "bold"), background=COR_FUNDO, foreground=COR_TEXTO_LEVE, relief="flat", padding=[0, 8])
style.map("Treeview", background=[('selected', COR_PRIMARIA)], foreground=[('selected', COR_CARD)])

# Inicia as Abas superiores de navegação.
abas = ttk.Notebook(janela)
abas.pack(fill="both", expand=True, padx=30, pady=(10, 30))

# Cria 4 espaços virgens para os separadores.
aba1 = tk.Frame(abas, bg=COR_CARD, padx=30, pady=30)
aba2 = tk.Frame(abas, bg=COR_FUNDO, padx=25, pady=25)
aba3 = tk.Frame(abas, bg=COR_CARD, padx=30, pady=30)
aba4 = tk.Frame(abas, bg=COR_CARD, padx=30, pady=30)
aba5 = tk.Frame(abas, bg=COR_FUNDO, padx=30, pady=30)



# Dá nomes bonitos que o humano clica.
abas.add(aba1, text="  Relógio e Ponto  ")
abas.add(aba2, text="  Portal do Colaborador  ")
abas.add(aba3, text="  Auditoria Global  ")
abas.add(aba4, text="  Espelho Anual  ")
abas.add(aba5, text=" 🏥 Escala de Plantão ")

# ==============================================================================
# NOVA ABA 5: ESCALA DE PLANTÃO AUTOMÁTICA (FLEXÍVEL DE 1 A 8 PESSOAS)
# ==============================================================================

# ------------------------------------------------------------------------------
# ECRÃ 1: VISÃO PRINCIPAL (FORMULÁRIO E ESCALA COMPLETA)
# ------------------------------------------------------------------------------
# ------------------------------------------------------------------------------
# TOPO DA ABA 5: CONFIGURAÇÃO DO RODÍZIO COM ADIÇÃO E REMOÇÃO DINÂMICA
# ------------------------------------------------------------------------------
frame_principal_aba5 = tk.Frame(aba5, bg=COR_FUNDO)
frame_principal_aba5.pack(fill="both", expand=True)

frame_plantao_topo = tk.Frame(frame_principal_aba5, bg=COR_FUNDO)
frame_plantao_topo.pack(fill="x", padx=20, pady=10)

tk.Label(frame_plantao_topo, text="Gerador Automático de Escala (Flexível)", font=FONTE_TITULO, bg=COR_FUNDO, fg=COR_TEXTO).grid(row=0, column=0, columnspan=8, sticky="w", pady=(0, 10))

tk.Label(frame_plantao_topo, text="Data da 1ª Segunda-feira (DD/MM/AAAA):", bg=COR_FUNDO, font=("Segoe UI", 10, "bold")).grid(row=1, column=0, columnspan=2, sticky="w")
entry_data_inicio_escala = tk.Entry(frame_plantao_topo, font=FONTE_NORMAL, width=15, justify="center", relief="solid", bd=1)
entry_data_inicio_escala.grid(row=1, column=2, padx=10, sticky="w")

tk.Label(frame_plantao_topo, text="Defina a Ordem (Deixe em branco as caixas que não precisar):", bg=COR_FUNDO, font=("Segoe UI", 10, "bold")).grid(row=2, column=0, columnspan=8, sticky="w", pady=(15, 5))

frame_caixas_ordem = tk.Frame(frame_plantao_topo, bg=COR_FUNDO)
frame_caixas_ordem.grid(row=3, column=0, columnspan=8, sticky="w")

combos_ordem = []
labels_ordem = [] # <--- NOVIDADE: Lista para memorizar os textos "1º:", "2º:" e podermos apagá-los

# --- FUNÇÃO: ADICIONAR CAIXA ---
def adicionar_caixa_plantonista():
    indice = len(combos_ordem)
    linha = indice // 4
    coluna = (indice % 4) * 2
    
    # Desenha e guarda o texto
    lbl = tk.Label(frame_caixas_ordem, text=f"{indice + 1}º:", bg=COR_FUNDO, font=FONTE_NORMAL)
    lbl.grid(row=linha, column=coluna, sticky="e", pady=5)
    labels_ordem.append(lbl)
    
    # Desenha e guarda a caixa
    cmb = ttk.Combobox(frame_caixas_ordem, font=FONTE_NORMAL, width=15, state="readonly")
    cmb.grid(row=linha, column=coluna+1, padx=5, pady=5)
    combos_ordem.append(cmb)
    
    try:
        atualizar_combos_escala()
    except NameError:
        pass

# --- FUNÇÃO: REMOVER CAIXA ---
def remover_caixa_plantonista():
    # Só permite remover se houver mais de 1 caixa no ecrã
    if len(combos_ordem) > 1:
        # Tira o último elemento das listas
        ultimo_cmb = combos_ordem.pop()
        ultimo_lbl = labels_ordem.pop()
        
        # Apaga-os fisicamente do ecrã
        ultimo_cmb.destroy()
        ultimo_lbl.destroy()

# Cria as primeiras 8 caixas ao abrir
for _ in range(8):
    adicionar_caixa_plantonista()

# --- NOVIDADE: GAVETA PARA OS DOIS BOTÕES FICAREM LADO A LADO ---
frame_botoes_acao = tk.Frame(frame_plantao_topo, bg=COR_FUNDO)
frame_botoes_acao.grid(row=4, column=0, columnspan=8, pady=10, sticky="w")

btn_add_caixa = tk.Button(frame_botoes_acao, text="➕ Adicionar plantonista", bg="#007BFF", fg="white", font=("Segoe UI", 9, "bold"), relief="flat", cursor="hand2", command=adicionar_caixa_plantonista)
btn_add_caixa.pack(side="left", padx=(0, 10))

btn_rem_caixa = tk.Button(frame_botoes_acao, text="➖ Remover plantonista", bg="#DC3545", fg="white", font=("Segoe UI", 9, "bold"), relief="flat", cursor="hand2", command=remover_caixa_plantonista)
btn_rem_caixa.pack(side="left")

# --- BOTÃO PRINCIPAL DE GERAR ESCALA ---
btn_gerar_escala = tk.Button(frame_plantao_topo, text="🚀 Gerar Escala Completa (52 Semanas)", bg=COR_SUCESSO, fg="white", font=FONTE_SUBTITULO, relief="flat", cursor="hand2", command=lambda: gerar_escala_automatica())
btn_gerar_escala.grid(row=5, column=0, columnspan=8, pady=15, sticky="we")

# --- NOVIDADE: LETREIRO DO PLANTONISTA ATIVO ---
lbl_plantonista_ativo = tk.Label(frame_plantao_topo, text="A verificar plantão atual...", font=("Segoe UI", 12, "bold"), bg=COR_FUNDO, fg=COR_TEXTO, relief="solid", bd=1)
lbl_plantonista_ativo.grid(row=6, column=0, columnspan=8, pady=(0, 15), sticky="we")

# (Abaixo disto vem o 'frame_tabela_plantao' que já tem no seu código, não altere nada lá)

# --- Meio: Tabela com a Escala Completa ---
frame_tabela_plantao = tk.Frame(frame_principal_aba5, bg=COR_CARD)
frame_tabela_plantao.pack(fill="both", expand=True, padx=20, pady=10)

colunas_plantao = ("Semana", "Plantonista Escalonado", "Início (Segunda)", "Fim (Domingo)")
tabela_plantao = ttk.Treeview(frame_tabela_plantao, columns=colunas_plantao, show="headings", height=12)

for col in colunas_plantao:
    tabela_plantao.heading(col, text=col)
    tabela_plantao.column(col, anchor="center")
tabela_plantao.column("Plantonista Escalonado", width=250)

tabela_plantao.pack(side="left", fill="both", expand=True)
scroll_plantao = ttk.Scrollbar(frame_tabela_plantao, orient="vertical", command=tabela_plantao.yview)
scroll_plantao.pack(side="right", fill="y")
tabela_plantao.configure(yscrollcommand=scroll_plantao.set)
tabela_plantao.bind("<Double-1>", abrir_detalhes_sobrepostos)

# ------------------------------------------------------------------------------
# ECRÃ 2: VISÃO DE DETALHES (SOBREPOSIÇÃO INDIVIDUAL)
# ------------------------------------------------------------------------------
frame_detalhes_aba5 = tk.Frame(aba5, bg=COR_FUNDO)

frame_topo_detalhes = tk.Frame(frame_detalhes_aba5, bg=COR_FUNDO)
frame_topo_detalhes.pack(fill="x", padx=20, pady=15)

btn_voltar_aba5 = tk.Button(frame_topo_detalhes, text="⬅ Voltar à Escala Geral", bg=COR_PRIMARIA, fg="white", font=FONTE_SUBTITULO, relief="flat", cursor="hand2", command=lambda: fechar_detalhes_sobrepostos(), padx=10)
btn_voltar_aba5.pack(side="left")

lbl_titulo_detalhes = tk.Label(frame_topo_detalhes, text="Histórico Detalhado", font=FONTE_TITULO, bg=COR_FUNDO, fg=COR_TEXTO)
lbl_titulo_detalhes.pack(side="left", padx=20)

frame_tabela_detalhes = tk.Frame(frame_detalhes_aba5, bg=COR_CARD)
frame_tabela_detalhes.pack(fill="both", expand=True, padx=20, pady=10)

colunas_det = ("Período do Plantão", "Data da Hora Extra", "Horas Feitas")
tabela_detalhes = ttk.Treeview(frame_tabela_detalhes, columns=colunas_det, show="headings", height=15)

for col in colunas_det:
    tabela_detalhes.heading(col, text=col)
    tabela_detalhes.column(col, anchor="center")
tabela_detalhes.column("Período do Plantão", width=250)

tabela_detalhes.pack(side="left", fill="both", expand=True)
scroll_detalhes = ttk.Scrollbar(frame_tabela_detalhes, orient="vertical", command=tabela_detalhes.yview)
scroll_detalhes.pack(side="right", fill="y")
tabela_detalhes.configure(yscrollcommand=scroll_detalhes.set)

tabela_detalhes.tag_configure('destaque', background='#E8F5E9', font=('Segoe UI', 9, 'bold'))
tabela_detalhes.tag_configure('subtotal', font=('Segoe UI', 9, 'bold'))

# --- RENDERIZAR: ABA 1 ---
tk.Label(aba1, text="Adicionar Processamento Contábil", font=FONTE_TITULO, bg=COR_CARD, fg=COR_TEXTO).pack(anchor="w", pady=(0, 25))
frame_form = tk.Frame(aba1, bg=COR_CARD)
frame_form.pack(fill="x", pady=5)

combo_func_lancamento, _ = criar_label_entry(frame_form, "Procure a entidade:", combo=True)

entry_data, _ = criar_label_entry(frame_form, "Data do Evento (Formatação Rigorosa DD/MM/AAAA):")
entry_data.insert(0, datetime.now().strftime("%d/%m/%Y"))

combo_tipo, _ = criar_label_entry(frame_form, "Selecione a tipologia aplicável:", combo=True, valores=["Trabalho - Cálculo Automático", "Trabalho - Apenas Horas Extras", "Folga - Período Completo", "Folga - Meio Período", "Folga - Horas Manuais"])
combo_tipo.set("Trabalho - Cálculo Automático") 
combo_tipo.bind("<<ComboboxSelected>>", ao_mudar_tipo_aba1)

entry_trab, lbl_trab = criar_label_entry(frame_form, "Total Integral Executado (Fracionamento decimal com ponto):")


# --- LÓGICA MÁGICA DE PREENCHIMENTO AUTOMÁTICO NO PONTO ---
def ao_selecionar_funcionario_lancamento(event=None):
    try:
        # 1. Executa a sua função original para atualizar o visual/histórico da tela
        if 'atualizar_historico_individual' in globals():
            atualizar_historico_individual(event)
        
        # 2. Verifica quem foi o funcionário selecionado na caixa
        selecao = combo_func_lancamento.get()
        
        global mapa_funcionarios
        if selecao in mapa_funcionarios:
            id_selecionado = mapa_funcionarios[selecao]
            
            # 3. Vai ao banco de dados puxar a "obrigação temporal" que cadastramos no perfil dele
            conn, cursor = conectar_db()
            cursor.execute('SELECT obrigacao_temporal FROM funcionarios WHERE id = ?', (id_selecionado,))
            resultado = cursor.fetchone()
            conn.close()
            
            # 4. Se encontrou as horas no banco, apaga o 8.0 e escreve o valor correto (4, 8 ou 12)
            if resultado and resultado[0] not in [None, "", "None"]:
                entry_prev.config(state="normal")
                entry_prev.delete(0, tk.END)
                entry_prev.insert(0, str(resultado[0]))
                
    except Exception as e:
        print(f"Erro ao puxar horas do banco de dados: {e}")

# Amarra o evento da combobox para disparar esta função sempre que mudar de nome
combo_func_lancamento.bind("<<ComboboxSelected>>", ao_selecionar_funcionario_lancamento)
# -----------------------------------------------------------
 # Valor de arranque padrão.

# --- LÓGICA MÁGICA DE PREENCHIMENTO (VERSÃO SEGURA) ---
def ao_selecionar_funcionario_lancamento(event=None):
    try:
        # 1. Tenta executar a sua função original (se ela existir)
        if 'atualizar_historico_individual' in globals():
            atualizar_historico_individual(event)
        
        # 2. Verifica quem foi o funcionário selecionado
        selecao = combo_func_lancamento.get()
        
        # Garante que o mapa_funcionarios está acessível
        global mapa_funcionarios
        if selecao in mapa_funcionarios:
            id_selecionado = mapa_funcionarios[selecao]
            
            # 3. Puxa a "obrigação temporal" gravada no perfil
            conn, cursor = conectar_db()
            cursor.execute('SELECT obrigacao_temporal FROM funcionarios WHERE id = ?', (id_selecionado,))
            resultado = cursor.fetchone()
            conn.close()
            
            # 4. Injeta na caixa e TRANCA a edição
            if resultado and resultado[0] not in [None, "", "None"]:
                # Destranca para o Python conseguir escrever
                entry_prev.config(state="normal")
                
                entry_prev.delete(0, tk.END)
                entry_prev.insert(0, str(resultado[0]))
                
                # TRANCA novamente para o usuário não conseguir digitar
                entry_prev.config(state="readonly")
            else:
                # Caso não tenha valor no banco, volta para o padrão 8.0 e tranca
                entry_prev.config(state="normal")
                entry_prev.delete(0, tk.END)
                entry_prev.insert(0, "8.0")
                entry_prev.config(state="readonly")
                
    except Exception as e:
        print(f"Erro ao puxar horas do banco de dados: {e}")
        
# Amarra o evento
combo_func_lancamento.bind("<<ComboboxSelected>>", ao_selecionar_funcionario_lancamento)
# -----------------------------------------------------------

tk.Button(aba1, text="Processar e Computar na Base de Dados", command=adicionar_registro, bg=COR_PRIMARIA, fg=COR_CARD, font=FONTE_SUBTITULO, relief="flat", cursor="hand2", pady=12).pack(fill="x", pady=25)

tk.Label(aba1, text="Leitura Breve do Ficheiro Individual", font=FONTE_SUBTITULO, bg=COR_CARD, fg=COR_TEXTO).pack(anchor="w", pady=(15, 5))
label_saldo_individual = tk.Label(aba1, text="Produção: 0.00h   |   Gasto: 0.00h   |   Balanço Vivo: 0.00h", font=FONTE_SUBTITULO, bg=COR_CARD, fg=COR_TEXTO_LEVE)
label_saldo_individual.pack(anchor="w")

frame_lista_aba1 = tk.Frame(aba1, bg=COR_CARD)
frame_lista_aba1.pack(fill="both", expand=True, pady=10)
scroll_aba1 = ttk.Scrollbar(frame_lista_aba1, orient="vertical")
scroll_aba1.pack(side="right", fill="y")
lista_registros = tk.Listbox(frame_lista_aba1, height=4, font=FONTE_NORMAL, borderwidth=1, relief="solid", highlightbackground=COR_BORDA, highlightthickness=1, yscrollcommand=scroll_aba1.set)
lista_registros.pack(side="left", fill="both", expand=True)
scroll_aba1.config(command=lista_registros.yview)

tk.Button(aba1, text="Anular Evento Selecionado", command=deletar_registro, bg=COR_PERIGO, fg=COR_CARD, font=FONTE_PEQUENA, relief="flat", cursor="hand2", padx=15, pady=5).pack(anchor="e")


# --- RENDERIZAR: ABA 2 (O formulário em Grelha) ---
frame_gerenciar_equipe = tk.Frame(aba2, bg=COR_FUNDO)
frame_gerenciar_equipe.pack(fill="both", expand=True)
frame_extrato_funcionario = tk.Frame(aba2, bg=COR_FUNDO)

# A Caixa principal com contornos de formulário.
frame_novo_func = tk.Frame(frame_gerenciar_equipe, bg=COR_CARD, relief="flat", highlightbackground=COR_BORDA, highlightthickness=1)
frame_novo_func.pack(fill="x", pady=(0, 20), ipady=15)

# Dividindo a caixa em duas grandes colunas matemáticas (weight=1 significa partes iguais 50/50).
frame_novo_func.grid_columnconfigure(0, weight=1)
frame_novo_func.grid_columnconfigure(1, weight=1)

# .grid() posiciona objetos usando Linhas (row) e Colunas (column).
tk.Label(frame_novo_func, text="Admissão de Colaboradores", font=FONTE_TITULO, bg=COR_CARD, fg=COR_TEXTO).grid(row=0, column=0, columnspan=2, sticky="w", padx=25, pady=(15, 15))

# Row 1-2
tk.Label(frame_novo_func, text="Nome Completo:", font=FONTE_PEQUENA, bg=COR_CARD, fg=COR_TEXTO_LEVE).grid(row=1, column=0, sticky="w", padx=25)
entry_nome_func = tk.Entry(frame_novo_func, font=FONTE_NORMAL, relief="solid", bd=1)
entry_nome_func.grid(row=2, column=0, sticky="ew", padx=(25, 10), pady=(0, 10), ipady=5)
tk.Label(frame_novo_func, text="Documento CPF:", font=FONTE_PEQUENA, bg=COR_CARD, fg=COR_TEXTO_LEVE).grid(row=1, column=1, sticky="w", padx=25)
entry_cpf_func = tk.Entry(frame_novo_func, font=FONTE_NORMAL, relief="solid", bd=1)
entry_cpf_func.grid(row=2, column=1, sticky="ew", padx=(10, 25), pady=(0, 10), ipady=5)

# Row 3-4
tk.Label(frame_novo_func, text="Cargo Funcional:", font=FONTE_PEQUENA, bg=COR_CARD, fg=COR_TEXTO_LEVE).grid(row=3, column=0, sticky="w", padx=25)
entry_cargo_func = tk.Entry(frame_novo_func, font=FONTE_NORMAL, relief="solid", bd=1)
entry_cargo_func.grid(row=4, column=0, sticky="ew", padx=(25, 10), pady=(0, 10), ipady=5)
tk.Label(frame_novo_func, text="Endereço de E-mail:", font=FONTE_PEQUENA, bg=COR_CARD, fg=COR_TEXTO_LEVE).grid(row=3, column=1, sticky="w", padx=25)
entry_email_func = tk.Entry(frame_novo_func, font=FONTE_NORMAL, relief="solid", bd=1)
entry_email_func.grid(row=4, column=1, sticky="ew", padx=(10, 25), pady=(0, 10), ipady=5)

# Row 5-6
tk.Label(frame_novo_func, text="Designação de Turno:", font=FONTE_PEQUENA, bg=COR_CARD, fg=COR_TEXTO_LEVE).grid(row=5, column=0, sticky="w", padx=25)
combo_turno_func = ttk.Combobox(frame_novo_func, values=["Turno Fixo (Manhã)", "Turno Fixo (Tarde)", "Turno Fixo (Noite)", "Comercial (Integral)", "Dois Turnos (Revezamento)"], state="readonly", font=FONTE_NORMAL)
combo_turno_func.grid(row=6, column=0, sticky="ew", padx=(25, 10), pady=(0, 15), ipady=5)
tk.Label(frame_novo_func, text="Telefone de Contato:", font=FONTE_PEQUENA, bg=COR_CARD, fg=COR_TEXTO_LEVE).grid(row=5, column=1, sticky="w", padx=25)
entry_telefone_func = tk.Entry(frame_novo_func, font=FONTE_NORMAL, relief="solid", bd=1)
entry_telefone_func.grid(row=6, column=1, sticky="ew", padx=(10, 25), pady=(0, 15), ipady=5)

# Row 7-8: NOVA OBRIGAÇÃO TEMPORAL PADRÃO
tk.Label(frame_novo_func, text="Obrigação Temporal Padrão (Horas):", font=FONTE_PEQUENA, bg=COR_CARD, fg=COR_TEXTO_LEVE).grid(row=7, column=0, sticky="w", padx=25)
entry_obrigacao_func = tk.Entry(frame_novo_func, font=FONTE_NORMAL, relief="solid", bd=1)
entry_obrigacao_func.grid(row=8, column=0, sticky="ew", padx=(25, 10), pady=(0, 15), ipady=5)

# Lógica Mágica: Preenche as horas automaticamente ao mudar o Turno
def calcular_horas_cadastro(event=None):
    turno = combo_turno_func.get()
    
    # Destranca a caixa para podermos apagar o valor antigo e escrever o novo
    entry_obrigacao_func.config(state="normal")
    entry_obrigacao_func.delete(0, tk.END)
    
    # Aplica as regras matemáticas
    if turno in ["Turno Fixo (Manhã)", "Turno Fixo (Tarde)"]:
        entry_obrigacao_func.insert(0, "4")
        entry_obrigacao_func.config(state="readonly") # Tranca para não editar
    elif turno == "Comercial (Integral)":
        entry_obrigacao_func.insert(0, "8")
        entry_obrigacao_func.config(state="readonly")
    elif turno == "Turno Fixo (Noite)":
        entry_obrigacao_func.insert(0, "12")
        entry_obrigacao_func.config(state="readonly")
    elif turno == "Dois Turnos (Revezamento)":
        # Se for revezamento, deixa em branco e NÃO TRANCA (permite digitar)
        pass 

# Amarra o evento para calcular sempre que escolher no menu
combo_turno_func.bind("<<ComboboxSelected>>", calcular_horas_cadastro)
# Começa o programa com a caixa trancada até o utilizador escolher o turno
entry_obrigacao_func.config(state="readonly")

# Row 9 (Botão da Foto - movido da linha 7 para a linha 9 por causa da Obrigação Temporal)
frame_foto = tk.Frame(frame_novo_func, bg=COR_CARD)
frame_foto.grid(row=9, column=0, columnspan=2, sticky="ew", padx=25, pady=(0, 15))
btn_foto = tk.Button(frame_foto, text="📸 Selecionar Foto de Perfil (PNG/GIF)", command=procurar_foto_cadastro, bg=COR_BORDA, fg=COR_TEXTO, font=FONTE_PEQUENA, relief="flat", cursor="hand2")
btn_foto.pack(side="left", ipady=4, padx=(0, 15))
lbl_status_foto = tk.Label(frame_foto, text="Nenhuma fotografia selecionada (Opcional)", font=("Segoe UI", 8, "italic"), bg=COR_CARD, fg=COR_TEXTO_LEVE)
lbl_status_foto.pack(side="left")
# Row 8 (Submissão)
tk.Button(frame_novo_func, text="Registrar Nova Entrada na Base de Dados", command=adicionar_funcionario, bg=COR_SUCESSO, fg=COR_CARD, font=FONTE_SUBTITULO, relief="flat", cursor="hand2").grid(row=8, column=0, columnspan=2, sticky="ew", padx=25, pady=(5, 15), ipady=8)

# RENDERIZAR: A caixa gigante de seleção embaixo da grelha de adição.
tk.Label(frame_gerenciar_equipe, text="Diretório de Funcionários Ativos", font=FONTE_TITULO, bg=COR_FUNDO, fg=COR_TEXTO).pack(anchor="w", pady=(10, 5))
tk.Label(frame_gerenciar_equipe, text="* Selecione um operador ou clique duas vezes nele para extrair relatórios e fazer alterações profundas.", font=FONTE_PEQUENA, bg=COR_FUNDO, fg=COR_TEXTO_LEVE).pack(anchor="w", pady=(0, 10))

frame_lista_func = tk.Frame(frame_gerenciar_equipe, bg=COR_FUNDO)
frame_lista_func.pack(fill="both", expand=True)
scroll_lista_func = ttk.Scrollbar(frame_lista_func, orient="vertical")
scroll_lista_func.pack(side="right", fill="y")

# --- FILTRO DE STATUS (Ativos / Inativos) ---
global var_filtro_status
var_filtro_status = tk.StringVar(value="Todos")

# ATENÇÃO: Substitua 'NOME_DO_SEU_FRAME' pelo mesmo nome que está dentro da sua tk.Listbox abaixo!
frame_filtros = tk.Frame(frame_lista_func)
frame_filtros.pack(fill="x", pady=5)

tk.Label(frame_filtros, text="Filtrar por:").pack(side="left", padx=5)
tk.Radiobutton(frame_filtros, text="Todos", variable=var_filtro_status, value="Todos", command=carregar_funcionarios).pack(side="left", padx=5)
tk.Radiobutton(frame_filtros, text="Ativos", variable=var_filtro_status, value="Ativos", command=carregar_funcionarios).pack(side="left", padx=5)
tk.Radiobutton(frame_filtros, text="Inativos", variable=var_filtro_status, value="Inativos", command=carregar_funcionarios).pack(side="left", padx=5)
# --------------------------------------------

lista_func_visual = tk.Listbox(frame_lista_func, font=FONTE_NORMAL, relief="flat", highlightbackground=COR_BORDA, highlightthickness=1, yscrollcommand=scroll_lista_func.set)
lista_func_visual.pack(side="left", fill="both", expand=True)
scroll_lista_func.config(command=lista_func_visual.yview)
# Duplo clique para ativar a mágica do Painel Exclusivo da pessoa.
lista_func_visual.bind("<Double-1>", abrir_detalhes_funcionario)


# --- RENDERIZAR: ABA 3 ---
frame_botoes_aba3 = tk.Frame(aba3, bg=COR_CARD)
frame_botoes_aba3.pack(fill="x", pady=(0, 20))
tk.Label(frame_botoes_aba3, text="Panorama Contábil da Empresa", font=FONTE_TITULO, bg=COR_CARD, fg=COR_TEXTO).pack(side="left")
btn_backup = tk.Button(frame_botoes_aba3, text="🛡️ Fazer Cópia de Segurança do Banco (Backup)", command=fazer_backup_sistema, bg=COR_PRIMARIA, fg=COR_CARD, font=FONTE_PEQUENA, relief="flat", cursor="hand2", padx=15, pady=6)
btn_backup.pack(side="right", padx=(10, 0))
tk.Button(frame_botoes_aba3, text="📥 Descarregar Planilha (CSV)", command=exportar_planilha, bg=COR_SUCESSO, fg=COR_CARD, font=FONTE_PEQUENA, relief="flat", cursor="hand2", padx=15, pady=6).pack(side="right")

frame_planilha = tk.Frame(aba3, bg=COR_CARD)
frame_planilha.pack(fill="both", expand=True)
scroll_planilha = ttk.Scrollbar(frame_planilha, orient="vertical")
scroll_planilha.pack(side="right", fill="y")
colunas_planilha = ("Colaborador", "Produção Extra Acumulada", "Folgas Usufruídas", "Balanço Final")
planilha = ttk.Treeview(frame_planilha, columns=colunas_planilha, show="headings", yscrollcommand=scroll_planilha.set)
planilha.heading("Colaborador", text="Colaborador")
planilha.column("Colaborador", width=350, anchor="w")
planilha.heading("Produção Extra Acumulada", text="Produção Extra Acumulada")
planilha.column("Produção Extra Acumulada", width=150, anchor="center")
planilha.heading("Folgas Usufruídas", text="Folgas Usufruídas")
planilha.column("Folgas Usufruídas", width=150, anchor="center")
planilha.heading("Balanço Final", text="Balanço Final")
planilha.column("Balanço Final", width=150, anchor="center")
planilha.pack(side="left", fill="both", expand=True)
scroll_planilha.config(command=planilha.yview)
tk.Button(aba3, text="Zerar Balanço do Colaborador Selecionado", command=deletar_funcionario_planilha, bg=COR_PERIGO, fg=COR_CARD, font=FONTE_NORMAL, relief="flat", cursor="hand2", pady=8).pack(fill="x", pady=(15, 0))


# --- RENDERIZAR: ABA 4 ---
tk.Label(aba4, text="Matriz de Operação Anual", font=FONTE_TITULO, bg=COR_CARD, fg=COR_TEXTO).pack(anchor="w", pady=(0, 20))
frame_filtro_cal = tk.Frame(aba4, bg=COR_CARD)
frame_filtro_cal.pack(fill="x")
tk.Label(frame_filtro_cal, text="Operador Auditado:", font=FONTE_PEQUENA, bg=COR_CARD, fg=COR_TEXTO_LEVE).grid(row=0, column=0, sticky="w", padx=(0, 10))
combo_func_cal = ttk.Combobox(frame_filtro_cal, state="readonly", font=FONTE_NORMAL, width=35)
combo_func_cal.grid(row=1, column=0, sticky="w", padx=(0, 15))
tk.Label(frame_filtro_cal, text="Ano Base:", font=FONTE_PEQUENA, bg=COR_CARD, fg=COR_TEXTO_LEVE).grid(row=0, column=1, sticky="w")
entry_ano_cal = tk.Entry(frame_filtro_cal, font=FONTE_NORMAL, width=15)
entry_ano_cal.insert(0, str(datetime.now().year))
entry_ano_cal.grid(row=1, column=1, sticky="w", padx=(0, 15))
tk.Button(frame_filtro_cal, text="Processar Matriz", command=atualizar_calendario, bg=COR_PRIMARIA, fg=COR_CARD, font=FONTE_NORMAL, relief="flat", cursor="hand2").grid(row=1, column=2, sticky="sw")

frame_cal = tk.Frame(aba4, bg=COR_CARD)
frame_cal.pack(fill="both", expand=True, pady=15)
scroll_y_cal = ttk.Scrollbar(frame_cal, orient="vertical")
scroll_y_cal.pack(side="right", fill="y")
scroll_x_cal = ttk.Scrollbar(frame_cal, orient="horizontal")
scroll_x_cal.pack(side="bottom", fill="x")

meses = ["Jan", "Fev", "Mar", "Abr", "Mai", "Jun", "Jul", "Ago", "Set", "Out", "Nov", "Dez"]
colunas_cal = ["Dia"] + meses
planilha_cal = ttk.Treeview(frame_cal, columns=colunas_cal, show="headings", yscrollcommand=scroll_y_cal.set, xscrollcommand=scroll_x_cal.set)
planilha_cal.heading("Dia", text="Dia")
planilha_cal.column("Dia", width=50, anchor="center")
for mes in meses:
    planilha_cal.heading(mes, text=mes)
    planilha_cal.column(mes, width=60, anchor="center")
planilha_cal.pack(side="left", fill="both", expand=True)
scroll_y_cal.config(command=planilha_cal.yview)
scroll_x_cal.config(command=planilha_cal.xview)


# ==============================================================================
# ETAPA 6: PONTAPÉ INICIAL DO PROGRAMA (MÓDULO DE INICIAÇÃO)
# ==============================================================================
conectar_db()  # <--- Garante que o banco de dados e as tabelas estão criados antes de qualquer coisa
carregar_funcionarios() # <--- Garante que a caixa de seleção de funcionários na Aba 1 e na Aba 4 já tem os nomes para escolher
atualizar_combos_escala()    # <--- Garante que as 8 caixas recebem os nomes
carregar_escala_completa()   # <--- Garante que a tabela mostra as 52 semanas
janela.mainloop() # <--- Inicia o loop infinito da interface gráfica (sempre deixe esta linha por último)
