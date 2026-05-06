# =============================================================================
# CPF COMPARATOR - Interface Gráfica (Tkinter)
# Versão 3.0 — Normalização, Validação, Comparação, Filtros e Exportação
# =============================================================================
# Como executar:
#   1. pip install pandas openpyxl
#   2. python cpf_comparator_gui.py
# =============================================================================

import os
import re
import sys
import threading
import pandas as pd
from datetime import datetime
import tkinter as tk
from tkinter import ttk, filedialog, messagebox


# =============================================================================
# LÓGICA DE CPF
# =============================================================================

def limpar_cpf(cpf: str) -> str:
    return re.sub(r'\D', '', str(cpf).strip())


def padronizar_cpf(cpf_raw: str) -> dict:
    resultado = {
        'cpf_original' : cpf_raw,
        'cpf_limpo'    : '',
        'cpf_ajustado' : None,
        'cpf_formatado': None,
        'status'       : '',
        'motivo'       : '',
        'ajuste_feito' : False,
    }
    if pd.isna(cpf_raw) or str(cpf_raw).strip() == '':
        resultado['status'] = 'incorrigivel'
        resultado['motivo'] = 'Campo vazio ou nulo'
        return resultado

    cpf_limpo = limpar_cpf(str(cpf_raw))
    resultado['cpf_limpo'] = cpf_limpo
    tamanho = len(cpf_limpo)

    if tamanho == 0:
        resultado['status'] = 'incorrigivel'
        resultado['motivo'] = 'Valor não contém dígitos'
        return resultado

    if tamanho > 11:
        resultado['status'] = 'incorrigivel'
        resultado['motivo'] = f'Possui {tamanho} dígitos — máximo esperado: 11.'
        return resultado

    cpf_padded   = cpf_limpo.zfill(11)
    ajuste_descr = ''

    if tamanho < 11:
        zeros        = 11 - tamanho
        ajuste_descr = (f'{zeros} zero(s) adicionado(s) à esquerda '
                        f'({cpf_limpo} → {cpf_padded})')
        resultado['ajuste_feito'] = True

    resultado['cpf_ajustado'] = cpf_padded

    if cpf_padded == cpf_padded[0] * 11:
        resultado['status'] = 'invalido'
        resultado['motivo'] = 'Todos os dígitos iguais — inválido.'
        return resultado

    soma = sum(int(cpf_padded[i]) * (10 - i) for i in range(9))
    d1   = (soma * 10 % 11) % 10
    soma = sum(int(cpf_padded[i]) * (11 - i) for i in range(10))
    d2   = (soma * 10 % 11) % 10

    if d1 != int(cpf_padded[9]) or d2 != int(cpf_padded[10]):
        resultado['status'] = 'invalido'
        resultado['motivo'] = (
            f'Dígitos verificadores inválidos — '
            f'esperado ...{d1}{d2}, encontrado ...{cpf_padded[9:]}'
            + (f'. {ajuste_descr}' if ajuste_descr else ''))
        return resultado

    cpf_fmt = (f"{cpf_padded[:3]}.{cpf_padded[3:6]}."
               f"{cpf_padded[6:9]}-{cpf_padded[9:]}")
    resultado['cpf_formatado'] = cpf_fmt
    resultado['status'] = 'ajustado' if resultado['ajuste_feito'] else 'ok'
    resultado['motivo'] = ajuste_descr or 'CPF já estava correto'
    return resultado


def normalizar_coluna_cpf(df: pd.DataFrame, coluna: str, origem: str):
    relatorio   = []
    cpfs_finais = []
    for idx, valor in df[coluna].items():
        analise           = padronizar_cpf(valor)
        analise['linha']  = idx + 2
        analise['origem'] = origem
        relatorio.append(analise)
        cpfs_finais.append(
            analise['cpf_ajustado']
            if analise['status'] in ('ok', 'ajustado') else None)
    df_out         = df.copy()
    df_out[coluna] = cpfs_finais
    contadores     = {k: sum(1 for r in relatorio if r['status'] == k)
                      for k in ('ok', 'ajustado', 'invalido', 'incorrigivel')}
    return df_out, relatorio, contadores


def formatar_cpf_saida(cpf: str) -> str:
    if cpf and len(str(cpf)) == 11:
        c = str(cpf)
        return f"{c[:3]}.{c[3:6]}.{c[6:9]}-{c[9:]}"
    return cpf or ''


def detectar_separador(caminho: str) -> str:
    with open(caminho, 'r', encoding='utf-8-sig') as f:
        s = f.read(1024)
    return ';' if s.count(';') >= s.count(',') else ','


def carregar_arquivo(caminho: str) -> pd.DataFrame:
    ext = os.path.splitext(caminho)[1].lower()
    if ext == '.csv':
        return pd.read_csv(caminho, sep=detectar_separador(caminho),
                           encoding='utf-8-sig', dtype=str)
    elif ext in ('.xlsx', '.xls'):
        return pd.read_excel(caminho, dtype=str)
    raise ValueError(f"Formato não suportado: '{ext}'")


def detectar_coluna_cpf(df: pd.DataFrame):
    mapa = {c.lower().strip(): c for c in df.columns}
    for c in ('cpf', 'documento', 'doc', 'tax_id', 'id_fiscal', 'cadastro'):
        if c in mapa:
            return mapa[c]
    return None


def comparar_bases(df_b, col_b, df_c, col_c) -> pd.DataFrame:
    cpfs_crm  = set(df_c[col_c].dropna().unique())
    df_valida = df_b[df_b[col_b].notna()].copy()
    resultado = df_valida[~df_valida[col_b].isin(cpfs_crm)].copy()
    resultado[col_b] = resultado[col_b].apply(formatar_cpf_saida)
    return resultado


def exportar_df(df: pd.DataFrame, caminho: str, fmt: str):
    if fmt == 'excel':
        df.to_excel(caminho, index=False)
    else:
        df.to_csv(caminho, index=False, encoding='utf-8-sig', sep=';')


# =============================================================================
# MOTOR DE FILTROS DINÂMICOS
# =============================================================================

OPS_TEXTO  = ["contém", "não contém", "igual a", "diferente de",
              "começa com", "termina com", "está vazio", "não está vazio"]
OPS_NUMERO = ["igual a", "diferente de", "maior que", "menor que",
              "maior ou igual", "menor ou igual", "entre",
              "está vazio", "não está vazio"]
OPS_DATA   = ["igual a", "diferente de", "após", "antes de",
              "entre", "está vazio", "não está vazio"]


def inferir_tipo_coluna(serie: pd.Series) -> str:
    amostra = serie.dropna().head(50).astype(str)
    try:
        pd.to_numeric(amostra.str.replace(',', '.', regex=False))
        return 'numero'
    except (ValueError, AttributeError):
        pass
    try:
        pd.to_datetime(amostra, dayfirst=True, format='mixed')
        return 'data'
    except (ValueError, TypeError):
        pass
    return 'texto'


def aplicar_filtros(df: pd.DataFrame, filtros: list) -> pd.DataFrame:
    """
    Aplica uma lista de filtros sequencialmente ao DataFrame.
    Cada filtro tem: coluna, operador, valor, valor2, tipo, logica (E/OU).
    """
    if not filtros:
        return df

    mascara_final = None

    for i, f in enumerate(filtros):
        col    = f['coluna']
        op     = f['operador']
        val    = str(f.get('valor',  '') or '').strip()
        val2   = str(f.get('valor2', '') or '').strip()
        tipo   = f.get('tipo',   'texto')
        logica = f.get('logica', 'E')

        serie = df[col].astype(str).str.strip()

        if op == 'está vazio':
            mask = df[col].isna() | (serie == '') | (serie.str.lower() == 'nan')

        elif op == 'não está vazio':
            mask = ~(df[col].isna() | (serie == '') | (serie.str.lower() == 'nan'))

        elif tipo == 'numero':
            col_num = pd.to_numeric(
                df[col].astype(str).str.replace(',', '.', regex=False),
                errors='coerce')
            try:
                v1 = float(val.replace(',', '.'))  if val  else None
                v2 = float(val2.replace(',', '.')) if val2 else None
            except ValueError:
                v1 = v2 = None

            if   op == 'igual a'        : mask = col_num == v1
            elif op == 'diferente de'   : mask = col_num != v1
            elif op == 'maior que'      : mask = col_num >  v1
            elif op == 'menor que'      : mask = col_num <  v1
            elif op == 'maior ou igual' : mask = col_num >= v1
            elif op == 'menor ou igual' : mask = col_num <= v1
            elif op == 'entre'          : mask = (col_num >= v1) & (col_num <= v2)
            else                        : mask = pd.Series([True]*len(df), index=df.index)

        elif tipo == 'data':
            col_dt = pd.to_datetime(df[col], dayfirst=True,
                                    errors='coerce', format='mixed')
            d1 = (pd.to_datetime(val,  dayfirst=True,
                                errors='coerce', format='mixed')
                if val  else None)
            d2 = (pd.to_datetime(val2, dayfirst=True,
                                errors='coerce', format='mixed')
                if val2 else None)

            if   op == 'igual a'      : mask = col_dt == d1
            elif op == 'diferente de' : mask = col_dt != d1
            elif op == 'após'         : mask = col_dt >  d1
            elif op == 'antes de'     : mask = col_dt <  d1
            elif op == 'entre'        : mask = (col_dt >= d1) & (col_dt <= d2)
            else                      : mask = pd.Series([True]*len(df), index=df.index)

        else:  # texto
            s_low = serie.str.lower()
            v_low = val.lower()

            if   op == 'contém'       : mask = s_low.str.contains(v_low, na=False)
            elif op == 'não contém'   : mask = ~s_low.str.contains(v_low, na=False)
            elif op == 'igual a'      : mask = s_low == v_low
            elif op == 'diferente de' : mask = s_low != v_low
            elif op == 'começa com'   : mask = s_low.str.startswith(v_low, na=False)
            elif op == 'termina com'  : mask = s_low.str.endswith(v_low, na=False)
            else                      : mask = pd.Series([True]*len(df), index=df.index)

        if mascara_final is None or i == 0:
            mascara_final = mask
        elif logica == 'OU':
            mascara_final = mascara_final | mask
        else:
            mascara_final = mascara_final & mask

    return df[mascara_final] if mascara_final is not None else df


# =============================================================================
# PALETA E FONTES — Portfolio Demo
# =============================================================================

COR_FUNDO        = "#F2F8F5"
COR_PAINEL       = "#FFFFFF"
COR_BORDA        = "#C2DDD2"
COR_PRIMARIA     = "#004632"
COR_PRIMARIA_HOV = "#006347"
COR_SUCESSO      = "#006347"
COR_ERRO         = "#B00020"
COR_AVISO        = "#8B6000"
COR_AJUSTE       = "#006347"
COR_FILTRO       = "#3D6B55"
COR_FILTRO_HOV   = "#004632"
COR_TEXTO        = "#1C2B25"
COR_TEXTO_SUB    = "#3D6B55"
COR_CAMPO        = "#FFFFFF"
COR_LINHA_PAR    = "#E8F4EE"
COR_LINHA_IMPAR  = "#FFFFFF"
COR_CAB_TAB      = "#004632"

FONTE_TITULO  = ("Arial", 20, "bold")
FONTE_SUBTIT  = ("Arial", 11, "bold")
FONTE_NORMAL  = ("Arial", 10)
FONTE_PEQUENA = ("Arial", 9)
FONTE_MONO    = ("Courier New", 9)


# =============================================================================
# COMPONENTES BASE
# =============================================================================

class BotaoModerno(tk.Button):
    def __init__(self, parent, texto, comando, cor=COR_PRIMARIA,
                 cor_hover=COR_PRIMARIA_HOV, cor_texto="#FFFFFF",
                 largura=None, **kwargs):

        kwargs.setdefault('padx', 14)
        kwargs.setdefault('pady', 6)

        super().__init__(parent, text=texto, command=comando,
                         bg=cor, fg=cor_texto, font=("Arial", 10, "bold"),
                         relief="flat", cursor="hand2",
                         activebackground=cor_hover,
                         activeforeground=cor_texto, **kwargs)
        if largura:
            self.config(width=largura)
        self._cor = cor
        self._hov = cor_hover
        self._fg  = cor_texto
        self.bind("<Enter>", lambda e: self.config(bg=self._hov))
        self.bind("<Leave>", lambda e: self.config(bg=self._cor))

    def desativar(self):
        self.config(state="disabled", bg=COR_BORDA, fg="#8AA89A", cursor="arrow")
        self.unbind("<Enter>")
        self.unbind("<Leave>")

    def ativar(self, cor=None):
        self._cor = cor or self._cor
        self.config(state="normal", bg=self._cor, fg=self._fg, cursor="hand2")
        self.bind("<Enter>", lambda e: self.config(bg=self._hov))
        self.bind("<Leave>", lambda e: self.config(bg=self._cor))


class CartaoArquivo(tk.Frame):
    def __init__(self, parent, titulo, icone, **kwargs):
        # Outer frame provides the 4px left border in COR_PRIMARIA
        super().__init__(parent, bg=COR_PRIMARIA, **kwargs)
        self.df      = None
        self.caminho = None

        # Inner white content frame
        inner = tk.Frame(self, bg=COR_PAINEL, padx=14, pady=12,
                         highlightbackground=COR_BORDA,
                         highlightthickness=1)
        inner.pack(fill="both", expand=True, padx=(4, 0))

        # Title row
        cab = tk.Frame(inner, bg=COR_PAINEL)
        cab.pack(fill="x", pady=(0, 4))
        tk.Label(cab, text=titulo, font=FONTE_SUBTIT,
                 bg=COR_PAINEL, fg=COR_PRIMARIA).pack(side="left")

        self.lbl_st = tk.Label(inner, text="Nenhum arquivo selecionado",
                               font=FONTE_PEQUENA, bg=COR_PAINEL,
                               fg="#8AA89A")
        self.lbl_st.pack(anchor="w", pady=(0, 6))

        # Entry + browse button
        cf = tk.Frame(inner, bg=COR_PAINEL)
        cf.pack(fill="x", pady=(0, 6))
        self.var_cam = tk.StringVar()
        tk.Entry(cf, textvariable=self.var_cam, font=FONTE_PEQUENA,
                 bg=COR_CAMPO, fg=COR_TEXTO, insertbackground=COR_TEXTO,
                 relief="flat", highlightbackground=COR_BORDA,
                 highlightthickness=1).pack(side="left", fill="x",
                                            expand=True, ipady=5, padx=(0, 6))
        BotaoModerno(cf, "Procurar", self._abrir,
                     cor=COR_PAINEL, cor_hover="#E8F4EE",
                     cor_texto=COR_PRIMARIA,
                     highlightbackground=COR_PRIMARIA,
                     highlightthickness=1).pack(side="right")

        # Column selector
        sf = tk.Frame(inner, bg=COR_PAINEL)
        sf.pack(fill="x")
        tk.Label(sf, text="Coluna CPF:", font=FONTE_PEQUENA,
                 bg=COR_PAINEL, fg=COR_TEXTO_SUB).pack(side="left", padx=(0, 6))
        self.var_col = tk.StringVar(value="— carregue um arquivo —")
        self.combo   = ttk.Combobox(sf, textvariable=self.var_col,
                                    state="disabled", font=FONTE_PEQUENA,
                                    width=24)
        self.combo.pack(side="left")
        self.lbl_col = tk.Label(sf, text="", font=FONTE_PEQUENA, bg=COR_PAINEL)
        self.lbl_col.pack(side="left", padx=6)

    def _abrir(self):
        p = filedialog.askopenfilename(
            title="Selecionar arquivo",
            filetypes=[("Suportados", "*.csv *.xlsx *.xls"),
                       ("CSV", "*.csv"), ("Excel", "*.xlsx *.xls")])
        if p:
            self._carregar(p)

    def _carregar(self, caminho):
        try:
            self.df      = carregar_arquivo(caminho)
            self.caminho = caminho
            self.var_cam.set(caminho)
            cols = list(self.df.columns)
            self.combo.config(values=cols, state="readonly")
            det = detectar_coluna_cpf(self.df)
            if det:
                self.var_col.set(det)
                self.lbl_col.config(text="Auto-detectada", fg=COR_SUCESSO)
            else:
                self.var_col.set(cols[0])
                self.lbl_col.config(text="Selecione manualmente", fg=COR_AVISO)
            self.lbl_st.config(
                text=f"{len(self.df)} registros  •  "
                     f"{len(cols)} colunas  •  {os.path.basename(caminho)}",
                fg=COR_SUCESSO)
            self.combo.bind("<<ComboboxSelected>>",
                            lambda e: self.lbl_col.config(
                                text="Selecionada", fg=COR_SUCESSO))
        except Exception as e:
            messagebox.showerror("Erro ao carregar", str(e))
            self.lbl_st.config(text="Erro ao carregar", fg=COR_ERRO)

    def get_dados(self):
        col = self.var_col.get()
        return self.df, (col if "carregue" not in col else None)


class PainelLog(tk.Frame):
    def __init__(self, parent, **kwargs):
        super().__init__(parent, bg="#E8F4EE",
                         highlightbackground=COR_BORDA,
                         highlightthickness=1, **kwargs)
        self.text = tk.Text(self, bg="#E8F4EE", fg=COR_TEXTO,
                            font=FONTE_MONO, relief="flat",
                            state="disabled", wrap="word", padx=10, pady=8)
        sc = tk.Scrollbar(self, command=self.text.yview,
                          bg="#E8F4EE", troughcolor=COR_BORDA)
        self.text.config(yscrollcommand=sc.set)
        sc.pack(side="right", fill="y")
        self.text.pack(side="left", fill="both", expand=True)
        for tag, cor, bold in [
            ("info",     COR_TEXTO,    False),
            ("ok",       COR_SUCESSO,  False),
            ("erro",     COR_ERRO,     False),
            ("aviso",    COR_AVISO,    False),
            ("ajuste",   COR_SUCESSO,  False),
            ("filtro",   COR_FILTRO,   False),
            ("titulo",   COR_PRIMARIA, True),
            ("destaque", COR_PRIMARIA, True),
        ]:
            fn = ("Courier New", 9, "bold") if bold else FONTE_MONO
            self.text.tag_config(tag, foreground=cor, font=fn)

    def log(self, msg, tipo="info"):
        self.text.config(state="normal")
        h = datetime.now().strftime("%H:%M:%S")
        self.text.insert("end", f"[{h}] {msg}\n", tipo)
        self.text.see("end")
        self.text.config(state="disabled")

    def limpar(self):
        self.text.config(state="normal")
        self.text.delete("1.0", "end")
        self.text.config(state="disabled")


class TabelaInterativa(tk.Frame):
    def __init__(self, parent, **kwargs):
        super().__init__(parent, bg=COR_FUNDO, **kwargs)
        self._construir()

    def _construir(self):
        st = ttk.Style()
        st.theme_use("clam")
        st.configure("App.Treeview",
                     background=COR_LINHA_IMPAR,
                     fieldbackground=COR_LINHA_IMPAR,
                     foreground=COR_TEXTO, font=FONTE_PEQUENA, rowheight=26)
        st.configure("App.Treeview.Heading",
                     background=COR_CAB_TAB, foreground="#FFFFFF",
                     font=("Arial", 9, "bold"), relief="flat")
        st.map("App.Treeview",
               background=[("selected", COR_PRIMARIA)],
               foreground=[("selected", "#FFFFFF")])

        fr = tk.Frame(self, bg=COR_FUNDO)
        fr.pack(fill="both", expand=True)
        self.tree = ttk.Treeview(fr, style="App.Treeview",
                                 show="headings", selectmode="browse")
        sv = ttk.Scrollbar(fr, orient="vertical",  command=self.tree.yview)
        sh = ttk.Scrollbar(fr, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=sv.set, xscrollcommand=sh.set)
        sv.pack(side="right",  fill="y")
        sh.pack(side="bottom", fill="x")
        self.tree.pack(side="left", fill="both", expand=True)
        self.tree.tag_configure("par",   background=COR_LINHA_PAR)
        self.tree.tag_configure("impar", background=COR_LINHA_IMPAR)
        self.lbl_rod = tk.Label(self, text="", font=FONTE_PEQUENA,
                                bg=COR_FUNDO, fg=COR_TEXTO_SUB)
        self.lbl_rod.pack(anchor="e", padx=4, pady=4)

    def popular(self, df: pd.DataFrame):
        self.tree.delete(*self.tree.get_children())
        self.tree["columns"] = []
        if df is None or df.empty:
            self.lbl_rod.config(text="Nenhum registro.")
            return
        cols = list(df.columns)
        self.tree["columns"] = cols
        for col in cols:
            larg = min(max(df[col].astype(str).str.len().max() * 7,
                           len(col) * 8, 90), 260)
            self.tree.heading(col, text=col.upper())
            self.tree.column(col, anchor="w", width=larg, minwidth=70)
        for i, (_, row) in enumerate(df.iterrows()):
            tag = "par" if i % 2 == 0 else "impar"
            self.tree.insert("", "end", values=list(row), tags=(tag,))
        self.lbl_rod.config(text=f"{len(df)} registro(s)")

    def limpar(self):
        self.tree.delete(*self.tree.get_children())
        self.tree["columns"] = []
        self.lbl_rod.config(text="")


class PainelContadores(tk.Frame):
    def __init__(self, parent, **kwargs):
        super().__init__(parent, bg=COR_FUNDO, **kwargs)
        self._vars = {}
        for chave, rot, cor in [
            ("ok",           "Corretos",      COR_SUCESSO),
            ("ajustado",     "Ajustados",     "#3D6B55"),
            ("invalido",     "Inválidos",     COR_ERRO),
            ("incorrigivel", "Incorrigíveis", COR_AVISO),
        ]:
            c = tk.Frame(self, bg=COR_PAINEL, padx=12, pady=8,
                         highlightbackground=cor, highlightthickness=1)
            c.pack(side="left", fill="x", expand=True, padx=3)
            v = tk.StringVar(value="—")
            tk.Label(c, textvariable=v, font=("Arial", 17, "bold"),
                     bg=COR_PAINEL, fg=cor).pack()
            tk.Label(c, text=rot, font=FONTE_PEQUENA,
                     bg=COR_PAINEL, fg=COR_TEXTO_SUB).pack()
            self._vars[chave] = v

    def atualizar(self, cnt):
        for k, v in self._vars.items():
            v.set(str(cnt.get(k, 0)))

    def resetar(self):
        for v in self._vars.values():
            v.set("—")


# =============================================================================
# PAINEL DE FILTROS DINÂMICOS
# =============================================================================

class LinhaFiltro(tk.Frame):
    """
    Uma linha de filtro com:
      [lógica E/OU] [coluna] [operador] [valor] [até valor2] [remover]
    O campo valor2 só aparece quando o operador é 'entre'.
    """

    def __init__(self, parent, colunas, tipos, on_remover,
                 indice, callback_preview, **kwargs):
        super().__init__(parent, bg=COR_PAINEL, pady=3, **kwargs)
        self._tipos            = tipos
        self._on_remover       = on_remover
        self._indice           = indice
        self._callback_preview = callback_preview

        # Lógica E / OU — oculta na primeira linha
        self.var_logica = tk.StringVar(value="E")
        self.combo_logica = ttk.Combobox(self, textvariable=self.var_logica,
                                         values=["E", "OU"],
                                         state="readonly",
                                         font=FONTE_PEQUENA, width=4)
        if indice > 0:
            self.combo_logica.pack(side="left", padx=(0, 4))

        # Coluna
        self.var_col = tk.StringVar()
        self.combo_col = ttk.Combobox(self, textvariable=self.var_col,
                                      values=colunas, state="readonly",
                                      font=FONTE_PEQUENA, width=13)
        self.combo_col.pack(side="left", padx=(0, 4))
        if colunas:
            self.combo_col.current(0)
        self.combo_col.bind("<<ComboboxSelected>>", self._on_col)

        # Operador
        self.var_op = tk.StringVar()
        self.combo_op = ttk.Combobox(self, textvariable=self.var_op,
                                     state="readonly",
                                     font=FONTE_PEQUENA, width=16)
        self.combo_op.pack(side="left", padx=(0, 4))
        self.combo_op.bind("<<ComboboxSelected>>", self._on_op)

        # Valor 1
        self.var_val = tk.StringVar()
        self.entry_val = tk.Entry(self, textvariable=self.var_val,
                                  font=FONTE_PEQUENA, bg=COR_CAMPO,
                                  fg=COR_TEXTO, insertbackground=COR_TEXTO,
                                  relief="flat",
                                  highlightbackground=COR_BORDA,
                                  highlightthickness=1, width=13)
        self.entry_val.pack(side="left", ipady=4, padx=(0, 2))
        self.var_val.trace_add("write", lambda *a: self._callback_preview())

        # "até" + Valor 2
        self.lbl_ate = tk.Label(self, text="até", font=FONTE_PEQUENA,
                                bg=COR_PAINEL, fg=COR_TEXTO_SUB)
        self.var_val2  = tk.StringVar()
        self.entry_val2 = tk.Entry(self, textvariable=self.var_val2,
                                   font=FONTE_PEQUENA, bg=COR_CAMPO,
                                   fg=COR_TEXTO, insertbackground=COR_TEXTO,
                                   relief="flat",
                                   highlightbackground=COR_BORDA,
                                   highlightthickness=1, width=10)
        self.var_val2.trace_add("write", lambda *a: self._callback_preview())

        # Botão remover
        BotaoModerno(self, "X", lambda: self._on_remover(self),
                     cor=COR_BORDA, cor_hover=COR_ERRO,
                     cor_texto=COR_TEXTO,
                     padx=8, pady=4).pack(side="left", padx=(4, 0))

        self._atualizar_ops()

    def _tipo_atual(self):
        return self._tipos.get(self.var_col.get(), 'texto')

    def _atualizar_ops(self):
        tipo = self._tipo_atual()
        ops  = (OPS_NUMERO if tipo == 'numero'
                else OPS_DATA if tipo == 'data'
                else OPS_TEXTO)
        self.combo_op.config(values=ops)
        self.combo_op.current(0)
        self._on_op()

    def _on_col(self, event=None):
        self._atualizar_ops()
        self._callback_preview()

    def _on_op(self, event=None):
        op = self.var_op.get()
        sem_val = ('está vazio', 'não está vazio')
        if op in sem_val:
            self.entry_val.pack_forget()
            self.lbl_ate.pack_forget()
            self.entry_val2.pack_forget()
        elif op == 'entre':
            self.entry_val.pack(side="left", ipady=4, padx=(0, 2))
            self.lbl_ate.pack(side="left", padx=4)
            self.entry_val2.pack(side="left", ipady=4)
        else:
            self.entry_val.pack(side="left", ipady=4, padx=(0, 2))
            self.lbl_ate.pack_forget()
            self.entry_val2.pack_forget()
        self._callback_preview()

    def get_filtro(self):
        return {
            'coluna'  : self.var_col.get(),
            'operador': self.var_op.get(),
            'valor'   : self.var_val.get(),
            'valor2'  : self.var_val2.get(),
            'tipo'    : self._tipo_atual(),
            'logica'  : self.var_logica.get(),
        }


class PainelFiltros(tk.Frame):
    """
    Painel completo de filtros com área rolável, preview em tempo real
    e botões para adicionar/limpar filtros.
    """

    def __init__(self, parent, callback_preview, **kwargs):
        super().__init__(parent, bg=COR_FUNDO, **kwargs)
        self._df               = None
        self._colunas          = []
        self._tipos            = {}
        self._linhas           = []
        self._callback_preview = callback_preview

        # Cabeçalho
        cab = tk.Frame(self, bg=COR_FUNDO)
        cab.pack(fill="x", pady=(0, 5))
        tk.Label(cab, text="Filtros de Exportação",
                 font=FONTE_SUBTIT, bg=COR_FUNDO,
                 fg=COR_PRIMARIA).pack(side="left")
        BotaoModerno(cab, "Limpar todos", self.limpar_filtros,
                     cor=COR_PAINEL, cor_hover="#FFE5E5",
                     cor_texto=COR_ERRO,
                     highlightbackground=COR_ERRO,
                     highlightthickness=1
                     ).pack(side="right", padx=(4, 0))
        BotaoModerno(cab, "+ Adicionar filtro", self.adicionar_linha,
                     cor=COR_PRIMARIA, cor_hover=COR_PRIMARIA_HOV
                     ).pack(side="right", padx=(0, 4))

        # Área rolável
        container = tk.Frame(self, bg=COR_PAINEL,
                             highlightbackground=COR_BORDA,
                             highlightthickness=1)
        container.pack(fill="both", expand=True)

        self.canvas = tk.Canvas(container, bg=COR_PAINEL,
                                highlightthickness=0, height=150)
        sc = tk.Scrollbar(container, orient="vertical",
                          command=self.canvas.yview)
        self.canvas.configure(yscrollcommand=sc.set)
        sc.pack(side="right", fill="y")
        self.canvas.pack(side="left", fill="both", expand=True)

        self.frame_linhas = tk.Frame(self.canvas, bg=COR_PAINEL)
        self._win_id = self.canvas.create_window(
            (0, 0), window=self.frame_linhas, anchor="nw")

        self.frame_linhas.bind("<Configure>",
                               lambda e: self.canvas.configure(
                                   scrollregion=self.canvas.bbox("all")))
        self.canvas.bind("<Configure>",
                         lambda e: self.canvas.itemconfig(
                             self._win_id, width=e.width))

        # Placeholder
        self.lbl_vazio = tk.Label(
            self.frame_linhas,
            text="Nenhum filtro adicionado. "
                 "Clique em '+ Adicionar filtro' para começar.",
            font=FONTE_PEQUENA, bg=COR_PAINEL,
            fg="#8AA89A", pady=18)
        self.lbl_vazio.pack()

        # Rodapé com preview
        rod = tk.Frame(self, bg=COR_FUNDO)
        rod.pack(fill="x", pady=(5, 0))
        self.lbl_dica = tk.Label(
            rod,
            text="Execute a comparação para habilitar os filtros.",
            font=FONTE_PEQUENA, bg=COR_FUNDO, fg="#8AA89A")
        self.lbl_dica.pack(side="left")
        self.var_preview = tk.StringVar(value="")
        tk.Label(rod, textvariable=self.var_preview,
                 font=("Arial", 10, "bold"),
                 bg=COR_FUNDO, fg=COR_FILTRO).pack(side="right")

    def carregar_colunas(self, df: pd.DataFrame):
        self._df      = df
        self._colunas = list(df.columns)
        self._tipos   = {col: inferir_tipo_coluna(df[col])
                         for col in self._colunas}
        for linha in self._linhas:
            col_atual = linha.var_col.get()
            linha.combo_col.config(values=self._colunas)
            if col_atual not in self._colunas and self._colunas:
                linha.combo_col.current(0)
                linha._atualizar_ops()
        self.lbl_dica.config(
            text="Filtros ativos — preview atualizado em tempo real.",
            fg=COR_TEXTO_SUB)
        self._atualizar_preview()

    def adicionar_linha(self):
        if not self._colunas:
            messagebox.showinfo(
                "Atenção",
                "Execute a comparação primeiro para carregar "
                "as colunas disponíveis.")
            return
        if self.lbl_vazio.winfo_ismapped():
            self.lbl_vazio.pack_forget()

        idx   = len(self._linhas)
        linha = LinhaFiltro(
            self.frame_linhas,
            colunas=self._colunas,
            tipos=self._tipos,
            on_remover=self._remover,
            indice=idx,
            callback_preview=self._atualizar_preview,
        )
        linha.pack(fill="x", padx=8, pady=2)
        self._linhas.append(linha)
        self.canvas.configure(scrollregion=self.canvas.bbox("all"))
        self._atualizar_preview()

    def _remover(self, linha):
        linha.pack_forget()
        linha.destroy()
        self._linhas.remove(linha)
        if not self._linhas:
            self.lbl_vazio.pack()
        self._atualizar_preview()

    def limpar_filtros(self):
        for l in self._linhas[:]:
            l.pack_forget()
            l.destroy()
        self._linhas.clear()
        self.lbl_vazio.pack()
        self.var_preview.set("")
        self._atualizar_preview()

    def get_filtros(self):
        return [l.get_filtro() for l in self._linhas]

    def _atualizar_preview(self):
        if self._df is None:
            return
        try:
            filtros = self.get_filtros()
            if not filtros:
                n = len(self._df)
                self.var_preview.set(f"Total sem filtros: {n} registro(s)")
                self._callback_preview(self._df.copy())
                return
            df_fil = aplicar_filtros(self._df, filtros)
            total  = len(self._df)
            filt   = len(df_fil)
            pct    = (filt / total * 100) if total > 0 else 0
            self.var_preview.set(
                f"Preview: {filt} de {total} ({pct:.1f}%)")
            self._callback_preview(df_fil)
        except Exception:
            self.var_preview.set("— erro ao aplicar filtros —")

    def aplicar(self, df: pd.DataFrame) -> pd.DataFrame:
        return aplicar_filtros(df, self.get_filtros())


# =============================================================================
# JANELA DE CONFIRMAÇÃO DE EXPORTAÇÃO
# =============================================================================

def janela_confirmacao(parent, filtros: list,
                       df_export: pd.DataFrame) -> bool:
    """
    Exibe modal com resumo dos filtros ativos e quantidade de registros.
    Retorna True se o usuário confirmar, False se cancelar.
    """
    win = tk.Toplevel(parent)
    win.title("Confirmar exportação")
    win.configure(bg=COR_FUNDO)
    win.resizable(False, False)
    win.grab_set()
    win.update_idletasks()
    x = parent.winfo_x() + (parent.winfo_width()  - 500) // 2
    y = parent.winfo_y() + (parent.winfo_height() - 460) // 2
    win.geometry(f"500x460+{x}+{y}")

    confirmado = tk.BooleanVar(value=False)

    # Cabeçalho
    cab = tk.Frame(win, bg=COR_PRIMARIA, pady=14)
    cab.pack(fill="x")
    tk.Label(cab, text="Confirmar Exportação",
             font=FONTE_SUBTIT, bg=COR_PRIMARIA, fg="#FFFFFF").pack(padx=20)

    corpo = tk.Frame(win, bg=COR_FUNDO, padx=20, pady=14)
    corpo.pack(fill="both", expand=True)

    # Card de quantidade
    card_qtd = tk.Frame(corpo, bg=COR_PAINEL, padx=14, pady=12,
                        highlightbackground=COR_SUCESSO, highlightthickness=1)
    card_qtd.pack(fill="x", pady=(0, 14))
    tk.Label(card_qtd, text=str(len(df_export)),
             font=("Arial", 30, "bold"),
             bg=COR_PAINEL, fg=COR_SUCESSO).pack()
    tk.Label(card_qtd, text="registro(s) serão exportados",
             font=FONTE_NORMAL, bg=COR_PAINEL, fg=COR_TEXTO_SUB).pack()

    # Resumo dos filtros
    tk.Label(corpo, text="Filtros aplicados:",
             font=FONTE_SUBTIT, bg=COR_FUNDO, fg=COR_TEXTO).pack(anchor="w")

    frame_filtros = tk.Frame(corpo, bg=COR_PAINEL,
                             highlightbackground=COR_BORDA,
                             highlightthickness=1)
    frame_filtros.pack(fill="both", expand=True, pady=(4, 14))

    txt = tk.Text(frame_filtros, bg=COR_PAINEL, fg=COR_TEXTO,
                  font=FONTE_MONO, relief="flat", state="normal",
                  wrap="word", padx=10, pady=8, height=8)
    txt.tag_config("filtro",  foreground=COR_FILTRO)
    txt.tag_config("sub",     foreground=COR_TEXTO_SUB)
    txt.tag_config("ok",      foreground=COR_SUCESSO)
    txt.pack(fill="both", expand=True)

    if not filtros:
        txt.insert("end", "Nenhum filtro ativo — todos os registros serão exportados.\n", "sub")
    else:
        for i, f in enumerate(filtros, 1):
            logica_txt = f"  {f['logica']}  " if i > 1 else "      "
            val_txt    = f['valor']
            if f['operador'] == 'entre' and f.get('valor2'):
                val_txt += f" até {f['valor2']}"
            elif f['operador'] in ('está vazio', 'não está vazio'):
                val_txt = ''
            linha_txt = (f"{logica_txt}[{i}] {f['coluna']}  "
                         f"{f['operador']}  {val_txt}\n")
            txt.insert("end", linha_txt, "filtro")

    txt.insert("end", f"\nColunas no arquivo: "
               f"{', '.join(df_export.columns.tolist())}", "sub")
    txt.config(state="disabled")

    # Botões
    btns = tk.Frame(corpo, bg=COR_FUNDO)
    btns.pack(fill="x")

    def confirmar():
        confirmado.set(True)
        win.destroy()

    def cancelar():
        confirmado.set(False)
        win.destroy()

    BotaoModerno(btns, "Confirmar e exportar", confirmar,
                 cor=COR_PRIMARIA, cor_hover=COR_PRIMARIA_HOV,
                 largura=22).pack(side="left")
    BotaoModerno(btns, "Cancelar", cancelar,
                 cor=COR_PAINEL, cor_hover="#FFE5E5",
                 cor_texto=COR_ERRO,
                 highlightbackground=COR_ERRO,
                 highlightthickness=1,
                 largura=14).pack(side="right")

    win.wait_window()
    return confirmado.get()


# =============================================================================
# JANELA PRINCIPAL
# =============================================================================

class AppComparador(tk.Tk):

    def __init__(self):
        super().__init__()
        self.title("CPF Comparator  v3.0  —  Base Bruta vs CRM")
        self.geometry("1200x860")
        self.minsize(1000, 700)
        self.configure(bg=COR_FUNDO)
        self.resizable(True, True)
        self.update_idletasks()
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        self.geometry(f"+{(sw-1200)//2}+{(sh-860)//2}")

        self.df_resultado    = None
        self.df_filtrado     = None
        self.relatorio_bruta = []
        self.relatorio_crm   = []

        self._aplicar_estilos_ttk()
        self._construir()

    def _aplicar_estilos_ttk(self):
        st = ttk.Style()
        st.configure("TCombobox",
                     fieldbackground=COR_CAMPO,
                     background=COR_CAMPO,
                     foreground=COR_TEXTO,
                     selectbackground=COR_PRIMARIA,
                     selectforeground="#FFFFFF")
        st.configure("TRadiobutton",
                     background=COR_FUNDO,
                     foreground=COR_TEXTO,
                     font=FONTE_NORMAL)
        st.configure("TProgressbar",
                     background=COR_PRIMARIA,
                     troughcolor=COR_BORDA)
        st.configure("TScrollbar",
                     background=COR_BORDA,
                     troughcolor="#E8F4EE",
                     arrowcolor=COR_PRIMARIA)

    # -------------------------------------------------------------------------

    def _construir(self):
        self._topo()
        self._central()
        self._rodape()

    def _topo(self):
        header_frame = tk.Frame(self, bg=COR_PRIMARIA, pady=14)
        header_frame.pack(fill="x")

        inner = tk.Frame(header_frame, bg=COR_PRIMARIA)
        inner.pack(side="left", padx=24, fill="y")

        # Logo opcional (requer Pillow)
        logo_path = os.path.join(
            os.path.dirname(os.path.abspath(__file__)), 'icon-sem-fundo.png')
        if os.path.exists(logo_path):
            try:
                from PIL import Image as PILImage, ImageTk
                img = PILImage.open(logo_path).convert('RGBA')
                img.thumbnail((48, 48), PILImage.LANCZOS)
                bg_img = PILImage.new('RGBA', img.size, '#004632FF')
                bg_img.paste(img, mask=img.split()[3])
                self._logo_img = ImageTk.PhotoImage(bg_img.convert('RGB'))
                tk.Label(inner, image=self._logo_img,
                         bg=COR_PRIMARIA).pack(side='left', padx=(0, 14))
            except Exception:
                pass

        # Título e subtítulo
        text_frame = tk.Frame(inner, bg=COR_PRIMARIA)
        text_frame.pack(side="left", fill="y")
        tk.Label(text_frame, text="CPF Comparator",
                 font=FONTE_TITULO, bg=COR_PRIMARIA,
                 fg="#FFFFFF").pack(anchor="w")
        tk.Label(text_frame,
                 text="Normalização  •  Validação  •  "
                      "Comparação  •  Filtros dinâmicos  •  Exportação",
                 font=FONTE_PEQUENA, bg=COR_PRIMARIA,
                 fg="#A8D4BE").pack(anchor="w")

        # Separador
        tk.Frame(self, bg=COR_BORDA, height=2).pack(fill="x")

    def _central(self):
        c = tk.Frame(self, bg=COR_FUNDO)
        c.pack(fill="both", expand=True, padx=20, pady=10)

        esq = tk.Frame(c, bg=COR_FUNDO, width=370)
        esq.pack(side="left", fill="y", padx=(0, 10))
        esq.pack_propagate(False)
        self._painel_esq(esq)

        tk.Frame(c, bg=COR_BORDA, width=2).pack(side="left", fill="y")

        dir_ = tk.Frame(c, bg=COR_FUNDO)
        dir_.pack(side="left", fill="both", expand=True, padx=(10, 0))
        self._painel_dir(dir_)

    def _painel_esq(self, p):
        self.cartao_bruta = CartaoArquivo(
            p, "Passo 1 — Base de Dados Bruta", "")
        self.cartao_bruta.pack(fill="x", pady=(0, 10))

        self.cartao_crm = CartaoArquivo(p, "Passo 2 — Lista CRM", "")
        self.cartao_crm.pack(fill="x", pady=(0, 10))

        tk.Frame(p, bg=COR_BORDA, height=2).pack(fill="x", pady=6)

        tk.Label(p, text="Passo 3 — Exportação", font=FONTE_SUBTIT,
                 bg=COR_FUNDO, fg=COR_PRIMARIA).pack(anchor="w", pady=(4, 6))

        rf = tk.Frame(p, bg=COR_FUNDO)
        rf.pack(fill="x")
        tk.Label(rf, text="Formato:", font=FONTE_NORMAL,
                 bg=COR_FUNDO, fg=COR_TEXTO).pack(side="left", padx=(0, 8))
        self.var_fmt = tk.StringVar(value="csv")
        ttk.Radiobutton(rf, text="CSV",
                        variable=self.var_fmt, value="csv").pack(side="left", padx=3)
        ttk.Radiobutton(rf, text="Excel",
                        variable=self.var_fmt, value="excel").pack(side="left", padx=3)

        tk.Label(p, text="Pasta de destino:", font=FONTE_NORMAL,
                 bg=COR_FUNDO, fg=COR_TEXTO).pack(anchor="w", pady=(10, 3))
        pf = tk.Frame(p, bg=COR_FUNDO)
        pf.pack(fill="x")
        self.var_pasta = tk.StringVar(
            value=os.path.join(os.getcwd(), "resultados"))
        tk.Entry(pf, textvariable=self.var_pasta, font=FONTE_PEQUENA,
                 bg=COR_CAMPO, fg=COR_TEXTO, insertbackground=COR_TEXTO,
                 relief="flat", highlightbackground=COR_BORDA,
                 highlightthickness=1).pack(side="left", fill="x",
                                            expand=True, ipady=5, padx=(0, 6))
        BotaoModerno(pf, "...", self._pasta_destino,
                     cor=COR_PAINEL, cor_hover="#E8F4EE",
                     cor_texto=COR_PRIMARIA,
                     highlightbackground=COR_PRIMARIA,
                     highlightthickness=1,
                     largura=3).pack(side="right")

        tk.Frame(p, bg=COR_FUNDO, height=10).pack()
        tk.Frame(p, bg=COR_BORDA, height=2).pack(fill="x", pady=4)

        self.btn_comparar = BotaoModerno(
            p, "INICIAR COMPARAÇÃO", self._iniciar, largura=28)
        self.btn_comparar.pack(fill="x", pady=(6, 5))

        self.btn_exportar = BotaoModerno(
            p, "EXPORTAR COM FILTROS", self._exportar,
            cor=COR_SUCESSO, cor_hover="#004d38", largura=28)
        self.btn_exportar.pack(fill="x", pady=(0, 5))
        self.btn_exportar.desativar()

        BotaoModerno(p, "Gerar arquivos de exemplo",
                     self._gerar_exemplos,
                     cor=COR_PAINEL, cor_hover="#E8F4EE",
                     cor_texto=COR_TEXTO_SUB,
                     highlightbackground=COR_BORDA,
                     highlightthickness=1,
                     largura=28).pack(fill="x")

    def _painel_dir(self, p):
        # Contadores
        tk.Label(p, text="Resumo da Normalização",
                 font=FONTE_SUBTIT, bg=COR_FUNDO,
                 fg=COR_PRIMARIA).pack(anchor="w", pady=(0, 4))
        self.cnt_bruta = PainelContadores(p)
        self.cnt_bruta.pack(fill="x", pady=(0, 2))
        tk.Label(p, text="Base Bruta", font=FONTE_PEQUENA,
                 bg=COR_FUNDO, fg=COR_TEXTO_SUB).pack(anchor="w")
        self.cnt_crm = PainelContadores(p)
        self.cnt_crm.pack(fill="x", pady=(4, 0))
        tk.Label(p, text="CRM", font=FONTE_PEQUENA,
                 bg=COR_FUNDO, fg=COR_TEXTO_SUB).pack(anchor="w")

        tk.Frame(p, bg=COR_BORDA, height=2).pack(fill="x", pady=8)

        # Painel de filtros
        self.painel_filtros = PainelFiltros(
            p, callback_preview=self._on_preview)
        self.painel_filtros.pack(fill="x", pady=(0, 8))

        tk.Frame(p, bg=COR_BORDA, height=2).pack(fill="x", pady=4)

        # Abas
        style = ttk.Style()
        style.configure("TNotebook",     background=COR_FUNDO, borderwidth=0)
        style.configure("TNotebook.Tab", background="#E8F4EE",
                        foreground=COR_TEXTO_SUB, padding=[12, 5],
                        font=FONTE_PEQUENA)
        style.map("TNotebook.Tab",
                  background=[("selected", COR_PRIMARIA)],
                  foreground=[("selected", "#FFFFFF")])

        nb = ttk.Notebook(p)
        nb.pack(fill="both", expand=True)
        self.notebook = nb

        def aba(titulo, subtitulo=""):
            f = tk.Frame(nb, bg=COR_FUNDO)
            nb.add(f, text=f"  {titulo}  ")
            cab = tk.Frame(f, bg=COR_FUNDO)
            cab.pack(fill="x", pady=(6, 0))
            tk.Label(cab, text=titulo.strip(),
                     font=FONTE_SUBTIT, bg=COR_FUNDO,
                     fg=COR_TEXTO).pack(side="left")
            if subtitulo:
                tk.Label(cab, text=f"  —  {subtitulo}",
                         font=FONTE_PEQUENA, bg=COR_FUNDO,
                         fg=COR_TEXTO_SUB).pack(side="left")
            return f

        a1 = aba("Resultado Filtrado",
                 "Atualizado em tempo real com os filtros")
        self.tabela_resultado = TabelaInterativa(a1)
        self.tabela_resultado.pack(fill="both", expand=True, pady=(4, 0))

        a2 = aba("Todos os Ausentes",
                 "Sem filtros — total bruto da comparação")
        self.tabela_todos = TabelaInterativa(a2)
        self.tabela_todos.pack(fill="both", expand=True, pady=(4, 0))

        a3 = aba("CPFs Ajustados",
                 "Padding de zeros aplicado com sucesso")
        self.tabela_ajust = TabelaInterativa(a3)
        self.tabela_ajust.pack(fill="both", expand=True, pady=(4, 0))

        a4 = aba("CPFs Invalidos",
                 "Registros ignorados na comparação")
        self.tabela_inv = TabelaInterativa(a4)
        self.tabela_inv.pack(fill="both", expand=True, pady=(4, 0))

        a5 = aba("Log")
        BotaoModerno(a5, "Limpar", lambda: self.log.limpar(),
                     cor=COR_PAINEL, cor_hover="#FFE5E5",
                     cor_texto=COR_ERRO,
                     highlightbackground=COR_BORDA,
                     highlightthickness=1
                     ).pack(anchor="e", pady=4)
        self.log = PainelLog(a5)
        self.log.pack(fill="both", expand=True)

    def _rodape(self):
        f = tk.Frame(self, bg=COR_PAINEL, pady=6,
                     highlightbackground=COR_BORDA, highlightthickness=1)
        f.pack(fill="x", side="bottom")
        self.lbl_rod = tk.Label(
            f, text="Pronto. Carregue os arquivos para começar.",
            font=FONTE_PEQUENA, bg=COR_PAINEL, fg=COR_TEXTO_SUB)
        self.lbl_rod.pack(side="left", padx=16)
        self.progress = ttk.Progressbar(f, mode="indeterminate", length=160)
        self.progress.pack(side="right", padx=16)

    # -------------------------------------------------------------------------
    # AÇÕES
    # -------------------------------------------------------------------------

    def _pasta_destino(self):
        p = filedialog.askdirectory(title="Pasta de destino")
        if p:
            self.var_pasta.set(p)

    def _status(self, txt, cor=COR_TEXTO_SUB):
        self.lbl_rod.config(text=txt, fg=cor)
        self.update_idletasks()

    def _on_preview(self, df_filtrado=None):
        """Atualiza a aba 'Resultado Filtrado' em tempo real."""
        if df_filtrado is not None:
            self.df_filtrado = df_filtrado
            self.after(0, self.tabela_resultado.popular, df_filtrado)

    def _iniciar(self):
        df_b, col_b = self.cartao_bruta.get_dados()
        df_c, col_c = self.cartao_crm.get_dados()
        erros = []
        if df_b is None: erros.append("Carregue o arquivo da Base Bruta.")
        if df_c is None: erros.append("Carregue o arquivo do CRM.")
        if df_b is not None and (not col_b or col_b not in df_b.columns):
            erros.append("Selecione a coluna de CPF da Base Bruta.")
        if df_c is not None and (not col_c or col_c not in df_c.columns):
            erros.append("Selecione a coluna de CPF do CRM.")
        if erros:
            messagebox.showwarning("Atenção", "\n".join(erros))
            return

        self.btn_comparar.desativar()
        self.btn_exportar.desativar()
        self.progress.start(10)
        self.log.limpar()
        self.cnt_bruta.resetar()
        self.cnt_crm.resetar()
        self.df_resultado = None
        self.df_filtrado  = None

        threading.Thread(
            target=self._executar,
            args=(df_b, col_b, df_c, col_c),
            daemon=True).start()

    def _executar(self, df_b, col_b, df_c, col_c):
        try:
            self._status("Normalizando e validando CPFs...", COR_AVISO)
            L = self.log.log

            L("=" * 56, "titulo")
            L("  CPF COMPARATOR  v3.0  —  INÍCIO", "titulo")
            L("=" * 56, "titulo")

            # Etapa 1 — Base Bruta
            L("\n[1/3] Normalizando Base Bruta...", "destaque")
            df_b_n, rel_b, cnt_b = normalizar_coluna_cpf(df_b, col_b, "Base Bruta")
            L(f"      Total        : {len(df_b)}", "info")
            L(f"      Corretos     : {cnt_b['ok']}", "ok")
            L(f"      Ajustados    : {cnt_b['ajustado']}",
              "ajuste" if cnt_b['ajustado'] else "info")
            L(f"      Inválidos    : {cnt_b['invalido']}",
              "aviso" if cnt_b['invalido'] else "info")
            L(f"      Incorrigíveis: {cnt_b['incorrigivel']}",
              "erro" if cnt_b['incorrigivel'] else "info")

            for r in rel_b:
                if r['status'] == 'ajustado':
                    L(f"      [AJ] L{r['linha']:>4}: '{r['cpf_original']}'"
                      f" -> '{r['cpf_formatado']}' ({r['motivo']})", "ajuste")
                elif r['status'] == 'invalido':
                    L(f"      [IV] L{r['linha']:>4}: '{r['cpf_original']}'"
                      f" — {r['motivo']}", "erro")
                elif r['status'] == 'incorrigivel':
                    L(f"      [IC] L{r['linha']:>4}: '{r['cpf_original']}'"
                      f" — {r['motivo']}", "aviso")

            # Etapa 2 — CRM
            L("\n[2/3] Normalizando CRM...", "destaque")
            df_c_n, rel_c, cnt_c = normalizar_coluna_cpf(df_c, col_c, "CRM")
            L(f"      Total        : {len(df_c)}", "info")
            L(f"      Corretos     : {cnt_c['ok']}", "ok")
            L(f"      Ajustados    : {cnt_c['ajustado']}",
              "ajuste" if cnt_c['ajustado'] else "info")
            L(f"      Inválidos    : {cnt_c['invalido']}",
              "aviso" if cnt_c['invalido'] else "info")
            L(f"      Incorrigíveis: {cnt_c['incorrigivel']}",
              "erro" if cnt_c['incorrigivel'] else "info")

            for r in rel_c:
                if r['status'] == 'ajustado':
                    L(f"      [AJ] L{r['linha']:>4}: '{r['cpf_original']}'"
                      f" -> '{r['cpf_formatado']}' ({r['motivo']})", "ajuste")
                elif r['status'] in ('invalido', 'incorrigivel'):
                    L(f"      [IV] L{r['linha']:>4}: '{r['cpf_original']}'"
                      f" — {r['motivo']}", "erro")

            # Etapa 3 — Comparação
            L("\n[3/3] Comparando bases...", "destaque")
            resultado = comparar_bases(df_b_n, col_b, df_c_n, col_c)
            cpfs_crm_unicos = df_c_n[col_c].dropna().nunique()
            L(f"      CPFs únicos no CRM : {cpfs_crm_unicos}", "info")
            L(f"      Ausentes no CRM    : {len(resultado)}", "ok")

            self.relatorio_bruta = rel_b
            self.relatorio_crm   = rel_c
            self.df_resultado    = resultado
            self.df_filtrado     = resultado.copy()

            self.after(0, self._finalizar, resultado, rel_b, rel_c, cnt_b, cnt_c)

        except Exception as e:
            self.log.log(f"\n[ERRO] {e}", "erro")
            self.after(0, self._erro, str(e))

    def _finalizar(self, resultado, rel_b, rel_c, cnt_b, cnt_c):
        self.progress.stop()
        self.btn_comparar.ativar()

        # Contadores
        self.cnt_bruta.atualizar(cnt_b)
        self.cnt_crm.atualizar(cnt_c)

        # Tabela — todos os ausentes (sem filtro)
        self.tabela_todos.popular(resultado)

        # Tabela — resultado filtrado (começa igual ao total)
        self.tabela_resultado.popular(resultado)

        # Tabela — ajustados
        ajustados = [r for r in rel_b + rel_c if r['status'] == 'ajustado']
        if ajustados:
            cols_aj = ['origem', 'linha', 'cpf_original',
                       'cpf_ajustado', 'cpf_formatado', 'motivo']
            df_aj   = pd.DataFrame(ajustados)[cols_aj]
            df_aj.columns = ['Origem', 'Linha', 'CPF Original',
                             'CPF Ajustado', 'CPF Formatado', 'Ajuste']
            self.tabela_ajust.popular(df_aj)
        else:
            self.tabela_ajust.limpar()

        # Tabela — inválidos
        invalidos = [r for r in rel_b + rel_c
                     if r['status'] in ('invalido', 'incorrigivel')]
        if invalidos:
            cols_inv = ['origem', 'linha', 'cpf_original', 'status', 'motivo']
            df_inv   = pd.DataFrame(invalidos)[cols_inv]
            df_inv.columns = ['Origem', 'Linha', 'CPF Original',
                              'Status', 'Motivo']
            self.tabela_inv.popular(df_inv)
        else:
            self.tabela_inv.limpar()

        # Carrega colunas no painel de filtros
        if not resultado.empty:
            self.painel_filtros.carregar_colunas(resultado)
            self.btn_exportar.ativar(COR_SUCESSO)

        # Log de resumo
        L = self.log.log
        total_aj  = sum(1 for r in rel_b + rel_c if r['status'] == 'ajustado')
        total_inv = sum(1 for r in rel_b + rel_c
                        if r['status'] in ('invalido', 'incorrigivel'))
        L("\n" + "=" * 56, "titulo")
        L("  RESUMO FINAL", "titulo")
        L("=" * 56, "titulo")
        L(f"  Ausentes no CRM  : {len(resultado)}", "ok")
        L(f"  CPFs ajustados   : {total_aj}",
          "ajuste" if total_aj else "info")
        L(f"  CPFs inválidos   : {total_inv}",
          "aviso" if total_inv else "info")
        L("=" * 56, "titulo")
        L("  Comparação concluída. Aplique filtros e exporte.", "ok")

        self._status(
            f"Concluído  —  {len(resultado)} ausente(s)  |  "
            f"{total_aj} ajustado(s)  |  {total_inv} inválido(s)",
            COR_SUCESSO)
        self.notebook.select(0)

    def _erro(self, msg):
        self.progress.stop()
        self.btn_comparar.ativar()
        self._status(f"Erro: {msg}", COR_ERRO)
        messagebox.showerror("Erro durante a comparação", msg)

    # -------------------------------------------------------------------------
    # EXPORTAÇÃO
    # -------------------------------------------------------------------------

    def _exportar(self):
        """
        Aplica os filtros ativos, exibe janela de confirmação
        e salva até três arquivos: resultado, ajustados e inválidos.
        """
        if self.df_resultado is None or self.df_resultado.empty:
            messagebox.showinfo("Atenção", "Nenhum resultado para exportar.")
            return

        pasta = self.var_pasta.get().strip()
        if not pasta:
            messagebox.showwarning("Atenção", "Informe a pasta de destino.")
            return

        # Aplica filtros ao DataFrame completo
        filtros   = self.painel_filtros.get_filtros()
        df_export = aplicar_filtros(self.df_resultado, filtros)

        if df_export.empty:
            messagebox.showwarning(
                "Filtro sem resultados",
                "A combinação de filtros não retornou nenhum registro.\n"
                "Ajuste os filtros e tente novamente.")
            return

        # Janela de confirmação
        if not janela_confirmacao(self, filtros, df_export):
            return

        fmt = self.var_fmt.get()
        ext = ".xlsx" if fmt == "excel" else ".csv"
        ts  = datetime.now().strftime("%Y%m%d_%H%M%S")

        try:
            os.makedirs(pasta, exist_ok=True)

            # Arquivo 1 — resultado principal
            cam_res = os.path.join(pasta, f"ausentes_crm_{ts}{ext}")
            exportar_df(df_export, cam_res, fmt)
            self.log.log(f"\n  Resultado exportado : {cam_res}", "ok")
            self.log.log(
                f"    Registros           : {len(df_export)}", "ok")

            if filtros:
                self.log.log(
                    f"    Filtros aplicados   : {len(filtros)}", "filtro")
                for i, f in enumerate(filtros, 1):
                    val_log = f['valor']
                    if f['operador'] == 'entre' and f.get('valor2'):
                        val_log += f" até {f['valor2']}"
                    elif f['operador'] in ('está vazio', 'não está vazio'):
                        val_log = ''
                    self.log.log(
                        f"      [{i}] {f['coluna']}  "
                        f"{f['operador']}  {val_log}", "filtro")

            # Arquivo 2 — CPFs ajustados
            ajust = [r for r in self.relatorio_bruta + self.relatorio_crm
                     if r['status'] == 'ajustado']
            if ajust:
                cols   = ['origem', 'linha', 'cpf_original',
                          'cpf_ajustado', 'cpf_formatado', 'motivo']
                cam_aj = os.path.join(pasta, f"cpfs_ajustados_{ts}.csv")
                pd.DataFrame(ajust)[cols].to_csv(
                    cam_aj, index=False, encoding='utf-8-sig', sep=';')
                self.log.log(f"  Ajustados salvos   : {cam_aj}", "ajuste")

            # Arquivo 3 — CPFs inválidos
            inv = [r for r in self.relatorio_bruta + self.relatorio_crm
                   if r['status'] in ('invalido', 'incorrigivel')]
            if inv:
                cols    = ['origem', 'linha', 'cpf_original',
                           'status', 'motivo']
                cam_inv = os.path.join(pasta, f"cpfs_invalidos_{ts}.csv")
                pd.DataFrame(inv)[cols].to_csv(
                    cam_inv, index=False, encoding='utf-8-sig', sep=';')
                self.log.log(
                    f"  Inválidos salvos  : {cam_inv}", "aviso")

            self._status(
                f"Exportado: {len(df_export)} registro(s) → {cam_res}",
                COR_SUCESSO)

            if messagebox.askyesno(
                    "Exportação concluída",
                    f"{len(df_export)} registro(s) exportado(s).\n\n"
                    f"Arquivo : {os.path.basename(cam_res)}\n"
                    f"Pasta   : {pasta}\n\n"
                    "Deseja abrir a pasta?"):
                if sys.platform == "win32":
                    os.startfile(pasta)
                else:
                    os.system(f'xdg-open "{pasta}"')

        except Exception as e:
            messagebox.showerror("Erro ao exportar", str(e))
            self._status(f"Erro ao exportar: {e}", COR_ERRO)

    # -------------------------------------------------------------------------
    # GERADOR DE EXEMPLOS
    # -------------------------------------------------------------------------

    def _gerar_exemplos(self):
        """
        Gera dois arquivos CSV de exemplo com cenários variados:
          - CPFs corretos e formatados
          - CPFs sem zeros à esquerda (padding necessário)
          - CPF matematicamente inválido
          - Campo CPF vazio
          - Colunas extras: idade, cidade, estado, renda
            (para demonstrar todos os tipos de filtro)
        """
        pasta = self.var_pasta.get().strip() or os.getcwd()
        try:
            os.makedirs(pasta, exist_ok=True)

            base_bruta = pd.DataFrame([
                {'cpf': '529.982.247-25', 'nome': 'Ana Lima',
                 'data_nascimento': '15/03/1990', 'idade': '35',
                 'cidade': 'São Paulo',     'estado': 'SP', 'renda': '4500.00'},
                {'cpf': '11144477735',    'nome': 'Bruno Costa',
                 'data_nascimento': '22/07/1985', 'idade': '40',
                 'cidade': 'Rio de Janeiro','estado': 'RJ', 'renda': '7800.00'},
                {'cpf': '85351346893',    'nome': 'Carla Souza',
                 'data_nascimento': '01/11/1992', 'idade': '33',
                 'cidade': 'Belo Horizonte','estado': 'MG', 'renda': '3200.00'},
                {'cpf': '123.456.789-00', 'nome': 'CPF Inválido',
                 'data_nascimento': '01/01/2000', 'idade': '25',
                 'cidade': 'Curitiba',      'estado': 'PR', 'renda': '2000.00'},
                {'cpf': '4677862370',     'nome': 'Diego Alves',
                 'data_nascimento': '10/05/1978', 'idade': '47',
                 'cidade': 'Fortaleza',     'estado': 'CE', 'renda': '9100.00'},
                {'cpf': '30339556017',    'nome': 'Elena Farias',
                 'data_nascimento': '03/09/1955', 'idade': '69',
                 'cidade': 'Manaus',        'estado': 'AM', 'renda': '1800.00'},
                {'cpf': '57191444002',    'nome': 'Fábio Nunes',
                 'data_nascimento': '17/12/1948', 'idade': '76',
                 'cidade': 'Porto Alegre',  'estado': 'RS', 'renda': '3600.00'},
                {'cpf': '40532176871',    'nome': 'Gabriela Mota',
                 'data_nascimento': '28/02/1998', 'idade': '27',
                 'cidade': 'Florianopolis',      'estado': 'BA', 'renda': '5500.00'},
                {'cpf': '',               'nome': 'Sem CPF',
                 'data_nascimento': '',    'idade': '',
                 'cidade': 'Recife',       'estado': 'PE', 'renda': ''},
            ])

            crm = pd.DataFrame([
                {'cpf': '529.982.247-25'},
                {'cpf': '853.513.468-93'},
            ])

            cam_b = os.path.join(pasta, "base_bruta_exemplo.csv")
            cam_c = os.path.join(pasta, "crm_exemplo.csv")
            base_bruta.to_csv(cam_b, index=False, sep=';',
                              encoding='utf-8-sig')
            crm.to_csv(cam_c, index=False, sep=';', encoding='utf-8-sig')

            self.log.log("=" * 48, "titulo")
            self.log.log("  ARQUIVOS DE EXEMPLO GERADOS", "titulo")
            self.log.log("=" * 48, "titulo")
            self.log.log(f"  Base Bruta : {cam_b}", "info")
            self.log.log(f"  CRM        : {cam_c}", "info")
            self.log.log("\n  Cenários incluídos:", "destaque")
            self.log.log("  CPFs corretos e formatados", "ok")
            self.log.log("  CPFs com zero à esquerda faltando (x2)", "ajuste")
            self.log.log("  CPF matematicamente inválido", "erro")
            self.log.log("  Campo CPF vazio", "aviso")
            self.log.log("\n  Filtros sugeridos para teste:", "filtro")
            self.log.log("  • idade   menor que   69", "filtro")
            self.log.log("  • renda   maior que   3000", "filtro")
            self.log.log("  • estado  igual a     SP", "filtro")
            self.log.log("  • cidade  contém      o", "filtro")
            self.log.log("  • idade   entre       30  até  50", "filtro")

            messagebox.showinfo(
                "Exemplos criados com sucesso",
                f"Arquivos gerados em:\n{pasta}\n\n"
                "• base_bruta_exemplo.csv  (9 registros)\n"
                "• crm_exemplo.csv         (2 CPFs)\n\n"
                "Campos disponíveis para filtro:\n"
                "  cpf, nome, data_nascimento,\n"
                "  idade, cidade, estado, renda\n\n"
                "Filtros sugeridos para teste:\n"
                "  -> idade   menor que    69\n"
                "  -> renda   maior que    3000\n"
                "  -> estado  igual a      SP\n"
                "  -> cidade  contém       o\n"
                "  -> idade   entre        30  até  50"
            )

        except Exception as e:
            messagebox.showerror("Erro ao gerar exemplos", str(e))


# =============================================================================
# EXECUÇÃO
# =============================================================================

if __name__ == "__main__":
    try:
        app = AppComparador()
        app.mainloop()
    except KeyboardInterrupt:
        pass

