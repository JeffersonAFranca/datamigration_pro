import json
import os
import re
import subprocess
import sys
import threading
import datetime
import tkinter as tk
from tkinter import filedialog, messagebox, simpledialog, ttk
import urllib.parse

import customtkinter as ctk

try:
    import pyodbc
except ImportError:
    pyodbc = None

try:
    import sqlalchemy_firebird
except ImportError:
    sqlalchemy_firebird = None

from sqlalchemy import create_engine, inspect, text
from sqlalchemy.pool import NullPool

# Estética Light e Clean corporativa
ctk.set_appearance_mode("Light")
ctk.set_default_color_theme("blue")

# Paleta de Cores Padronizada (Identidade DataMigration Pro)
COR_AZUL_PRIMARY = "#2D3748"
COR_AZUL_HOVER = "#1A202C"
COR_VERDE_SUCCESS = "#107C41"
COR_VERDE_HOVER = "#0F6C3A"
COR_VERMELHO_DANGER = "#D13438"
COR_VERMELHO_HOVER = "#A4262C"
COR_CINZA_SECUNDARIO = "#F3F2F1"
COR_CINZA_HOVER = "#E1DFDD"
COR_TEXTO_ESCURO = "#252423"

def fonte_botoes(tamanho=11):
    return ctk.CTkFont(family="Segoe UI", size=tamanho, weight="bold")

# ==============================================================================
# CLASSE SCROLLBAR INTELIGENTE (Auto-Ocultar)
# ==============================================================================
class AutoScrollbar(ttk.Scrollbar):
    def set(self, lo, hi):
        if float(lo) <= 0.0 and float(hi) >= 1.0:
            self.grid_remove()
        else:
            self.grid()
        super().set(lo, hi)
    def pack(self, **kw):
        raise tk.TclError("Não é possível usar pack com AutoScrollbar")
    def place(self, **kw):
        raise tk.TclError("Não é possível usar place com AutoScrollbar")

# ==============================================================================
# REGISTRO FLEXÍVEL DE DRIVERS E CAMINHOS
# ==============================================================================
DRIVERS_NATIVOS = {
    "ODBC DSN (Conexão via DSN 32-bit)": {"porta_padrao": "", "requer_autenticacao": True, "is_dsn": True, "connect_args": {}},
    "SQL Server (Microsoft DSN-Less)": {"porta_padrao": "1433", "requer_autenticacao": True, "is_dsn": False, "uri_template": "mssql+pyodbc://{auth}{host}:{porta}/{banco}?driver=SQL+Server", "connect_args": {"timeout": 5}},
    "Firebird Legado 2.5 (fdb)": {"porta_padrao": "3050", "requer_autenticacao": True, "is_dsn": False, "uri_template": "firebird+fdb://{auth}{host}:{porta}/{banco}?charset=WIN1252", "connect_args": {}},
    "Firebird 3.0+ (firebird-driver)": {"porta_padrao": "3050", "requer_autenticacao": True, "is_dsn": False, "uri_template": "firebird+firebird://{auth}{host}:{porta}/{banco}?charset=WIN1252", "connect_args": {}},
    "PostgreSQL (pg8000)": {"porta_padrao": "5432", "requer_autenticacao": True, "is_dsn": False, "uri_template": "postgresql+pg8000://{auth}{host}:{porta}/{banco}", "connect_args": {}},
    "MySQL / MariaDB (pymysql)": {"porta_padrao": "3306", "requer_autenticacao": True, "is_dsn": False, "uri_template": "mysql+pymysql://{auth}{host}:{porta}/{banco}?charset=utf8mb4", "connect_args": {"connect_timeout": 10}},
    "SQLite (Nativo)": {"porta_padrao": "", "requer_autenticacao": False, "is_dsn": False, "uri_template": "sqlite:///{banco}", "connect_args": {}},
}

def pasta_programa():
    if getattr(sys, "frozen", False): return os.path.dirname(os.path.abspath(sys.executable))
    return os.path.dirname(os.path.abspath(__file__))

def caminho_fbclient_padrao(): return os.path.join(pasta_programa(), "fbclient.dll")
def caminho_historico_conexoes(): return os.path.join(pasta_programa(), "historico_conexoes.json")
def caminho_log_erros(): return os.path.join(pasta_programa(), "migrador_eventos.log")

# ==============================================================================
# ESTILO GLOBAL DAS GRIDS
# ==============================================================================
def aplicar_estilo_tabelas_limpo(root):
    style = ttk.Style(root)
    try: style.theme_use("clam")
    except Exception: pass
    
    style.configure("Treeview", 
                    background="#FFFFFF", 
                    foreground=COR_TEXTO_ESCURO, 
                    fieldbackground="#FFFFFF", 
                    borderwidth=1,
                    relief="solid",
                    rowheight=26,
                    font=("Segoe UI", 9))
    
    style.layout("Treeview", [('Treeview.treearea', {'sticky': 'nswe'})])
    
    style.configure("Treeview.Heading", 
                    background=COR_CINZA_SECUNDARIO, 
                    foreground=COR_TEXTO_ESCURO, 
                    borderwidth=1, 
                    lightcolor="#FFFFFF", 
                    darkcolor="#CCCACA", 
                    relief="raised", 
                    font=("Segoe UI", 9, "bold"))
    
    style.map("Treeview.Heading", background=[("active", "#E5E5E5")])
    style.map("Treeview", background=[("selected", "#CCE8FF")], foreground=[("selected", "#000000")])

# ==============================================================================
# ODBC E WRAPPERS
# ==============================================================================

def abrir_gerenciador_odbc_32():
    syswow64_odbc = r"C:\Windows\SysWOW64\odbcad32.exe"
    if os.path.exists(syswow64_odbc): subprocess.Popen(syswow64_odbc)
    else: subprocess.Popen("odbcad32.exe")

def detectar_tipo_dsn(dsn_nome):
    if not pyodbc: return "generic"
    try:
        sources = pyodbc.dataSources()
        for name, drv in sources.items():
            if name.lower() == dsn_nome.lower():
                if any(k in drv.lower() for k in ["sql server", "sqlncli", "msodbcsql"]): return "mssql"
                elif any(k in drv.lower() for k in ["firebird", "interbase", "fb"]): return "firebird"
                break
    except Exception: pass
    return "generic"

def _sql_e_ordem_params(clause):
    sql = clause.text if hasattr(clause, "text") else str(clause)
    nomes = re.findall(r"(?<!:):([A-Za-z_][A-Za-z0-9_]*)", sql)
    sql_convertida = re.sub(r"(?<!:):([A-Za-z_][A-Za-z0-9_]*)", "?", sql)
    return sql_convertida, nomes

class _LinhaPyODBC:
    def __init__(self, colunas, valores): 
        self._colunas = colunas
        self._valores = tuple(valores) if valores else ()
    def _asdict(self): return dict(zip(self._colunas, self._valores))
    def __iter__(self): return iter(self._valores)
    def __getitem__(self, item):
        if isinstance(item, int): return self._valores[item]
        return dict(zip(self._colunas, self._valores))[item]
    def __len__(self): return len(self._valores)

class _ResultadoPyODBC:
    def __init__(self, cursor): self._cursor = cursor
    
    def keys(self): 
        return [col[0] for col in self._cursor.description] if self._cursor.description else []
    
    def fetchmany(self, n):
        cols = self.keys()
        return [_LinhaPyODBC(cols, linha) for linha in self._cursor.fetchmany(n)]
        
    def fetchall(self):
        cols = self.keys()
        return [_LinhaPyODBC(cols, linha) for linha in self._cursor.fetchall()]

    def fetchone(self):
        linha = self._cursor.fetchone()
        if linha: return _LinhaPyODBC(self.keys(), linha)
        return None
        
    def scalar_one(self):
        linha = self._cursor.fetchone()
        return linha[0] if linha else None
        
    def __iter__(self):
        cols = self.keys()
        for linha in self._cursor: yield _LinhaPyODBC(cols, linha)

class _ConexaoPyODBCDireta:
    def __init__(self, raw_conn_str, autocommit=True):
        self._raw_conn_str = raw_conn_str; self._autocommit = autocommit; self._conn = None
    def __enter__(self):
        self._conn = pyodbc.connect(self._raw_conn_str, autocommit=self._autocommit)
        return self
    def __exit__(self, exc_type, exc, tb):
        if self._conn is not None:
            if exc_type is None and not self._autocommit: self._conn.commit()
            self._conn.close()
    def execution_options(self, **kwargs): return self
    def execute(self, clause, params=None):
        sql, nomes_params = _sql_e_ordem_params(clause)
        cursor = self._conn.cursor()
        if params is None: cursor.execute(sql)
        elif isinstance(params, list):
            valores = [tuple(p[nome] for nome in nomes_params) for p in params]
            if valores: cursor.executemany(sql, valores)
        else:
            valores = tuple(params[nome] for nome in nomes_params)
            cursor.execute(sql, valores)
        return _ResultadoPyODBC(cursor)

class EngineODBCGenerico:
    def __init__(self, raw_conn_str): self._raw_conn_str = raw_conn_str
    def connect(self): return _ConexaoPyODBCDireta(self._raw_conn_str, autocommit=True)
    def begin(self): return _ConexaoPyODBCDireta(self._raw_conn_str, autocommit=False)
    def dispose(self): pass

def criar_engine_conexao(driver_nome, host, porta, banco, usuario, senha, caminho_fbclient=None, usar_autenticacao=True):
    driver_info = DRIVERS_NATIVOS.get(driver_nome)
    if not driver_info: raise ValueError(f"Driver '{driver_nome}' não está cadastrado.")

    engine_kwargs = {"poolclass": NullPool, "pool_pre_ping": True}

    if usar_autenticacao:
        usr = urllib.parse.quote_plus(usuario) if usuario else ""
        pwd = urllib.parse.quote_plus(senha) if senha else ""
        if usr and pwd: auth_str = f"{usr}:{pwd}@"
        elif usr: auth_str = f"{usr}@"
        else: auth_str = ""
    else:
        auth_str = ""

    if driver_info.get("is_dsn", False):
        dsn_nome = host.strip(); banco_nome = banco.strip()
        raw_conn = f"DSN={dsn_nome}"
        if banco_nome: raw_conn += f";Database={banco_nome}"
        if usar_autenticacao:
            if usuario and senha: raw_conn += f";UID={usuario};PWD={senha}"
            elif usuario: raw_conn += f";UID={usuario}"
        if detectar_tipo_dsn(dsn_nome) == "mssql":
            engine_kwargs["connect_args"] = driver_info.get("connect_args", {})
            return create_engine(f"mssql+pyodbc:///?odbc_connect={urllib.parse.quote_plus(raw_conn)}", **engine_kwargs)
        return EngineODBCGenerico(raw_conn)

    bnc = urllib.parse.quote(banco.replace("\\", "/"), safe="/:")

    if "Firebird" in driver_nome:
        hst = host.strip()
        prt = porta.strip()
        
        if not hst:
            local_path = bnc if bnc.startswith("/") or ":" in bnc else f"/{bnc}"
            uri = f"firebird+fdb://{auth_str}{local_path}?charset=WIN1252" if "fdb" in driver_nome.lower() else f"firebird+firebird://{auth_str}{local_path}?charset=WIN1252"
        else:
            hst_enc = urllib.parse.quote(hst, safe="")
            prt_val = prt if prt else "3050"
            if "fdb" in driver_nome.lower():
                uri = f"firebird+fdb://{auth_str}{hst_enc}:{prt_val}/{bnc}?charset=WIN1252"
            else:
                uri = f"firebird+firebird://{auth_str}{hst_enc}:{prt_val}/{bnc}?charset=WIN1252"

        dll_valida = (caminho_fbclient and os.path.isfile(caminho_fbclient) and caminho_fbclient.lower().endswith(".dll"))
        if dll_valida and "firebird" in driver_nome.lower() and "fdb" not in driver_nome.lower():
            uri += f"&fb_client_library={urllib.parse.quote(os.path.abspath(caminho_fbclient).replace('\\', '/'), safe='/:')}"
            
        return create_engine(uri, **engine_kwargs)

    if "SQLite" in driver_nome: 
        return create_engine(f"sqlite:///{os.path.abspath(banco).replace('\\', '/')}", **engine_kwargs)

    hst = urllib.parse.quote(host, safe="")
    engine_kwargs["connect_args"] = driver_info.get("connect_args", {})
    uri = driver_info["uri_template"].format(auth=auth_str, host=hst, porta=porta, banco=bnc)
    return create_engine(uri, **engine_kwargs)

# ==============================================================================
# OBTENÇÃO DE TABELAS, COLUNAS E CHAVES PRIMÁRIAS
# ==============================================================================

def _obter_chaves_primarias(engine, tabela):
    pks = []
    try:
        if hasattr(engine.dialect, "name") and "firebird" in engine.dialect.name.lower():
            sql = """
            SELECT TRIM(s.RDB$FIELD_NAME)
            FROM RDB$INDEX_SEGMENTS s
            JOIN RDB$RELATION_CONSTRAINTS rc ON rc.RDB$INDEX_NAME = s.RDB$INDEX_NAME
            WHERE rc.RDB$CONSTRAINT_TYPE = 'PRIMARY KEY'
            AND rc.RDB$RELATION_NAME = :tabela
            ORDER BY s.RDB$FIELD_POSITION
            """
            with engine.connect() as conn:
                res = conn.execute(text(sql), {"tabela": tabela.upper()})
                pks = [row[0] for row in res if row[0]]
                if pks: return pks
    except Exception: pass

    if hasattr(engine, "_raw_conn_str") and pyodbc:
        try:
            conn = pyodbc.connect(engine._raw_conn_str, autocommit=True)
            cursor = conn.cursor()
            rows = cursor.primaryKeys(table=tabela).fetchall()
            pks = [row.column_name for row in rows if row.column_name]
            conn.close()
            if pks: return pks
        except Exception: pass

    try:
        insp = inspect(engine)
        pks = insp.get_pk_constraint(tabela).get('constrained_columns', [])
    except Exception: pass
    
    return pks

def listar_tabelas_engine(engine):
    tabelas = set()
    system_prefixes = ("RDB$", "MON$", "IBE$", "MSYS", "SYS", "PG_", "INFORMATION_SCHEMA", "SQLITE_")
    
    if hasattr(engine, "_raw_conn_str"):
        if pyodbc:
            try:
                conn = pyodbc.connect(engine._raw_conn_str, autocommit=True)
                cursor = conn.cursor()
                rows = cursor.tables(tableType="TABLE").fetchall()
                if not rows: rows = cursor.tables().fetchall()
                for row in rows:
                    if row.table_name and not row.table_name.upper().startswith(system_prefixes): 
                        tabelas.add(row.table_name.strip())
                conn.close()
                if tabelas: return sorted(list(tabelas), key=str.upper)
            except Exception: pass

    try:
        dialect_name = engine.dialect.name.lower() if hasattr(engine, "dialect") and engine.dialect and hasattr(engine.dialect, "name") else ""
        
        with engine.connect() as conn:
            if "firebird" in dialect_name:
                res = conn.execute(text("SELECT TRIM(RDB$RELATION_NAME) FROM RDB$RELATIONS WHERE RDB$SYSTEM_FLAG = 0 AND RDB$VIEW_BLR IS NULL"))
                for row in res:
                    if row[0]: tabelas.add(str(row[0]).strip())
                    
            elif "mssql" in dialect_name:
                res = conn.execute(text("SELECT TABLE_NAME FROM INFORMATION_SCHEMA.TABLES WHERE TABLE_TYPE = 'BASE TABLE'"))
                for row in res:
                    if row[0]: tabelas.add(str(row[0]).strip())
                    
            elif "postgresql" in dialect_name:
                res = conn.execute(text("SELECT table_name FROM information_schema.tables WHERE table_schema NOT IN ('pg_catalog', 'information_schema') AND table_type = 'BASE TABLE'"))
                for row in res:
                    if row[0]: tabelas.add(str(row[0]).strip())
                    
            elif "mysql" in dialect_name:
                res = conn.execute(text("SELECT TABLE_NAME FROM INFORMATION_SCHEMA.TABLES WHERE TABLE_SCHEMA = DATABASE() AND TABLE_TYPE = 'BASE TABLE'"))
                for row in res:
                    if row[0]: tabelas.add(str(row[0]).strip())
                    
            elif "sqlite" in dialect_name:
                res = conn.execute(text("SELECT name FROM sqlite_master WHERE type='table' AND name NOT LIKE 'sqlite_%'"))
                for row in res:
                    if row[0]: tabelas.add(str(row[0]).strip())
                    
        if tabelas:
            return sorted([t for t in tabelas if not any(t.upper().startswith(p) for p in system_prefixes)], key=str.upper)
    except Exception:
        pass

    try:
        insp = inspect(engine)
        for t in insp.get_table_names():
            if t and not any(t.upper().startswith(p) for p in system_prefixes): 
                tabelas.add(t.strip())
        if not tabelas:
            for schema in insp.get_schema_names():
                try:
                    for t in insp.get_table_names(schema=schema):
                        if t and not any(t.upper().startswith(p) for p in system_prefixes):
                            tabelas.add(t.strip())
                except Exception: pass
    except Exception: 
        pass

    return sorted(list(tabelas), key=str.upper)

def listar_colunas_tabela(engine, tabela):
    colunas = {}
    if not tabela or tabela in ["Carregando...", "Nenhuma tabela encontrada"]:
        return colunas
    
    clean_tabela = tabela.strip('"[]')
    if '.' in clean_tabela:
        clean_tabela = clean_tabela.split('.')[-1].strip('"[]')

    # 1. Tentar via pyodbc cursor.columns
    if hasattr(engine, "_raw_conn_str") and pyodbc:
        try:
            conn = pyodbc.connect(engine._raw_conn_str, autocommit=True)
            cursor = conn.cursor()
            for t_name in [tabela, clean_tabela, clean_tabela.upper(), clean_tabela.lower()]:
                try:
                    rows = cursor.columns(table=t_name).fetchall()
                    if rows:
                        for row in rows:
                            c_name = row.column_name
                            c_type = row.type_name or "DESCONHECIDO"
                            colunas[c_name.upper()] = {"nome_real": c_name, "tipo": str(c_type).upper()}
                        break
                except Exception:
                    continue
            conn.close()
            if colunas: return colunas
        except Exception: pass

    # 2. Tentar via SQL direto de catálogo do SGBD
    try:
        dialect_name = engine.dialect.name.lower() if hasattr(engine, "dialect") and engine.dialect and hasattr(engine.dialect, "name") else ""
        with engine.connect() as conn:
            if "firebird" in dialect_name:
                sql_fb = """
                SELECT TRIM(rf.RDB$FIELD_NAME), f.RDB$FIELD_TYPE
                FROM RDB$RELATION_FIELDS rf 
                JOIN RDB$FIELDS f ON rf.RDB$FIELD_SOURCE = f.RDB$FIELD_NAME 
                WHERE rf.RDB$RELATION_NAME = :tabela
                """
                fb_types = {
                    7: "SMALLINT", 8: "INTEGER", 9: "QUAD", 10: "FLOAT", 12: "DATE", 13: "TIME",
                    14: "CHAR", 16: "BIGINT", 27: "DOUBLE", 35: "TIMESTAMP", 37: "VARCHAR", 261: "BLOB"
                }
                res = conn.execute(text(sql_fb), {"tabela": clean_tabela.upper()})
                for row in res:
                    if row[0]:
                        c_name = row[0].strip()
                        t_name = fb_types.get(row[1], f"TYPE_{row[1]}")
                        colunas[c_name.upper()] = {"nome_real": c_name, "tipo": t_name}
                        
            elif "mssql" in dialect_name:
                sql_ms = "SELECT COLUMN_NAME, DATA_TYPE FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = :tabela"
                res = conn.execute(text(sql_ms), {"tabela": clean_tabela})
                for row in res:
                    if row[0]:
                        colunas[row[0].upper()] = {"nome_real": row[0], "tipo": str(row[1]).upper()}
                        
            elif "postgresql" in dialect_name:
                sql_pg = "SELECT column_name, data_type FROM information_schema.columns WHERE table_name = :tabela"
                res = conn.execute(text(sql_pg), {"tabela": clean_tabela.lower()})
                for row in res:
                    if row[0]:
                        colunas[row[0].upper()] = {"nome_real": row[0], "tipo": str(row[1]).upper()}
                        
            elif "mysql" in dialect_name:
                sql_my = "SELECT COLUMN_NAME, DATA_TYPE FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_SCHEMA = DATABASE() AND TABLE_NAME = :tabela"
                res = conn.execute(text(sql_my), {"tabela": clean_tabela})
                for row in res:
                    if row[0]:
                        colunas[row[0].upper()] = {"nome_real": row[0], "tipo": str(row[1]).upper()}
                        
            elif "sqlite" in dialect_name:
                res = conn.execute(text(f"PRAGMA table_info([{clean_tabela}])"))
                for row in res:
                    if row[1]:
                        colunas[str(row[1]).upper()] = {"nome_real": str(row[1]), "tipo": str(row[2] or "DESCONHECIDO").upper()}
        if colunas: return colunas
    except Exception: pass

    # 3. Tentar via SQLAlchemy inspect
    try:
        insp = inspect(engine)
        for c in insp.get_columns(clean_tabela):
            colunas[c["name"].upper()] = {"nome_real": c["name"], "tipo": str(c["type"]).upper()}
        if colunas: return colunas
    except Exception: pass

    return colunas

def inferir_tipo_por_expressao(expr):
    expr_strip = expr.strip()
    expr_upper = expr.upper()
    
    # 1. Identificar literais string entre aspas
    if (expr_strip.startswith("'") and expr_strip.endswith("'")) or (expr_strip.startswith('"') and expr_strip.endswith('"')):
        return "VARCHAR"
        
    # 2. Identificar literais numéricos (inteiros ou decimais)
    try:
        float(expr_strip)
        return "INTEGER" if '.' not in expr_strip else "NUMERIC"
    except ValueError:
        pass

    # 3. Identificar Datas e Timestamps
    if any(k in expr_upper for k in ["DATETIME", "TIMESTAMP", "DATE"]):
        if "DATETIME" in expr_upper or "TIMESTAMP" in expr_upper:
            return "DATETIME"
        return "DATE"

    # 4. Funções condicionais e conversões avançadas (CASE, IIF, CAST, NULLIF, LTRIM, etc.)
    if expr_upper.startswith("IIF") or expr_upper.startswith("CASE") or expr_upper.startswith("NULLIF") or expr_upper.startswith("CAST"):
        if any(k in expr_upper for k in ["VARCHAR", "CHAR", "TEXT", "STRING", "BLOB", "CLOB", "CONCAT", "STUFF"]):
            return "VARCHAR"
        if any(k in expr_upper for k in ["NUMERIC", "DECIMAL", "FLOAT", "DOUBLE", "REAL"]):
            return "NUMERIC"
        if any(k in expr_upper for k in ["INT", "INTEGER", "SMALLINT", "BIGINT", "TINYINT"]):
            return "INTEGER"
        if any(k in expr_upper for k in ["DATE", "DATETIME", "TIMESTAMP"]):
            return "DATETIME"
        
        # Se for um CASE / NULLIF genérico sem tipo explícito, verificar conteúdo interno ou retornar VARCHAR por segurança
        if "'" in expr or '"' in expr:
            return "VARCHAR"
        return "INTEGER" # Fallback comum para CASE de IDs (ex: max + 1)

    if "CONCAT" in expr_upper or "STUFF" in expr_upper or "LTRIM" in expr_upper or "RTRIM" in expr_upper or "REPLACE" in expr_upper:
        return "VARCHAR"
        
    return "DESCONHECIDO"

# ==============================================================================
# JANELA DE MAPEAMENTO
# ==============================================================================

class JanelaMapeamento(ctk.CTkToplevel):
    def __init__(self, parent, engine_origem, engine_destino, nome_origem, nome_destino, item_editando=None):
        super().__init__(parent)
        self.parent = parent; self.engine_origem = engine_origem; self.engine_destino = engine_destino
        self.nome_origem = nome_origem; self.nome_destino = nome_destino; self.item_editando = item_editando
        self.title("Configurar Mapeamento e Relacionamento de Tabela")
        
        largura, altura = 1050, 920
        self.update_idletasks()
        x = parent.winfo_x() + (parent.winfo_width() - largura) // 2
        y = parent.winfo_y() + (parent.winfo_height() - altura) // 2
        self.geometry(f"{largura}x{altura}+{x}+{y}")
        
        self.grab_set()
        self.colunas_consulta_origem = {}; self.colunas_tabela_destino = {}; self.tabelas_origem = []; self.tabelas_destino = []
        
        aplicar_estilo_tabelas_limpo(self)
        self._criar_widgets()
        if self.item_editando: self._carregar_dados_edicao()
        self._carregar_tabelas_async()

    def _criar_widgets(self):
        frame_rodape = ctk.CTkFrame(self, fg_color="transparent")
        frame_rodape.pack(side="bottom", fill="x", padx=20, pady=10)
        ctk.CTkButton(frame_rodape, text="Salvar", font=fonte_botoes(), fg_color=COR_VERDE_SUCCESS, hover_color=COR_VERDE_HOVER, width=110, command=self._salvar_mapeamento).pack(side="right", padx=5)
        ctk.CTkButton(frame_rodape, text="Cancelar", font=fonte_botoes(), fg_color=COR_CINZA_SECUNDARIO, hover_color=COR_CINZA_HOVER, text_color=COR_TEXTO_ESCURO, width=110, command=self.destroy).pack(side="right", padx=5)
        
        container = ctk.CTkFrame(self, fg_color="transparent"); container.pack(side="top", fill="both", expand=True)

        ctk.CTkLabel(container, text=f"Origem: {self.nome_origem}", font=ctk.CTkFont(size=15, weight="bold")).pack(anchor="w", padx=20, pady=(15, 5))
        frame_origem_top = ctk.CTkFrame(container, fg_color="transparent")
        frame_origem_top.pack(fill="x", padx=20, pady=5)
        ctk.CTkLabel(frame_origem_top, text="Selecione a tabela:").pack(side="left", padx=(0, 5))
        self.combo_tabela_origem = ctk.CTkComboBox(frame_origem_top, values=["Carregando..."], width=300, command=self._ao_selecionar_tabela_origem)
        self.combo_tabela_origem.pack(side="left", padx=5)
        self.combo_tabela_origem.bind("<KeyRelease>", self._pesquisar_tabela_origem)
        self.chk_ativo_var = tk.BooleanVar(value=True)
        self.chk_ativo = ctk.CTkCheckBox(frame_origem_top, text="Ativo", variable=self.chk_ativo_var)
        self.chk_ativo.pack(side="right", padx=5)

        ctk.CTkLabel(container, text="Script SQL", font=ctk.CTkFont(weight="bold")).pack(anchor="w", padx=20, pady=(8, 2))
        self.txt_sql = ctk.CTkTextbox(container, height=85, fg_color="white", text_color="black", border_width=1, border_color="#d2d2d2")
        self.txt_sql.pack(fill="x", padx=20, pady=2)
        
        frame_script_actions = ctk.CTkFrame(container, fg_color="transparent")
        frame_script_actions.pack(fill="x", padx=20, pady=4)
        ctk.CTkButton(frame_script_actions, text="▶  Executar Script", font=fonte_botoes(), width=130, fg_color=COR_AZUL_PRIMARY, hover_color=COR_AZUL_HOVER, command=self._executar_script_sql).pack(side="left")
        ctk.CTkLabel(frame_script_actions, text="Exibir:").pack(side="left", padx=(20, 5))
        self.combo_limite = ctk.CTkComboBox(frame_script_actions, values=["Sem Limite", "Limite 50", "Limite 100", "Limite 500", "Limite 1000"], width=130)
        self.combo_limite.pack(side="left")
        self.combo_limite.set("Sem Limite")
        
        self.lbl_registros = ctk.CTkLabel(frame_script_actions, text="", font=ctk.CTkFont(size=12))

        ctk.CTkLabel(container, text="Resultado", font=ctk.CTkFont(weight="bold")).pack(anchor="w", padx=20, pady=(5, 2))
        self.frame_resultado = ctk.CTkFrame(container, height=150, border_width=1, border_color="#E1DFDD", fg_color="white")
        self.frame_resultado.pack(fill="x", padx=20, pady=2)
        self.frame_resultado.pack_propagate(False)
        self.tree_res = ttk.Treeview(self.frame_resultado, show="headings")
        self.tree_res.pack(fill="both", expand=True, padx=2, pady=2)

        ctk.CTkLabel(container, text="Mapeamento de campos", font=ctk.CTkFont(size=15, weight="bold")).pack(anchor="w", padx=20, pady=(15, 2))
        ctk.CTkLabel(container, text=f"Destino: {self.nome_destino}", font=ctk.CTkFont(size=13, weight="bold")).pack(anchor="w", padx=20, pady=(0, 5))
        
        frame_destino_top = ctk.CTkFrame(container, fg_color="transparent")
        frame_destino_top.pack(fill="x", padx=20, pady=2)
        ctk.CTkLabel(frame_destino_top, text="Selecione a tabela:").pack(side="left", padx=(0, 5))
        self.combo_tabela_destino = ctk.CTkComboBox(frame_destino_top, values=["Carregando..."], width=260, command=self._ao_selecionar_tabela_destino)
        self.combo_tabela_destino.pack(side="left", padx=5)
        self.combo_tabela_destino.bind("<KeyRelease>", self._pesquisar_tabela_destino)
        
        ctk.CTkButton(frame_destino_top, text="🔗  Relacionar", font=fonte_botoes(), width=130, fg_color=COR_AZUL_PRIMARY, hover_color=COR_AZUL_HOVER, command=self._relacionar_campos_auto).pack(side="left", padx=5)
        ctk.CTkButton(frame_destino_top, text="🔍  Validar PK", font=fonte_botoes(), width=110, fg_color="#D29200", hover_color="#A87500", text_color="white", command=self._validar_conflitos_pk).pack(side="left", padx=5)
        ctk.CTkButton(frame_destino_top, text="✏️  Editar", font=fonte_botoes(), width=90, fg_color=COR_CINZA_SECUNDARIO, hover_color=COR_CINZA_HOVER, text_color=COR_TEXTO_ESCURO, command=self._editar_relacionamento_selecionado).pack(side="left", padx=5)
        ctk.CTkButton(frame_destino_top, text="🗑️  Limpar", font=fonte_botoes(), width=90, fg_color=COR_VERMELHO_DANGER, hover_color=COR_VERMELHO_HOVER, command=self._limpar_mapeamentos).pack(side="left", padx=5)

        frame_grid_map = ctk.CTkFrame(container, fg_color="transparent")
        frame_grid_map.pack(fill="both", expand=True, padx=20, pady=5)
        cols = ("Campo de Origem", "Campo de Destino", "Status", "orig_raw", "tipo_o", "dest_raw", "tipo_d")
        
        borda_map = ctk.CTkFrame(frame_grid_map, border_width=1, border_color="#E1DFDD", fg_color="white")
        borda_map.pack(side="top", fill="both", expand=True, pady=(0, 5))
        
        self.tree_map = ttk.Treeview(borda_map, columns=cols, displaycolumns=("Campo de Origem", "Campo de Destino", "Status"), show="headings")
        self.tree_map.heading("Campo de Origem", text="Campo de Origem")
        self.tree_map.heading("Campo de Destino", text="Campo de Destino")
        self.tree_map.heading("Status", text="Status")
        self.tree_map.column("Campo de Origem", width=380); self.tree_map.column("Campo de Destino", width=380); self.tree_map.column("Status", width=140, anchor="center")
        self.tree_map.pack(fill="both", expand=True, padx=1, pady=1)
        
        self.lbl_total_mapeados = ctk.CTkLabel(frame_grid_map, text="Campos Relacionados: 0", font=ctk.CTkFont(size=12, weight="bold"))
        self.lbl_total_mapeados.pack(side="bottom", anchor="w")

    def _validar_conflitos_pk(self):
        tab_origem = self.combo_tabela_origem.get()
        tab_destino = self.combo_tabela_destino.get()
        sql = self.txt_sql.get("1.0", tk.END).strip()
        
        if not sql or tab_destino in ["Carregando...", "Nenhuma tabela encontrada"]:
            return messagebox.showwarning("Aviso", "Preencha as tabelas e o script SQL primeiro.")

        map_cols = [{"origem": self.tree_map.item(c, "values")[3], "destino": self.tree_map.item(c, "values")[5]} for c in self.tree_map.get_children()]
        if not map_cols:
            return messagebox.showwarning("Aviso", "Relacione os campos antes de validar as Chaves Primárias.")

        def rodar():
            try:
                pks_dest = _obter_chaves_primarias(self.engine_destino, tab_destino)
                if not pks_dest:
                    self.after(0, lambda: messagebox.showinfo("Validação PK", f"A tabela {tab_destino} não possui Chave Primária detectável."))
                    return
                
                pk_mappings = [m for m in map_cols if m["destino"].upper() in [pk.upper() for pk in pks_dest]]
                if not pk_mappings:
                    self.after(0, lambda: messagebox.showinfo("Validação PK", "Os campos mapeados não incluem a Chave Primária de destino. Sem risco de conflito PK!"))
                    return

                with self.engine_destino.connect() as conn_destino, self.engine_origem.connect() as conn_origem:
                    cols_dest_query = ", ".join([m["destino"] for m in pk_mappings])
                    res_dest = conn_destino.execute(text(f"SELECT {cols_dest_query} FROM {tab_destino}"))
                    
                    dest_keys = {tuple(str(v).strip() if v is not None else "" for v in row) for row in res_dest}
                    
                    if not dest_keys:
                        self.after(0, lambda: messagebox.showinfo("Validação PK", "A tabela de destino está vazia. Nenhum conflito possível!"))
                        return

                    res_orig = conn_origem.execution_options(stream_results=True).execute(text(sql))
                    conflitos = []
                    
                    try: headers = res_orig.keys()
                    except: headers = []
                    
                    for row in res_orig:
                        r_dict = row._asdict() if hasattr(row, "_asdict") else (dict(row._mapping) if hasattr(row, "_mapping") else dict(zip(headers, row)))
                        chave_origem = tuple(str(r_dict.get(m["origem"], "")).strip() for m in pk_mappings)
                        
                        if chave_origem in dest_keys:
                            val = " | ".join(chave_origem) if len(chave_origem) > 1 else chave_origem[0]
                            if val not in conflitos:
                                conflitos.append(val)
                            if len(conflitos) >= 15: break 
                            
                def atualizar_ui():
                    if conflitos:
                        msg = f"ATENÇÃO! A tabela '{tab_destino}' possui conflitos de Chave Primária!\n\n"
                        msg += f"Colunas da PK: {', '.join([m['destino'] for m in pk_mappings])}\n\n"
                        msg += "Amostra das chaves que JÁ EXISTEM no destino e vão falhar a migração:\n"
                        msg += ", ".join(conflitos)
                        messagebox.showwarning("Conflito de PK Encontrado", msg)
                    else:
                        messagebox.showinfo("Validação PK", "A tabela de destino não está vazia, mas NENHUM conflito de Chave Primária foi detectado.")
                self.after(0, atualizar_ui)

            except Exception as e:
                erro_msg = str(e)
                self.after(0, lambda msg=erro_msg: messagebox.showerror("Erro na Validação", msg))
                
        threading.Thread(target=rodar, daemon=True).start()

    def _atualizar_contador_mapeados(self):
        self.lbl_total_mapeados.configure(text=f"Campos Relacionados: {len(self.tree_map.get_children())}")

    def _carregar_dados_edicao(self):
        self.txt_sql.insert("1.0", self.item_editando["sql"])
        self.chk_ativo_var.set(self.item_editando.get("ativo", "S") == "S")
        for map_col in self.item_editando.get("mapeamento_colunas", []):
            self.tree_map.insert("", "end", values=(
                f"{map_col['origem']} - {map_col['tipo_origem']}", f"{map_col['destino']} - {map_col['tipo_destino']}", map_col["status"], 
                map_col["origem"], map_col["tipo_origem"], map_col["destino"], map_col["tipo_destino"]
            ))
            self.colunas_consulta_origem[map_col["origem"]] = map_col["tipo_origem"]
        self._atualizar_contador_mapeados()

    def _carregar_tabelas_async(self):
        def carregar():
            t_o = listar_tabelas_engine(self.engine_origem)
            t_d = listar_tabelas_engine(self.engine_destino)
            def atualizar_ui():
                self.tabelas_origem = t_o; self.tabelas_destino = t_d
                if t_o:
                    self.combo_tabela_origem.configure(values=t_o)
                    match_origem = None
                    if self.item_editando:
                        orig_cad = self.item_editando["origem"].strip().upper()
                        for t in t_o:
                            if t.strip().upper() == orig_cad:
                                match_origem = t
                                break
                    if match_origem:
                        self.combo_tabela_origem.set(match_origem)
                    elif self.item_editando and self.item_editando["origem"] in t_o:
                        self.combo_tabela_origem.set(self.item_editando["origem"])
                    else:
                        if self.item_editando:
                            self.combo_tabela_origem.set(self.item_editando["origem"])
                        else:
                            self.combo_tabela_origem.set(t_o[0])
                            self._ao_selecionar_tabela_origem(t_o[0])
                else: 
                    self.combo_tabela_origem.configure(values=["Nenhuma tabela encontrada"])
                    self.combo_tabela_origem.set("Nenhuma tabela encontrada")

                if t_d:
                    self.combo_tabela_destino.configure(values=t_d)
                    match_destino = None
                    if self.item_editando:
                        dest_cad = self.item_editando["destino"].strip().upper()
                        for t in t_d:
                            if t.strip().upper() == dest_cad:
                                match_destino = t
                                break
                    if match_destino:
                        self.combo_tabela_destino.set(match_destino)
                    elif self.item_editando and self.item_editando["destino"] in t_d:
                        self.combo_tabela_destino.set(self.item_editando["destino"])
                    else:
                        self.combo_tabela_destino.set(t_d[0])
                else: 
                    self.combo_tabela_destino.configure(values=["Nenhuma tabela encontrada"])
                    self.combo_tabela_destino.set("Nenhuma tabela encontrada")
            self.after(0, atualizar_ui)
        threading.Thread(target=carregar, daemon=True).start()

    def _pesquisar_tabela_origem(self, event=None):
        termo = self.combo_tabela_origem.get().strip().lower()
        if not self.tabelas_origem: return
        filtradas = [t for t in self.tabelas_origem if termo in t.lower()]
        self.combo_tabela_origem.configure(values=filtradas if filtradas else ["Nenhuma tabela encontrada"])

    def _pesquisar_tabela_destino(self, event=None):
        termo = self.combo_tabela_destino.get().strip().lower()
        if not self.tabelas_destino: return
        filtradas = [t for t in self.tabelas_destino if termo in t.lower()]
        self.combo_tabela_destino.configure(values=filtradas if filtradas else ["Nenhuma tabela encontrada"])

    def _ao_selecionar_tabela_origem(self, tabela):
        if tabela and tabela not in ["Carregando...", "Nenhuma tabela encontrada"]:
            if not self.item_editando:
                self.txt_sql.delete("1.0", tk.END)
                self.txt_sql.insert("1.0", f"SELECT * FROM {tabela}")

    def _ao_selecionar_tabela_destino(self, tabela):
        if tabela and tabela not in ["Carregando...", "Nenhuma tabela encontrada"]: self.colunas_tabela_destino = listar_colunas_tabela(self.engine_destino, tabela)

    def _obter_limite_registros(self):
        valor = self.combo_limite.get()
        if valor == "Sem Limite": return None
        match = re.search(r"\d+", valor)
        return int(match.group()) if match else 50

    def _executar_script_sql(self):
        sql = self.txt_sql.get("1.0", tk.END).strip()
        if not sql: return messagebox.showwarning("Aviso", "Digite um Script SQL para executar.")
        
        sql_clean = re.sub(r'--.*?\n', '', sql, flags=re.DOTALL)
        sql_clean = re.sub(r'/\*.*?\*/', '', sql_clean, flags=re.DOTALL)
        
        # Detecção aprimorada da tabela principal via FROM ou JOIN (mesmo com quebras de linha)
        match_tbl = re.search(r'\bFROM\s+([a-zA-Z0-9_$.\"\[\]]+)', sql_clean, re.IGNORECASE)
        if match_tbl:
            raw_table = match_tbl.group(1).strip('"[]')
            if '.' in raw_table:
                raw_table = raw_table.split('.')[-1].strip('"[]')
            for t in self.tabelas_origem:
                if t.strip().upper() == raw_table.upper():
                    self.combo_tabela_origem.set(t)
                    break

        limite = self._obter_limite_registros()
        self.lbl_registros.pack(side="right", padx=5); self.lbl_registros.configure(text="Registros: Calculando...")
        for w in self.frame_resultado.winfo_children(): w.destroy()

        def rodar():
            try:
                tabelas_envolvidas = set()
                matches_tabelas = re.findall(r'\b(?:FROM|JOIN)\s+([a-zA-Z0-9_$.\"\[\]]+)', sql_clean, re.IGNORECASE)
                for t_raw in matches_tabelas:
                    if t_raw.startswith('('): continue
                    clean_t = t_raw.strip('"[]')
                    if '.' in clean_t:
                        clean_t = clean_t.split('.')[-1].strip('"[]')
                    if clean_t:
                        tabelas_envolvidas.add(clean_t)
                
                tab_combo = self.combo_tabela_origem.get()
                if not tabelas_envolvidas and tab_combo not in ["Carregando...", "Nenhuma tabela encontrada", ""]:
                    tabelas_envolvidas.add(tab_combo)

                info_cols_origem = {}
                for t_env in tabelas_envolvidas:
                    cols_tbl = listar_colunas_tabela(self.engine_origem, t_env)
                    if cols_tbl:
                        info_cols_origem.update(cols_tbl)

                alias_para_coluna_real = {}
                alias_para_expressao = {}
                try:
                    m_sel = re.search(r'\bSELECT\s+(.*?)\s+\bFROM\s+', sql_clean, re.IGNORECASE | re.DOTALL)
                    if m_sel:
                        select_list_str = m_sel.group(1)
                        partes = []
                        par_count = 0
                        curr = []
                        for char in select_list_str:
                            if char == '(':
                                par_count += 1
                                curr.append(char)
                            elif char == ')':
                                par_count = max(0, par_count - 1)
                                curr.append(char)
                            elif char == ',' and par_count == 0:
                                partes.append("".join(curr))
                                curr = []
                            else:
                                curr.append(char)
                        if curr:
                            partes.append("".join(curr))

                        for parte in partes:
                            parte = parte.strip()
                            if not parte: continue
                            
                            m_as = re.search(r'\s+AS\s+([a-zA-Z0-9_$#"]+)$', parte, re.IGNORECASE)
                            if m_as:
                                alias = m_as.group(1).strip('"[]').upper()
                                expr = parte[:m_as.start()].strip()
                                alias_para_expressao[alias] = expr
                                if not any(op in expr.upper() for op in ['CAST(', 'IIF(', 'CASE', 'CONCAT(', '+', '-', '*', '/']) and not (expr.startswith("'") or expr.startswith('"')):
                                    col_limpa = expr.split('.')[-1].strip('"[]').upper()
                                    alias_para_coluna_real[alias] = col_limpa
                            else:
                                tokens = parte.split()
                                if len(tokens) > 1:
                                    alias = tokens[-1].strip('"[]').upper()
                                    expr = " ".join(tokens[:-1]).strip()
                                    alias_para_expressao[alias] = expr
                                    if not any(op in expr.upper() for op in ['CAST(', 'IIF(', 'CASE', 'CONCAT(', '+', '-', '*', '/']) and not (expr.startswith("'") or expr.startswith('"')):
                                        col_limpa = expr.split('.')[-1].strip('"[]').upper()
                                        alias_para_coluna_real[alias] = col_limpa
                                else:
                                    col_clean = parte.strip('"[]').upper()
                                    if '.' in col_clean:
                                        col_clean = col_clean.split('.')[-1]
                                    alias_para_coluna_real[col_clean] = col_clean
                                    alias_para_expressao[col_clean] = parte
                except Exception:
                    pass

                with self.engine_origem.connect() as conn:
                    try: total_reg = conn.execute(text(f"SELECT COUNT(*) FROM ({sql}) AS subquery_cnt")).scalar_one()
                    except Exception: total_reg = None
                    
                    res = conn.execute(text(sql))
                    cols = list(res.keys())
                    rows = res.fetchall() if limite is None else res.fetchmany(limite)
                    
                    mapeamento_tipos = {}
                    for col in cols:
                        col_u = col.upper()
                        tipo_encontrado = None
                        
                        # 1. Verificar se é uma expressão calculada ou literal
                        if col_u in alias_para_expressao:
                            expr = alias_para_expressao[col_u]
                            tipo_encontrado = inferir_tipo_por_expressao(expr)
                        
                        # 2. Se veio de um alias mapeado para uma coluna real
                        if (not tipo_encontrado or tipo_encontrado == "DESCONHECIDO") and col_u in alias_para_coluna_real:
                            col_real = alias_para_coluna_real[col_u]
                            if col_real in info_cols_origem:
                                tipo_encontrado = info_cols_origem[col_real]["tipo"]
                        
                        # 3. Busca direta pelo nome exato no dicionário de colunas
                        if (not tipo_encontrado or tipo_encontrado == "DESCONHECIDO") and col_u in info_cols_origem:
                            tipo_encontrado = info_cols_origem[col_u]["tipo"]
                            
                        mapeamento_tipos[col] = tipo_encontrado if tipo_encontrado else "DESCONHECIDO"
                        
                    self.colunas_consulta_origem = mapeamento_tipos
                    
                self.after(0, lambda: self._exibir_resultado_sucesso(cols, rows, total_reg, limite))
            except Exception as e: 
                erro_msg = str(e)
                self.after(0, lambda msg=erro_msg: self._exibir_resultado_erro(msg))
        threading.Thread(target=rodar, daemon=True).start()

    def _exibir_resultado_sucesso(self, cols, rows, total_reg, limite):
        texto = f"Registros exibidos: {len(rows):,}".replace(",", ".") if total_reg is None else f"Registros: {total_reg:,}".replace(",", ".")
        if total_reg is not None and limite is not None and total_reg > limite: texto += f"  |  Exibindo {len(rows):,}".replace(",", ".")
        self.lbl_registros.configure(text=texto)
        frame_grid = ctk.CTkFrame(self.frame_resultado, fg_color="transparent"); frame_grid.pack(fill="both", expand=True)
        tree_res = ttk.Treeview(frame_grid, columns=cols, show="headings", height=6); tree_res.grid(row=0, column=0, sticky="nsew")
        
        scrollbar_v = AutoScrollbar(frame_grid, orient="vertical", command=tree_res.yview)
        scrollbar_h = AutoScrollbar(frame_grid, orient="horizontal", command=tree_res.xview)
        
        scrollbar_v.grid(row=0, column=1, sticky="ns")
        scrollbar_h.grid(row=1, column=0, sticky="ew")
        frame_grid.grid_columnconfigure(0, weight=1); frame_grid.grid_rowconfigure(0, weight=1)
        tree_res.configure(yscrollcommand=scrollbar_v.set, xscrollcommand=scrollbar_h.set)
        
        for col in cols: tree_res.heading(col, text=col); tree_res.column(col, width=130, anchor="w", stretch=False)
        tree_res.tag_configure("par", background="#F9F9F9"); tree_res.tag_configure("impar", background="#FFFFFF")
        for idx, r in enumerate(rows): tree_res.insert("", "end", values=list(r), tags=("par" if idx % 2 == 0 else "impar"))

    def _exibir_resultado_erro(self, erro_str):
        self.lbl_registros.configure(text="Registros: Erro na consulta")
        txt_err = ctk.CTkTextbox(self.frame_resultado, fg_color="white", text_color="#b00000", border_width=0)
        txt_err.pack(fill="both", expand=True, padx=5, pady=5)
        txt_err.insert("1.0", f"FALHA NA EXECUÇÃO DO SCRIPT:\n\n{erro_str}")
        if hasattr(self.parent, "log_evento"): self.parent.log_evento("ERRO SCRIPT", erro_str)

    def _relacionar_campos_auto(self):
        self._limpar_mapeamentos()
        if not self.colunas_consulta_origem: return messagebox.showwarning("Aviso", "Execute o Script SQL de Origem primeiro para identificar as colunas!")
        tabela_dest = self.combo_tabela_destino.get()
        if not tabela_dest or tabela_dest == "Nenhuma tabela encontrada": return messagebox.showwarning("Aviso", "Selecione uma tabela de destino.")
        if not self.colunas_tabela_destino: self.colunas_tabela_destino = listar_colunas_tabela(self.engine_destino, tabela_dest)
        
        grupos_semelhantes = [["VARCHAR", "CHAR", "TEXT", "STRING", "BLOB", "CLOB"], ["INT", "INTEGER", "SMALLINT", "BIGINT", "TINYINT", "NUMERIC", "DECIMAL", "FLOAT", "DOUBLE", "REAL"], ["DATE", "TIME", "TIMESTAMP", "DATETIME"]]
        
        for col_orig in self.colunas_consulta_origem.keys():
            col_u = col_orig.upper()
            if col_u in self.colunas_tabela_destino:
                info_d = self.colunas_tabela_destino[col_u]; tipo_o, tipo_d = self.colunas_consulta_origem[col_orig], info_d["tipo"]
                st = "Diferentes"
                if tipo_o.upper() == "DESCONHECIDO" or tipo_d.upper() == "DESCONHECIDO": st = "Validar"
                elif tipo_o.upper() in tipo_d.upper() or tipo_d.upper() in tipo_o.upper(): st = "Compatível"
                else:
                    for g in grupos_semelhantes:
                        if any(x in tipo_o.upper() for x in g) and any(x in tipo_d.upper() for x in g): st = "Compatível"; break
                
                self.tree_map.insert("", "end", values=(f"{col_orig} - {tipo_o}", f"{info_d['nome_real']} - {tipo_d}", st, col_orig, tipo_o, info_d["nome_real"], tipo_d))
        self._atualizar_contador_mapeados()

    def _editar_relacionamento_selecionado(self):
        selected = self.tree_map.selection()
        if not selected: return messagebox.showinfo("Informação", "Selecione uma linha no mapeamento para editar.")
        item_id = selected[0]; vals = self.tree_map.item(item_id, "values")
        novo_dest = simpledialog.askstring("Editar Campo Destino", f"Informe o nome do Campo Destino para '{vals[3]}':", initialvalue=vals[5])
        if novo_dest:
            tipo_dest = self.colunas_tabela_destino[novo_dest.upper()]["tipo"] if novo_dest.upper() in self.colunas_tabela_destino else "CUSTOMIZADO"
            self.tree_map.item(item_id, values=(f"{vals[3]} - {vals[4]}", f"{novo_dest} - {tipo_dest}", "Manual", vals[3], vals[4], novo_dest, tipo_dest))

    def _limpar_mapeamentos(self):
        for item in self.tree_map.get_children(): self.tree_map.delete(item)
        self._atualizar_contador_mapeados()

    def _salvar_mapeamento(self):
        sql, tab_origem, tab_destino = self.txt_sql.get("1.0", tk.END).strip(), self.combo_tabela_origem.get(), self.combo_tabela_destino.get()
        if not sql or not tab_origem or not tab_destino or tab_destino in ["Carregando...", "Nenhuma tabela encontrada"]: return messagebox.showwarning("Aviso", "Preencha as tabelas de origem, destino e o Script SQL!")
        map_cols = [{"origem": self.tree_map.item(c, "values")[3], "tipo_origem": self.tree_map.item(c, "values")[4], "destino": self.tree_map.item(c, "values")[5], "tipo_destino": self.tree_map.item(c, "values")[6], "status": self.tree_map.item(c, "values")[2]} for c in self.tree_map.get_children()]
        
        num = re.search(r"\d+", self.lbl_registros.cget("text").replace("Registros:", "").replace("exibidos:", "").replace(".", "").strip())
        novo_item = {
            "origem": tab_origem, "destino": tab_destino, "sql": sql, "relacionamentos": len(map_cols), "mapeamento_colunas": map_cols,
            "registros": int(num.group()) if num else (self.item_editando.get("registros", 0) if self.item_editando else 0),
            "ativo": "S" if self.chk_ativo_var.get() else "N", "progresso": self.item_editando.get("progresso", "0%") if self.item_editando else "0%",
            "status_analise": self.item_editando.get("status_analise", "Pendente") if self.item_editando else "Pendente"
        }
        if self.item_editando: self.item_editando.update(novo_item); self.parent._atualizar_grid()
        else: self.parent.adicionar_tabela_mapeada(novo_item)
        self.destroy()

# ==============================================================================
# PAINEL DE CONEXÃO
# ==============================================================================

class PainelConexaoNativa(ctk.CTkFrame):
    def __init__(self, parent, titulo, app_principal=None):
        super().__init__(parent, fg_color="transparent")
        self.titulo = titulo
        self.app_principal = app_principal
        self.conectado = False
        
        container = ctk.CTkFrame(self, border_width=1, border_color="#E1DFDD", fg_color="white")
        container.pack(fill="both", expand=True, padx=2, pady=2)
        
        ctk.CTkLabel(container, text=self.titulo, font=ctk.CTkFont(size=14, weight="bold")).grid(row=0, column=0, columnspan=3, padx=10, pady=(12, 8), sticky="w")
        
        ctk.CTkLabel(container, text="Tipo de Banco:").grid(row=1, column=0, padx=10, pady=2, sticky="w")
        self.combo_driver = ctk.CTkComboBox(container, values=list(DRIVERS_NATIVOS.keys()), width=240, command=self._ao_selecionar_driver)
        self.combo_driver.grid(row=1, column=1, columnspan=2, padx=10, pady=2, sticky="ew")

        self.lbl_host = ctk.CTkLabel(container, text="Servidor/Host:")
        self.lbl_host.grid(row=2, column=0, padx=10, pady=2, sticky="w")
        
        self.frame_host_port = ctk.CTkFrame(container, fg_color="transparent")
        self.frame_host_port.grid(row=2, column=1, columnspan=2, padx=10, pady=2, sticky="ew")
        self.frame_host_port.columnconfigure(0, weight=1)
        
        self.txt_host = ctk.CTkEntry(self.frame_host_port, placeholder_text="ex: localhost")
        self.txt_host.grid(row=0, column=0, sticky="ew", padx=(0, 5))
        
        self.combo_dsn = ctk.CTkComboBox(self.frame_host_port, values=["-- Carregando... --"], command=self._marcar_desconectado)
        
        self.lbl_porta = ctk.CTkLabel(self.frame_host_port, text="Porta:")
        self.lbl_porta.grid(row=0, column=1, padx=(5, 5), sticky="w")
        
        self.txt_porta = ctk.CTkEntry(self.frame_host_port, width=65)
        self.txt_porta.grid(row=0, column=2, sticky="e")

        self.lbl_banco = ctk.CTkLabel(container, text="Banco / Caminho:")
        self.lbl_banco.grid(row=3, column=0, padx=10, pady=2, sticky="w")
        
        frame_banco = ctk.CTkFrame(container, fg_color="transparent")
        frame_banco.grid(row=3, column=1, columnspan=2, padx=10, pady=2, sticky="ew")
        frame_banco.columnconfigure(0, weight=1)
        
        self.txt_banco = ctk.CTkEntry(frame_banco, placeholder_text="ex: C:/Dados/BANCO.FDB")
        self.txt_banco.grid(row=0, column=0, sticky="ew")
        
        self.btn_procurar_banco = ctk.CTkButton(frame_banco, text="📂", width=35, font=fonte_botoes(), fg_color=COR_CINZA_SECUNDARIO, hover_color=COR_CINZA_HOVER, text_color=COR_TEXTO_ESCURO, command=self._selecionar_banco)
        self.btn_procurar_banco.grid(row=0, column=1, padx=(5, 0))

        self.chk_auth_var = tk.BooleanVar(value=True)
        self.chk_auth = ctk.CTkCheckBox(container, text="Requer Autenticação (Usuário e Senha)", variable=self.chk_auth_var, command=self._toggle_auth)
        self.chk_auth.grid(row=4, column=0, columnspan=3, padx=10, pady=(10, 2), sticky="w")

        self.lbl_usuario = ctk.CTkLabel(container, text="Usuário:")
        self.lbl_usuario.grid(row=5, column=0, padx=10, pady=2, sticky="w")
        self.txt_usuario = ctk.CTkEntry(container)
        self.txt_usuario.grid(row=5, column=1, columnspan=2, padx=10, pady=2, sticky="ew")

        self.lbl_senha = ctk.CTkLabel(container, text="Senha:")
        self.lbl_senha.grid(row=6, column=0, padx=10, pady=2, sticky="w")
        self.txt_senha = ctk.CTkEntry(container, show="*")
        self.txt_senha.grid(row=6, column=1, columnspan=2, padx=10, pady=2, sticky="ew")

        self.lbl_fbclient = ctk.CTkLabel(container, text="Biblioteca Firebird:")
        self.lbl_fbclient.grid(row=7, column=0, padx=10, pady=2, sticky="w")
        
        frame_fbclient = ctk.CTkFrame(container, fg_color="transparent")
        frame_fbclient.grid(row=7, column=1, columnspan=2, padx=10, pady=2, sticky="ew")
        frame_fbclient.columnconfigure(0, weight=1)
        
        self.txt_fbclient = ctk.CTkEntry(frame_fbclient, placeholder_text="Caminho da fbclient.dll")
        self.txt_fbclient.grid(row=0, column=0, sticky="ew")
        
        self.btn_fbclient = ctk.CTkButton(frame_fbclient, text="📂", width=35, font=fonte_botoes(), fg_color=COR_CINZA_SECUNDARIO, hover_color=COR_CINZA_HOVER, text_color=COR_TEXTO_ESCURO, command=self._selecionar_fbclient)
        self.btn_fbclient.grid(row=0, column=1, padx=(5, 0))

        frame_status_con = ctk.CTkFrame(container, fg_color="transparent")
        frame_status_con.grid(row=8, column=0, columnspan=3, padx=10, pady=(15, 12), sticky="ew")
        frame_status_con.columnconfigure(0, weight=1)

        self.btn_conectar = ctk.CTkButton(frame_status_con, text="Conectar", font=fonte_botoes(), fg_color="#0F6C3A", hover_color=COR_VERDE_HOVER, text_color="white", width=110, command=self._testar_conexao)
        self.btn_conectar.grid(row=0, column=1, padx=(5, 5))

        self.lbl_status_badge = ctk.CTkLabel(frame_status_con, text=" 🔴 Desconectado ", font=ctk.CTkFont(family="Segoe UI", size=11, weight="bold"), fg_color="transparent", text_color="#A80000")
        self.lbl_status_badge.grid(row=0, column=2, sticky="e")

        container.columnconfigure(1, weight=1)

        self.combo_driver.bind("<<ComboboxSelected>>", self._marcar_desconectado, add="+")
        for wdg in (self.txt_host, self.combo_dsn, self.txt_porta, self.txt_banco, self.txt_usuario, self.txt_senha, self.txt_fbclient):
            wdg.bind("<KeyRelease>", self._marcar_desconectado)

        self.combo_driver.set(list(DRIVERS_NATIVOS.keys())[0]); self._ao_selecionar_driver(self.combo_driver.get())

    def _get_host_valor(self):
        eh_dsn = DRIVERS_NATIVOS.get(self.combo_driver.get(), {}).get("is_dsn", False)
        return self.combo_dsn.get().strip() if eh_dsn else self.txt_host.get().strip()

    def _set_host_valor(self, valor):
        self.txt_host.delete(0, tk.END)
        self.txt_host.insert(0, valor)
        self.combo_dsn.set(valor)

    def _toggle_auth(self):
        if self.chk_auth_var.get():
            self.lbl_usuario.grid()
            self.txt_usuario.grid()
            self.lbl_senha.grid()
            self.txt_senha.grid()
        else:
            self.lbl_usuario.grid_remove()
            self.txt_usuario.grid_remove()
            self.lbl_senha.grid_remove()
            self.txt_senha.grid_remove()
        self._marcar_desconectado()

    def _marcar_desconectado(self, event=None):
        self.conectado = False
        self.btn_conectar.configure(fg_color="#0F6C3A", hover_color=COR_VERDE_HOVER, text_color="white")
        self.lbl_status_badge.configure(text=" 🔴 Desconectado ", fg_color="transparent", text_color="#A80000")

    def _ao_selecionar_driver(self, driver_nome):
        info = DRIVERS_NATIVOS.get(driver_nome, {})
        eh_dsn = info.get("is_dsn", False)
        eh_fb = "Firebird" in driver_nome
        eh_sq = "SQLite" in driver_nome
        
        self.txt_porta.delete(0, tk.END)
        self.txt_porta.insert(0, info.get("porta_padrao", ""))
        
        if eh_dsn:
            self.lbl_host.configure(text="Nome do DSN:")
            self.txt_host.grid_remove()
            try:
                if pyodbc:
                    dsns = list(pyodbc.dataSources().keys())
                    self.combo_dsn.configure(values=dsns if dsns else ["-- Nenhum DSN Encontrado --"])
                    if dsns and self.combo_dsn.get() not in dsns: self.combo_dsn.set(dsns[0])
                else: self.combo_dsn.configure(values=["-- Biblioteca pyodbc ausente --"])
            except Exception:
                self.combo_dsn.configure(values=["-- Erro ao listar DSNs --"])
                
            self.combo_dsn.grid(row=0, column=0, sticky="ew", padx=(0, 5))
            self.lbl_porta.grid_remove()
            self.txt_porta.grid_remove()
            self.txt_banco.configure(state="normal", placeholder_text="ex: C:/BANCO.FDB (Opcional)")
            
        elif eh_sq:
            self.lbl_host.configure(text="Servidor/Host:")
            self.combo_dsn.grid_remove()
            self.txt_host.grid(row=0, column=0, sticky="ew", padx=(0, 5))
            self.txt_host.configure(placeholder_text="ex: localhost")
            self.lbl_porta.grid_remove()
            self.txt_porta.grid_remove()
            self.txt_banco.configure(state="normal", placeholder_text="ex: C:/Dados/BANCO.db")
            
        else:
            self.lbl_host.configure(text="Servidor/Host:")
            self.combo_dsn.grid_remove()
            self.txt_host.grid(row=0, column=0, sticky="ew", padx=(0, 5))
            self.txt_host.configure(placeholder_text="ex: localhost")
            self.lbl_porta.grid()
            self.txt_porta.grid()
            self.txt_banco.configure(state="normal", placeholder_text="ex: C:/Dados/BANCO.FDB")
            
        if eh_sq:
            self.chk_auth.configure(state="disabled")
            self.chk_auth_var.set(False)
        else:
            self.chk_auth.configure(state="normal")
            self.chk_auth_var.set(info.get("requer_autenticacao", True))
            
        self._toggle_auth()

        if eh_fb and not eh_dsn:
            self.lbl_fbclient.grid()
            self.txt_fbclient.master.grid()
            if not self.txt_fbclient.get().strip(): self.txt_fbclient.insert(0, caminho_fbclient_padrao())
        else: 
            self.lbl_fbclient.grid_remove()
            self.txt_fbclient.master.grid_remove()
            
        self._marcar_desconectado()

    def _selecionar_banco(self):
        caminho = filedialog.askopenfilename(title="Selecionar Banco de Dados", filetypes=[("Bancos de Dados", "*.fdb *.db *.sqlite *.mdf *.accdb *.mdb"), ("Todos", "*.*")])
        if caminho: 
            self.txt_banco.delete(0, tk.END)
            self.txt_banco.insert(0, caminho)
            self._marcar_desconectado()

    def _selecionar_fbclient(self):
        caminho = filedialog.askopenfilename(title="Selecionar fbclient.dll", filetypes=[("Biblioteca Firebird", "fbclient.dll"), ("Arquivos DLL", "*.dll"), ("Todos", "*.*")])
        if caminho: self.txt_fbclient.delete(0, tk.END); self.txt_fbclient.insert(0, caminho); self._marcar_desconectado()

    def obter_engine(self):
        caminho_dll = self.txt_fbclient.get().strip() if "Firebird" in self.combo_driver.get() else None
        return criar_engine_conexao(
            driver_nome=self.combo_driver.get(),
            host=self._get_host_valor(),
            porta=self.txt_porta.get().strip(),
            banco=self.txt_banco.get().strip(),
            usuario=self.txt_usuario.get().strip(),
            senha=self.txt_senha.get().strip(),
            caminho_fbclient=caminho_dll,
            usar_autenticacao=self.chk_auth_var.get()
        )

    def obter_configuracao_dict(self):
        d = {
            "driver": self.combo_driver.get(), 
            "host": self._get_host_valor(), 
            "porta": self.txt_porta.get().strip(), 
            "banco": self.txt_banco.get().strip(), 
            "usar_autenticacao": self.chk_auth_var.get(),
            "usuario": self.txt_usuario.get().strip(), 
            "senha": self.txt_senha.get().strip()
        }
        if "Firebird" in d["driver"]: d["fbclient"] = self.txt_fbclient.get().strip()
        return d

    def carregar_configuracao_dict(self, dados):
        driver = dados.get("driver", list(DRIVERS_NATIVOS.keys())[0]); self.combo_driver.set(driver); self._ao_selecionar_driver(driver)
        
        self._set_host_valor(dados.get("host", ""))
        
        for w, k in [(self.txt_porta, "porta"), (self.txt_banco, "banco"), (self.txt_usuario, "usuario"), (self.txt_senha, "senha")]:
            w.delete(0, tk.END); w.insert(0, dados.get(k, ""))
            
        if "usar_autenticacao" in dados:
            self.chk_auth_var.set(dados["usar_autenticacao"])
            self._toggle_auth()
            
        if "Firebird" in driver: self.txt_fbclient.delete(0, tk.END); self.txt_fbclient.insert(0, dados.get("fbclient", ""))
        self._marcar_desconectado()

    def _testar_conexao(self):
        try:
            engine = self.obter_engine()
            def testar():
                try:
                    with engine.connect() as conn:
                        try: conn.execute(text("SELECT 1 FROM RDB$DATABASE"))
                        except Exception: conn.execute(text("SELECT 1"))
                    self.after(0, self._conexao_sucesso)
                except Exception as e: 
                    erro_msg = str(e)
                    self.after(0, lambda msg=erro_msg: self._conexao_erro(msg))
            threading.Thread(target=testar, daemon=True).start()
        except Exception as e:
            if self.app_principal: self.app_principal.log_evento("🔴 ERRO CONEXÃO", str(e))
            messagebox.showerror("Erro de Conexão", f"Falha ao preparar a conexão:\n\n{e}")

    def _conexao_sucesso(self):
        self.conectado = True
        self.btn_conectar.configure(fg_color="#0F6C3A", hover_color=COR_VERDE_HOVER, text_color="white")
        self.lbl_status_badge.configure(text=" 🟢 Conexão estabelecida ", fg_color="transparent", text_color="#107C41")
        if self.app_principal: self.app_principal.log_evento("✅ SUCESSO", f"Conectado em: {self.titulo} - {self.txt_banco.get() or self._get_host_valor()}")

    def _conexao_erro(self, erro):
        self.conectado = False
        self.btn_conectar.configure(fg_color="#0F6C3A", hover_color=COR_VERDE_HOVER, text_color="white")
        self.lbl_status_badge.configure(text=" 🔴 Falha na conexão ", fg_color="transparent", text_color="#A80000")
        if self.app_principal: self.app_principal.log_evento("🔴 FALHA CONEXÃO", f"{self.titulo}: {erro}")
        messagebox.showerror("Erro de Conexão", f"Falha ao conectar:\n\n{erro}")

# ==============================================================================
# APP PRINCIPAL
# ==============================================================================

class MigradorNativoApp(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title("DataMigration Pro")
        self.geometry("1080x720")
        self.minsize(1080, 720)
        self.tabelas_mapeadas = []
        self.cancelar_execucao = False
        
        self.configure(fg_color="#F3F2F1")
        aplicar_estilo_tabelas_limpo(self)
        
        frame_header = ctk.CTkFrame(self, fg_color=COR_AZUL_PRIMARY, height=45, corner_radius=0)
        frame_header.pack(fill="x", side="top")
        
        lbl_logo = ctk.CTkLabel(frame_header, text="DataMigration Pro", font=ctk.CTkFont(size=18, weight="bold"), text_color="white")
        lbl_logo.pack(side="left", padx=15, pady=10)
        
        frame_templates = ctk.CTkFrame(self, fg_color="transparent")
        frame_templates.pack(fill="x", padx=10, pady=(10, 0))
        
        ctk.CTkLabel(frame_templates, text="Templates:", font=ctk.CTkFont(size=13, weight="bold")).pack(side="left", padx=(0, 10))
        ctk.CTkButton(frame_templates, text="📁  Carregar", font=fonte_botoes(), fg_color=COR_CINZA_SECUNDARIO, hover_color=COR_CINZA_HOVER, text_color=COR_TEXTO_ESCURO, width=100, command=self._carregar_template).pack(side="left", padx=5)
        ctk.CTkButton(frame_templates, text="💾  Salvar", font=fonte_botoes(), fg_color=COR_CINZA_SECUNDARIO, hover_color=COR_CINZA_HOVER, text_color=COR_TEXTO_ESCURO, width=100, command=self._salvar_template).pack(side="left", padx=5)
        ctk.CTkButton(frame_templates, text="⚡ Conectar", font=fonte_botoes(), fg_color="#0F6C3A", hover_color=COR_VERDE_HOVER, text_color="white", width=110, command=self._conectar_ambos).pack(side="left", padx=5)
        
        self.lbl_caminho_template = ctk.CTkLabel(frame_templates, text="", text_color="#666666", font=ctk.CTkFont(size=11, slant="italic"))
        self.lbl_caminho_template.pack(side="left", padx=(10, 0))

        self.tabs = ctk.CTkTabview(self, fg_color="white", border_width=1, border_color="#E1DFDD", segmented_button_fg_color="#F3F2F1", segmented_button_selected_color="#FFFFFF", segmented_button_selected_hover_color="#FFFFFF", segmented_button_unselected_color="#F3F2F1", segmented_button_unselected_hover_color="#E1DFDD", text_color=COR_TEXTO_ESCURO)
        self.tabs.pack(fill="both", expand=True, padx=10, pady=(5, 10))
        
        self.tab_conexao = self.tabs.add("Conexão")
        self.tab_migracao = self.tabs.add("Mapeamento e Migração")
        self.tab_logs = self.tabs.add("Log de Eventos")

        self._criar_layout_conexao()
        self._criar_layout_migracao()
        self._criar_layout_logs()

    def _criar_layout_conexao(self):
        frame_ferramentas = ctk.CTkFrame(self.tab_conexao, fg_color="transparent")
        frame_ferramentas.pack(fill="x", padx=10, pady=(5, 10))

        ctk.CTkButton(frame_ferramentas, text="⚙️ Serviços do Windows", font=fonte_botoes(), fg_color="#E4E2E2", hover_color="#D0CECE", text_color=COR_TEXTO_ESCURO, width=170, command=lambda: os.system("start services.msc")).pack(side="right", padx=5)
        ctk.CTkButton(frame_ferramentas, text="⚙️ Gerenciar DSN", font=fonte_botoes(), fg_color="#E4E2E2", hover_color="#D0CECE", text_color=COR_TEXTO_ESCURO, width=150, command=abrir_gerenciador_odbc_32).pack(side="right", padx=5)

        frame_conexoes_master = ctk.CTkFrame(self.tab_conexao, fg_color="transparent")
        frame_conexoes_master.pack(fill="both", expand=True, padx=10, pady=5)

        self.painel_origem = PainelConexaoNativa(frame_conexoes_master, "CONEXÃO ORIGEM", app_principal=self)
        self.painel_origem.pack(side="left", fill="both", expand=True, padx=(0, 4), pady=0)
        self.painel_destino = PainelConexaoNativa(frame_conexoes_master, "CONEXÃO DESTINO", app_principal=self)
        self.painel_destino.pack(side="right", fill="both", expand=True, padx=(4, 0), pady=0)

    def _criar_layout_migracao(self):
        frame_meio = ctk.CTkFrame(self.tab_migracao, fg_color="transparent")
        frame_meio.pack(fill="both", expand=True, padx=10, pady=5)
        
        ctk.CTkLabel(frame_meio, text="MAPEAMENTO DE TABELAS", font=ctk.CTkFont(size=14, weight="bold")).pack(anchor="w", padx=5, pady=(5, 2))
        
        frame_acoes = ctk.CTkFrame(frame_meio, fg_color="transparent")
        frame_acoes.pack(fill="x", padx=5, pady=(0, 10))

        ctk.CTkButton(frame_acoes, text="➕  Adicionar", font=fonte_botoes(), width=130, fg_color=COR_AZUL_PRIMARY, hover_color=COR_AZUL_HOVER, command=self._abrir_janela_adicionar).pack(side="left", padx=(0, 5))
        ctk.CTkButton(frame_acoes, text="⬆️  Subir", font=fonte_botoes(), width=100, fg_color=COR_CINZA_SECUNDARIO, hover_color=COR_CINZA_HOVER, text_color=COR_TEXTO_ESCURO, command=self._mover_linha_cima).pack(side="left", padx=5)
        ctk.CTkButton(frame_acoes, text="⬇️  Descer", font=fonte_botoes(), width=100, fg_color=COR_CINZA_SECUNDARIO, hover_color=COR_CINZA_HOVER, text_color=COR_TEXTO_ESCURO, command=self._mover_linha_baixo).pack(side="left", padx=5)
        ctk.CTkButton(frame_acoes, text="🗑️  Excluir", font=fonte_botoes(), width=100, fg_color=COR_VERMELHO_DANGER, hover_color=COR_VERMELHO_HOVER, command=self._excluir_mapeamento).pack(side="left", padx=5)

        self.chk_marcar_todos_var = tk.BooleanVar(value=True)
        self.chk_marcar_todos = ctk.CTkCheckBox(frame_acoes, text="Marcar Todos", font=fonte_botoes(10), variable=self.chk_marcar_todos_var, command=self._alternar_todos)
        self.chk_marcar_todos.pack(side="right", padx=5)

        borda_grid = ctk.CTkFrame(frame_meio, border_width=1, border_color="#E1DFDD", fg_color="white")
        borda_grid.pack(fill="both", expand=True, padx=5, pady=0)
        borda_grid.grid_columnconfigure(0, weight=1)
        borda_grid.grid_rowconfigure(0, weight=1)

        cols = ("Ativo", "Origem", "Destino", "Relacionamentos", "Registros", "Progresso", "Status da Análise")
        self.tree = ttk.Treeview(borda_grid, columns=cols, show="headings", height=5) 
        for col in cols: self.tree.heading(col, text=col)
        
        self.tree.column("Ativo", width=55, anchor="center")
        self.tree.column("Origem", width=140)
        self.tree.column("Destino", width=140)
        self.tree.column("Relacionamentos", width=110, anchor="center")
        self.tree.column("Registros", width=80, anchor="e")
        self.tree.column("Progresso", width=160, anchor="center")
        self.tree.column("Status da Análise", width=220, anchor="w")
        
        self.tree.tag_configure("erro", background="#FDE7E9")
        self.tree.tag_configure("aviso", background="#FFF4CE")
        self.tree.tag_configure("sucesso", background="#DFF6DD")
        self.tree.tag_configure("inativo", background="#F3F2F1", foreground="#999999")
        self.tree.tag_configure("par", background="#F9F9F9")
        self.tree.tag_configure("impar", background="#FFFFFF")

        scrollbar_y = AutoScrollbar(borda_grid, orient="vertical", command=self.tree.yview)
        scrollbar_x = AutoScrollbar(borda_grid, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=scrollbar_y.set, xscrollcommand=scrollbar_x.set)

        self.tree.grid(row=0, column=0, sticky="nsew", padx=1, pady=1)
        scrollbar_y.grid(row=0, column=1, sticky="ns")
        scrollbar_x.grid(row=1, column=0, sticky="ew")

        self.tree.bind("<Double-1>", self._editar_mapeamento_selecionado)
        self.tree.bind("<ButtonRelease-1>", self._ao_clicar_grid)

        frame_rodape = ctk.CTkFrame(self.tab_migracao, fg_color="transparent")
        frame_rodape.pack(fill="x", padx=10, pady=(10, 10))
        
        self.btn_interromper = ctk.CTkButton(frame_rodape, text="⏹️  Interromper", font=fonte_botoes(), fg_color=COR_VERMELHO_DANGER, hover_color=COR_VERMELHO_HOVER, width=130, command=self._interromper_processo)
        self.btn_interromper.pack(side="right", padx=5)
        self.btn_executar = ctk.CTkButton(frame_rodape, text="▶️  Executar", font=fonte_botoes(), fg_color=COR_VERDE_SUCCESS, hover_color=COR_VERDE_HOVER, width=130, command=self._iniciar_migracao)
        self.btn_executar.pack(side="right", padx=5)
        self.btn_analisar = ctk.CTkButton(frame_rodape, text="🔍  Analisar Relacionamento", font=fonte_botoes(), fg_color=COR_AZUL_PRIMARY, hover_color=COR_AZUL_HOVER, width=220, command=self._analisar_tabelas)
        self.btn_analisar.pack(side="right", padx=5)

    def _alternar_todos(self):
        val = "S" if self.chk_marcar_todos_var.get() else "N"
        for item in self.tabelas_mapeadas:
            item["ativo"] = val
        self._atualizar_grid()

    def _mover_linha_cima(self):
        selected = self.tree.selection()
        if not selected: return
        idx = self.tree.index(selected[0])
        if idx > 0:
            self.tabelas_mapeadas[idx], self.tabelas_mapeadas[idx-1] = self.tabelas_mapeadas[idx-1], self.tabelas_mapeadas[idx]
            self._atualizar_grid()
            new_item = self.tree.get_children()[idx-1]
            self.tree.selection_set(new_item)
            self.tree.focus(new_item)

    def _mover_linha_baixo(self):
        selected = self.tree.selection()
        if not selected: return
        idx = self.tree.index(selected[0])
        if idx < len(self.tabelas_mapeadas) - 1:
            self.tabelas_mapeadas[idx], self.tabelas_mapeadas[idx+1] = self.tabelas_mapeadas[idx+1], self.tabelas_mapeadas[idx]
            self._atualizar_grid()
            new_item = self.tree.get_children()[idx+1]
            self.tree.selection_set(new_item)
            self.tree.focus(new_item)

    def _excluir_mapeamento(self):
        selected = self.tree.selection()
        if not selected: return messagebox.showinfo("Informação", "Selecione uma linha no grid para excluir.")
        
        idx = self.tree.index(selected[0])
        tab_orig = self.tabelas_mapeadas[idx].get("origem", "Desconhecida")
        tab_dest = self.tabelas_mapeadas[idx].get("destino", "Desconhecida")
        
        msg = f"Tem certeza que deseja excluir o mapeamento da lista?\n\nOrigem: {tab_orig}\nDestino: {tab_dest}"
        if messagebox.askyesno("Confirmar Exclusão", msg):
            del self.tabelas_mapeadas[idx]
            self._atualizar_grid()

    def _criar_layout_logs(self):
        frame_top_logs = ctk.CTkFrame(self.tab_logs, fg_color="transparent")
        frame_top_logs.pack(fill="x", padx=10, pady=5)
        ctk.CTkLabel(frame_top_logs, text="REGISTRO DE EVENTOS E ERROS", font=ctk.CTkFont(size=14, weight="bold")).pack(side="left")
        ctk.CTkButton(frame_top_logs, text="📋  Copiar Logs", font=fonte_botoes(), width=130, command=self._copiar_logs).pack(side="right", padx=5)
        ctk.CTkButton(frame_top_logs, text="🗑️  Limpar", font=fonte_botoes(), width=100, fg_color=COR_CINZA_SECUNDARIO, hover_color=COR_CINZA_HOVER, text_color=COR_TEXTO_ESCURO, command=self._limpar_logs).pack(side="right", padx=5)
        
        self.txt_logs = ctk.CTkTextbox(self.tab_logs, font=ctk.CTkFont(family="Consolas", size=12), fg_color="#F3F2F1", text_color=COR_TEXTO_ESCURO, border_width=1, border_color="#E1DFDD")
        self.txt_logs.pack(fill="both", expand=True, padx=10, pady=10)
        self.txt_logs.configure(state="disabled")

    def log_evento(self, tipo, mensagem):
        timestamp = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        linha = f"[{timestamp}] [{tipo}] {mensagem}\n"
        
        self.txt_logs.configure(state="normal")
        self.txt_logs.insert(tk.END, linha)
        self.txt_logs.see(tk.END)
        self.txt_logs.configure(state="disabled")
        
        try:
            with open(caminho_log_erros(), "a", encoding="utf-8") as f: f.write(linha)
        except Exception: pass

    def _copiar_logs(self):
        self.clipboard_clear()
        self.clipboard_append(self.txt_logs.get("1.0", tk.END))
        messagebox.showinfo("Copiado", "Logs copiados para a área de transferência!")

    def _limpar_logs(self):
        self.txt_logs.configure(state="normal")
        self.txt_logs.delete("1.0", tk.END)
        self.txt_logs.configure(state="disabled")
        open(caminho_log_erros(), "w").close()

    def _conectar_ambos(self):
        self.painel_origem._testar_conexao()
        self.painel_destino._testar_conexao()

    def _abrir_janela_adicionar(self):
        if not self.painel_origem.conectado or not self.painel_destino.conectado: return messagebox.showwarning("Aviso", "Para adicionar o Mapeamento das tabelas primeiro é necessário realizar as conexões da Origem e do Destino.")
        try:
            host_origem = self.painel_origem._get_host_valor() or self.painel_origem.combo_driver.get()
            host_destino = self.painel_destino._get_host_valor() or self.painel_destino.combo_driver.get()
            JanelaMapeamento(self, self.painel_origem.obter_engine(), self.painel_destino.obter_engine(), host_origem, host_destino)
        except Exception as e: messagebox.showerror("Erro", f"Erro crítico:\n\n{e}")

    def _ao_clicar_grid(self, event):
        region = self.tree.identify("region", event.x, event.y)
        if region == "cell":
            col_id = self.tree.identify_column(event.x)
            item_id = self.tree.identify_row(event.y)
            if not item_id: return
            
            idx = self.tree.index(item_id)
            
            if col_id == "#1":
                self.tabelas_mapeadas[idx]["ativo"] = "N" if self.tabelas_mapeadas[idx].get("ativo", "S") == "S" else "S"
                self._atualizar_grid()
                
            elif col_id == "#7":
                status = self.tabelas_mapeadas[idx].get("status_analise", "")
                if "não está vazia" in status.lower() or "conflitos" in status.lower():
                    self._mostrar_modal_registros_destino(self.tabelas_mapeadas[idx]["destino"])

    def _mostrar_modal_registros_destino(self, tabela_dest):
        top = ctk.CTkToplevel(self)
        top.title(f"Amostra de Dados - {tabela_dest}")
        
        largura, altura = 900, 650
        top.update_idletasks()
        x = self.winfo_x() + (self.winfo_width() - largura) // 2
        y = self.winfo_y() + (self.winfo_height() - altura) // 2
        top.geometry(f"{largura}x{altura}+{x}+{y}")
        
        top.grab_set()
        
        container = ctk.CTkFrame(top, fg_color="transparent")
        container.pack(fill="both", expand=True, padx=20, pady=15)

        ctk.CTkLabel(container, text="Script SQL", font=ctk.CTkFont(weight="bold")).pack(anchor="w", pady=(0, 2))
        
        txt_sql = ctk.CTkTextbox(container, height=85, fg_color="white", text_color="black", border_width=1, border_color="#d2d2d2")
        txt_sql.pack(fill="x", pady=2)
        txt_sql.insert("1.0", f"SELECT * FROM {tabela_dest}")

        frame_actions = ctk.CTkFrame(container, fg_color="transparent")
        frame_actions.pack(fill="x", pady=5)
        
        combo_limite = ctk.CTkComboBox(frame_actions, values=["Sem Limite", "Limite 50", "Limite 100", "Limite 500", "Limite 1000"], width=130)
        combo_limite.set("Limite 50")
        
        lbl_status = ctk.CTkLabel(frame_actions, text="Aguardando execução...", font=ctk.CTkFont(size=11, weight="bold"))

        ctk.CTkLabel(container, text="Resultado", font=ctk.CTkFont(weight="bold")).pack(anchor="w", pady=(10, 2))
        frame_grid = ctk.CTkFrame(container, border_width=1, border_color="#E1DFDD", fg_color="white")
        frame_grid.pack(fill="both", expand=True)

        def executar_consulta():
            sql = txt_sql.get("1.0", tk.END).strip()
            if not sql: return messagebox.showwarning("Aviso", "O campo Script SQL está vazio.")
            
            sql_upper = sql.upper()
            is_select = sql_upper.startswith("SELECT") or sql_upper.startswith("WITH")
            
            if not is_select:
                if not messagebox.askyesno("Confirmar Execução", "Este script não é uma consulta (SELECT) e pode modificar ou excluir dados no banco de destino.\n\nDeseja continuar?"):
                    return

            limite_str = combo_limite.get()
            limite = None if limite_str == "Sem Limite" else int(re.search(r"\d+", limite_str).group())

            for w in frame_grid.winfo_children(): w.destroy()
            lbl_status.configure(text="Executando script...")
            
            def rodar():
                try:
                    engine = self.painel_destino.obter_engine()
                    
                    if is_select:
                        with engine.connect() as conn:
                            try: total_reg = conn.execute(text(f"SELECT COUNT(*) FROM ({sql}) AS subquery_cnt")).scalar_one()
                            except Exception: total_reg = None
                            
                            res = conn.execution_options(stream_results=True).execute(text(sql))
                            cols = list(res.keys())
                            
                            rows = res.fetchall() if limite is None else res.fetchmany(limite)
                            
                        self.after(0, lambda: exibir(cols, rows, total_reg, limite))
                    else:
                        with engine.begin() as conn:
                            res = conn.execute(text(sql))
                            affected = res.rowcount
                        
                        msg_sucesso = f"Comando executado com sucesso!\n\nLinhas afetadas: {affected}"
                        self.after(0, lambda m=msg_sucesso: exibir_msg(m, cor="#107C41"))
                        
                except Exception as e:
                    self.after(0, lambda msg=str(e): exibir_msg(f"FALHA NA EXECUÇÃO DO SCRIPT:\n\n{msg}", cor="#b00000"))
            
            def exibir(cols, rows, total_reg, limite):
                texto = f"Registros exibidos: {len(rows):,}".replace(",", ".") if total_reg is None else f"Registros na base: {total_reg:,}".replace(",", ".")
                if total_reg is not None and limite is not None and total_reg > limite: texto += f"  |  Exibindo {len(rows):,}".replace(",", ".")
                lbl_status.configure(text=texto)
                
                frame_inner = ctk.CTkFrame(frame_grid, fg_color="transparent")
                frame_inner.pack(fill="both", expand=True)
                
                tree = ttk.Treeview(frame_inner, columns=cols, show="headings")
                sy = AutoScrollbar(frame_inner, orient="vertical", command=tree.yview)
                sx = AutoScrollbar(frame_inner, orient="horizontal", command=tree.xview)
                tree.configure(yscrollcommand=sy.set, xscrollcommand=sx.set)
                
                tree.grid(row=0, column=0, sticky="nsew")
                sy.grid(row=0, column=1, sticky="ns")
                sx.grid(row=1, column=0, sticky="ew")
                frame_inner.grid_columnconfigure(0, weight=1)
                frame_inner.grid_rowconfigure(0, weight=1)
                
                for c in cols:
                    tree.heading(c, text=c)
                    tree.column(c, width=120)
                
                tree.tag_configure("par", background="#F9F9F9")
                tree.tag_configure("impar", background="#FFFFFF")
                
                for idx, r in enumerate(rows):
                    tree.insert("", "end", values=list(r), tags=("par" if idx % 2 == 0 else "impar"))
                    
            def exibir_msg(msg, cor):
                lbl_status.configure(text="Execução finalizada.")
                txt = ctk.CTkTextbox(frame_grid, text_color=cor, fg_color="white", font=ctk.CTkFont(size=13, weight="bold"))
                txt.pack(fill="both", expand=True, padx=10, pady=10)
                txt.insert("1.0", msg)
                txt.configure(state="disabled")

            threading.Thread(target=rodar, daemon=True).start()

        btn_executar = ctk.CTkButton(frame_actions, text="▶ Executar Script", font=fonte_botoes(), fg_color=COR_AZUL_PRIMARY, hover_color=COR_AZUL_HOVER, command=executar_consulta)
        btn_executar.pack(side="left")
        
        ctk.CTkLabel(frame_actions, text="Exibir:").pack(side="left", padx=(15, 5))
        combo_limite.pack(side="left")
        
        lbl_status.pack(side="right", padx=5)

        top.after(200, executar_consulta)

    def _editar_mapeamento_selecionado(self, event):
        if self.tree.identify("region", event.x, event.y) == "cell":
            col_id = self.tree.identify_column(event.x)
            if col_id in ["#1", "#7"]: return
            
        if not self.tree.selection(): return
        item_edit = self.tabelas_mapeadas[self.tree.index(self.tree.selection()[0])]
        try:
            host_origem = self.painel_origem._get_host_valor() or self.painel_origem.combo_driver.get()
            host_destino = self.painel_destino._get_host_valor() or self.painel_destino.combo_driver.get()
            JanelaMapeamento(self, self.painel_origem.obter_engine(), self.painel_destino.obter_engine(), host_origem, host_destino, item_editando=item_edit)
        except Exception as e: messagebox.showerror("Erro", f"Defina as conexões antes de editar:\n\n{e}")

    def adicionar_tabela_mapeada(self, item):
        self.tabelas_mapeadas.append(item); self._atualizar_grid()

    def _atualizar_grid(self):
        for row in self.tree.get_children(): self.tree.delete(row)
        for idx, item in enumerate(self.tabelas_mapeadas):
            ativo = item.get("ativo", "S")
            st = item.get("status_analise", "Pendente")
            progresso = item.get("progresso", "0%")
            
            if ativo == "N":
                tag = "inativo"
                st = "Inativo"
            elif "erro" in st.lower() or "conflitos detectados" in st.lower():
                tag = "erro"
            elif "não está vazia" in st.lower():
                tag = "aviso"
            elif "Pronto para Migração" in st or "Concluído" in progresso:
                tag = "sucesso"
            else:
                tag = "par" if idx % 2 == 0 else "impar"

            self.tree.insert("", "end", values=(
                "☑" if ativo == "S" else "☐", 
                item["origem"], 
                item["destino"], 
                item.get("relacionamentos", 0), 
                f"{item.get('registros', 0):,}".replace(",", "."), 
                progresso, 
                st
            ), tags=(tag,))

        if not self.tabelas_mapeadas:
            self.chk_marcar_todos_var.set(False)
        else:
            todos_ativos = all(item.get("ativo", "S") == "S" for item in self.tabelas_mapeadas)
            self.chk_marcar_todos_var.set(todos_ativos)

    def _salvar_template(self):
        cfg_origem = self.painel_origem.obter_configuracao_dict()
        cfg_destino = self.painel_destino.obter_configuracao_dict()
        
        map_limpos = []
        for m in self.tabelas_mapeadas:
            novo = m.copy()
            for k in ["progresso", "status_analise", "registros", "relacionamentos"]: novo.pop(k, None)
            map_limpos.append(novo)

        dados_salvar = {
            "origem": cfg_origem,
            "destino": cfg_destino,
            "mapeamentos": map_limpos
        }

        caminho_atual = self.lbl_caminho_template.cget("text")
        
        if caminho_atual and os.path.exists(caminho_atual):
            resposta = messagebox.askyesnocancel("Substituir Template", "Deseja substituir as configurações do template atual?", default=messagebox.NO)
            if resposta is None: return
            if resposta:
                try:
                    with open(caminho_atual, "w", encoding="utf-8") as f:
                        json.dump(dados_salvar, f, indent=4, ensure_ascii=False)
                    messagebox.showinfo("Sucesso", "Template atualizado com sucesso!")
                    return
                except Exception as e:
                    messagebox.showerror("Erro", f"Erro ao salvar:\n{e}")
                    return

        nome_origem = (cfg_origem.get("host") or "Origem").replace(".", "_").replace("\\", "_")
        nome_destino = (cfg_destino.get("host") or "Destino").replace(".", "_").replace("\\", "_")
        sugestao_nome = f"{nome_origem}_{nome_destino}.json"

        caminho = filedialog.asksaveasfilename(
            defaultextension=".json", 
            initialfile=sugestao_nome,
            filetypes=[("JSON", "*.json")]
        )
        
        if caminho:
            try:
                with open(caminho, "w", encoding="utf-8") as f: 
                    json.dump(dados_salvar, f, indent=4, ensure_ascii=False)
                self.lbl_caminho_template.configure(text=caminho)
                messagebox.showinfo("Sucesso", "Template salvo com sucesso!")
            except Exception as e:
                messagebox.showerror("Erro", f"Erro ao salvar:\n{e}")

    def _carregar_template(self):
        caminho = filedialog.askopenfilename(filetypes=[("JSON", "*.json")])
        if caminho:
            try:
                with open(caminho, "r", encoding="utf-8") as f: dados = json.load(f)
                
                if "origem" in dados: self.painel_origem.carregar_configuracao_dict(dados["origem"])
                if "destino" in dados: self.painel_destino.carregar_configuracao_dict(dados["destino"])

                self.tabelas_mapeadas = dados.get("mapeamentos", [])
                
                for item in self.tabelas_mapeadas:
                    item["progresso"] = "0%"
                    item["status_analise"] = "Pendente"
                    item["registros"] = 0
                    item["relacionamentos"] = len(item.get("mapeamento_colunas", []))
                    
                self.lbl_caminho_template.configure(text=caminho)
                self._atualizar_grid()
            except Exception as e: messagebox.showerror("Erro", f"Não foi possível ler:\n{e}")

    def _analisar_tabelas(self):
        if not self.tabelas_mapeadas: 
            return messagebox.showwarning("Aviso", "Não há tabelas mapeadas para analisar.")
            
        if not self.painel_origem.conectado or not self.painel_destino.conectado: 
            return messagebox.showwarning("Aviso", "Para analisar os relacionamentos, verifique as conexões da Origem e do Destino.")

        try: 
            engine_origem = self.painel_origem.obter_engine()
            engine_destino = self.painel_destino.obter_engine()
        except Exception as e: 
            return messagebox.showerror("Erro", f"Falha ao obter os dados da conexão:\n{e}")
            
        def thread_analise():
            self.log_evento("🔍 ANÁLISE INICIADA", "Iniciando contagem de registros e verificação de conflitos de Chave Primária (PK)...")
            has_warnings = False
            
            try:
                with engine_origem.connect() as conn_origem, engine_destino.connect() as conn_destino:
                    for item in self.tabelas_mapeadas:
                        if item.get("ativo") != "S":
                            item["status_analise"] = "Inativo"
                            self.after(0, self._atualizar_grid)
                            continue
                        
                        tabela_dest = item["destino"]
                        item["status_analise"] = "Analisando..."
                        self.after(0, self._atualizar_grid)

                        total_reg = conn_origem.execute(text(f"SELECT COUNT(*) FROM ({item['sql']}) AS subquery")).scalar_one()
                        item["registros"] = total_reg
                        item["relacionamentos"] = len(item.get("mapeamento_colunas", []))

                        map_cols = item.get("mapeamento_colunas", [])
                        pks_dest = _obter_chaves_primarias(engine_destino, tabela_dest)
                        
                        res_check = conn_destino.execute(text(f"SELECT 1 FROM {tabela_dest}"))
                        is_dest_vazia = res_check.fetchone() is None
                        
                        if pks_dest and map_cols:
                            pk_mappings = [m for m in map_cols if m["destino"].upper() in [pk.upper() for pk in pks_dest]]
                            
                            if pk_mappings:
                                try:
                                    if is_dest_vazia:
                                        item["status_analise"] = "Pronto para Migração"
                                    else:
                                        cols_dest_query = ", ".join([m["destino"] for m in pk_mappings])
                                        res_dest = conn_destino.execute(text(f"SELECT {cols_dest_query} FROM {tabela_dest}"))
                                        
                                        dest_keys = {tuple(str(v).strip() if v is not None else "" for v in row) for row in res_dest}
                                        
                                        res_orig = conn_origem.execution_options(stream_results=True).execute(text(item["sql"]))
                                        conflitos_count = 0
                                        exemplos_conflito = []
                                        
                                        try: headers = res_orig.keys()
                                        except: headers = []
                                        
                                        for row in res_orig:
                                            r_dict = row._asdict() if hasattr(row, "_asdict") else (dict(row._mapping) if hasattr(row, "_mapping") else dict(zip(headers, row)))
                                            chave_origem = tuple(str(r_dict.get(m["origem"], "")).strip() for m in pk_mappings)
                                            
                                            if chave_origem in dest_keys:
                                                conflitos_count += 1
                                                val_str = " - ".join(chave_origem) if len(chave_origem) > 1 else chave_origem[0]
                                                if val_str not in exemplos_conflito:
                                                    exemplos_conflito.append(val_str)
                                                    
                                        if conflitos_count > 0:
                                            has_warnings = True
                                            colunas_conflito = ", ".join([m['destino'] for m in pk_mappings])
                                            amostras_txt = ", ".join(exemplos_conflito[:25])
                                            msg_log = f"Conflito PK Identificado na tabela {tabela_dest} -> {colunas_conflito}: {amostras_txt}"
                                            
                                            self.log_evento("⚠️ ALERTA DE CONFLITO PK", msg_log)
                                            item["status_analise"] = f"{conflitos_count} conflitos detectados!"
                                        else:
                                            item["status_analise"] = "Tabela não está vazia (Clique p/ ver)"
                                            
                                except Exception as err_pk:
                                    has_warnings = True
                                    self.log_evento("🔴 ERRO PK", f"Falha técnica ao tentar validar chaves na {tabela_dest}: {err_pk}")
                                    item["status_analise"] = "Erro ao validar PKs"
                            else:
                                item["status_analise"] = "Pronto para Migração" if is_dest_vazia else "Tabela não está vazia (Clique p/ ver)"
                        else:
                            item["status_analise"] = "Pronto para Migração" if is_dest_vazia else "Tabela não está vazia (Clique p/ ver)"
                            
                        self.after(0, self._atualizar_grid)

                self.log_evento("✅ ANÁLISE FINALIZADA", "Todas as tabelas ativas foram analisadas.")
                
                if has_warnings:
                    msg = "Análise de relacionamento finalizada.\n⚠️ Foram identificados avisos em uma ou mais tabelas. Consulte a aba Log de Eventos para mais detalhes."
                    self.after(0, lambda: messagebox.showwarning("Aviso de Análise", msg))
                else:
                    self.after(0, lambda: messagebox.showinfo("Análise Concluída", "Análise de relacionamento finalizada sem avisos!"))
                    
            except Exception as e:
                erro_msg = str(e)
                self.after(0, lambda msg=erro_msg: [self.log_evento("🔴 ERRO ANÁLISE", msg), messagebox.showerror("Erro", f"Falha grave na análise:\n{msg}")])
                
        threading.Thread(target=thread_analise, daemon=True).start()

    def _interromper_processo(self):
        self.cancelar_execucao = True
        self.log_evento("⏹️ AÇÃO", "Usuário solicitou interrupção da migração.")
        for item in self.tabelas_mapeadas:
            if "%" in str(item.get("progresso", "")): item["progresso"] = "Interrompido"
        self._atualizar_grid()
        messagebox.showwarning("Interrompido", "Processo de migração interrompido.")

    def _formatar_barra_progresso(self, processados, total):
        if total and total > 0:
            pct = min((processados / total) * 100, 100)
            bar = "█" * int(pct/10) + "░" * (10 - int(pct/10))
            
            proc_str = f"{processados:,}".replace(",", ".")
            tot_str = f"{total:,}".replace(",", ".")
            
            return f"[{bar}] {pct:.1f}% ({proc_str} / {tot_str})"
        return f"{processados:,} processados".replace(",", ".")

    def _iniciar_migracao(self):
        if not self.tabelas_mapeadas: return messagebox.showwarning("Aviso", "Adicione tabelas mapeadas antes de executar.")
        if not self.painel_origem.conectado or not self.painel_destino.conectado: return messagebox.showwarning("Aviso", "Verifique as conexões antes de executar.")
        self.cancelar_execucao = False
        self.log_evento("▶️ AÇÃO", "Iniciando processamento de migração.")
        threading.Thread(target=self._executar_migracao_thread, args=(self.painel_origem.obter_engine(), self.painel_destino.obter_engine()), daemon=True).start()

    def _executar_migracao_thread(self, engine_origem, engine_destino):
        try:
            chunk_size = 5000
            for item in self.tabelas_mapeadas:
                if self.cancelar_execucao: break
                
                if item.get("ativo") != "S":
                    continue

                tabela_dest = item["destino"]
                map_cols = item.get("mapeamento_colunas", [])
                
                if not map_cols:
                    item["progresso"] = "Erro (Sem mapeamento)"
                    self.after(0, self._atualizar_grid)
                    continue

                cols_orig = [mp["origem"] for mp in map_cols]
                colunas_sql = ", ".join([mp["destino"] for mp in map_cols])
                parametros_seguros = [f":p_{i}" for i in range(len(cols_orig))]
                params_sql = ", ".join(parametros_seguros)
                
                insert_query = text(f"INSERT INTO {tabela_dest} ({colunas_sql}) VALUES ({params_sql})")

                item["progresso"] = self._formatar_barra_progresso(0, item.get("registros", 0))
                self.after(0, self._atualizar_grid)

                with engine_origem.connect() as conn_origem:
                    result = conn_origem.execution_options(stream_results=True).execute(text(item["sql"]))
                    
                    with engine_destino.begin() as conn_destino:
                        registros_processados = 0
                        while True:
                            if self.cancelar_execucao: break
                            lote_linhas = result.fetchmany(chunk_size)
                            if not lote_linhas: break
                            
                            lote_dicts = []
                            for row in lote_linhas:
                                r_dict = row._asdict() if hasattr(row, "_asdict") else (dict(row._mapping) if hasattr(row, "_mapping") else dict(zip(result.keys(), row)))
                                lote_dicts.append({f"p_{i}": r_dict.get(cols_orig[i]) for i in range(len(cols_orig))})

                            try:
                                conn_destino.execute(insert_query, lote_dicts)
                            except Exception as db_err:
                                self.log_evento("🔴 ERRO INSERÇÃO", f"Falha no lote da tabela {tabela_dest}:\n{str(db_err)}")
                                raise db_err

                            registros_processados += len(lote_linhas)
                            item["progresso"] = self._formatar_barra_progresso(registros_processados, item.get("registros", 0))
                            self.after(0, self._atualizar_grid)

                if self.cancelar_execucao: item["progresso"] = "Interrompido"
                else:
                    item["progresso"] = "Concluído (100%)"
                    self.log_evento("✅ SUCESSO", f"Tabela {tabela_dest} finalizada. {registros_processados} registros migrados.")
                
                self.after(0, self._atualizar_grid)

            if not self.cancelar_execucao:
                self.log_evento("🚀 SUCESSO GLOBAL", "Processo de migração concluído!")
                self.after(0, lambda: messagebox.showinfo("Sucesso", "Migração concluída com sucesso!"))

        except Exception as e:
            erro_msg = str(e)
            self.log_evento("💥 ERRO FATAL", erro_msg)
            self.after(0, lambda msg=erro_msg: messagebox.showerror("Erro de Migração", f"Verifique a aba 'Log de Eventos'. Erro detalhado:\n\n{msg}"))

if __name__ == "__main__":
    app = MigradorNativoApp()
    app.mainloop()