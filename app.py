import os
import io
import re
import json
import sqlite3
import hashlib
import shutil
import threading
import time as _time
from datetime import datetime, timedelta, timezone
from functools import wraps

import pandas as pd
from flask import (Flask, render_template, request, redirect, url_for,
                   session, jsonify, send_file, flash, g, Response)
from werkzeug.security import generate_password_hash, check_password_hash

BR_TZ = timezone(timedelta(hours=-3))

def now_br():
    return datetime.now(BR_TZ).replace(tzinfo=None)

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
ARQUIVOS_DIR = os.path.join(BASE_DIR, "ARQUIVOS")
DB_PATH = os.path.join(BASE_DIR, "data", "bdgd.db")

EMPRESA_CORES = {
    "PIRATININGA": {"cor": "#f97316", "bg": "#fff7ed", "nome_curto": "PIRA"},
    "SANTA CRUZ":  {"cor": "#16a34a", "bg": "#f0fdf4", "nome_curto": "SANTA"},
}

app = Flask(__name__, template_folder=os.path.join(BASE_DIR, "templates"),
            static_folder=os.path.join(BASE_DIR, "static"))
app.secret_key = os.environ.get("BDGD_SECRET_KEY") or os.urandom(32)

FILE_CATEGORY_MAP = {
    "clientes_piratininga.xlsx":   {"categoria": "Erros_Consumidor",          "empresa": "PIRATININGA"},
    "clientes_santa_cruz.xlsx":    {"categoria": "Erros_Consumidor",          "empresa": "SANTA CRUZ"},
    "IP_BDGD_PIRA.xlsx":           {"categoria": "Erros_Iluminacao_Publica",  "empresa": "PIRATININGA"},
    "IP_BDGD_SANTA.xlsx":          {"categoria": "Erros_Iluminacao_Publica",  "empresa": "SANTA CRUZ"},
    "POSTE_BDGD_PIRA.xlsx":        {"categoria": "Erros_Poste",              "empresa": "PIRATININGA"},
    "POSTE_BDGD_SANTA.xlsx":       {"categoria": "Erros_Poste",              "empresa": "SANTA CRUZ"},
    "RAMAL_AEREO_BDGD_PIRA.xlsx":  {"categoria": "Erros_Ramal",             "empresa": "PIRATININGA"},
    "RAMAL_AEREO_BDGD_SANTA.xlsx": {"categoria": "Erros_Ramal",             "empresa": "SANTA CRUZ"},
    #"SECUNDARIO_BDGD_PIRA.xlsx":  {"categoria": "Erros_Vao_Secundario",  "empresa": "PIRATININGA"},  # temporariamente desativado (51 MB)
    #"SECUNDARIO_BDGD_SANTA.xlsx":  {"categoria": "Erros_Vao_Secundario", "empresa": "SANTA CRUZ"},  # temporariamente desativado (25 MB)
    "RECLOSER_BDGD_PIRA.xlsx":     {"categoria": "Erros_Posto_Religador", "empresa": "PIRATININGA"},
    "RECLOSER_BDGD_SANTA.xlsx":    {"categoria": "Erros_Posto_Religador", "empresa": "SANTA CRUZ"},
    "SECUNDARIO_SUBT_BDGD_PIRA.xlsx":  {"categoria": "Erros_Vao_Secundario_Subt", "empresa": "PIRATININGA"},
    "SECUNDARIO_SUBT_BDGD_SANTA.xlsx":  {"categoria": "Erros_Vao_Secundario_Subt", "empresa": "SANTA CRUZ"},
    # Posto Chave (faca)
    "POSTO_CHAVE_FACA_BDGD_PIRA.xlsx":         {"categoria": "Erros_Posto_Chave",          "empresa": "PIRATININGA"},
    "POSTO_CHAVE_FACA_BDGD_SANTA.xlsx":        {"categoria": "Erros_Posto_Chave",          "empresa": "SANTA CRUZ"},
    "POSTO_CHAVE_FACA_FILHO_BDGD_PIRA.xlsx":   {"categoria": "Erros_Posto_Chave_Filho",    "empresa": "PIRATININGA"},
    "POSTO_CHAVE_FACA_FILHO_BDGD_SANTA.xlsx":  {"categoria": "Erros_Posto_Chave_Filho",    "empresa": "SANTA CRUZ"},
    # Posto Chave Fusível
    "POSTO_CHAVE_FUSIVEL_BDGD_PIRA.xlsx":        {"categoria": "Erros_Posto_Chave_Fusivel",  "empresa": "PIRATININGA"},
    "POSTO_CHAVE_FUSIVEL_BDGD_SANTA.xlsx":       {"categoria": "Erros_Posto_Chave_Fusivel",  "empresa": "SANTA CRUZ"},
    "POSTO_CHAVE_FUSIVEL_FILHO_BDGD_PIRA.xlsx":  {"categoria": "Erros_Posto_Chave_Fusivel_Filho",  "empresa": "PIRATININGA"},
    "POSTO_CHAVE_FUSIVEL_FILHO_BDGD_SANTA.xlsx": {"categoria": "Erros_Posto_Chave_Fusivel_Filho",  "empresa": "SANTA CRUZ"},
    # Posto Regulador de Tensão
    "POSTO_REGULADOR_BDGD_PIRA.xlsx":        {"categoria": "Erros_Posto_Regulador_Tensao", "empresa": "PIRATININGA"},
    "POSTO_REGULADOR_BDGD_SANTA.xlsx":       {"categoria": "Erros_Posto_Regulador_Tensao", "empresa": "SANTA CRUZ"},
    "POSTO_REGULADOR_FILHO_BDGD_PIRA.xlsx":  {"categoria": "Erros_Posto_Regulador_Tensao", "empresa": "PIRATININGA"},
    "POSTO_REGULADOR_FILHO_BDGD_SANTA.xlsx": {"categoria": "Erros_Posto_Regulador_Tensao", "empresa": "SANTA CRUZ"},
    # Posto Trafo Subterrâneo
    "POSTO_TRAFO_SUBT_BDGD_PIRA.xlsx":   {"categoria": "Erros_Posto_Trafo_Subt", "empresa": "PIRATININGA"},
    "POSTO_TRAFO_SUBT_BDGD_SANTA.xlsx":  {"categoria": "Erros_Posto_Trafo_Subt", "empresa": "SANTA CRUZ"},
    # Posto Trafo Aéreo
    "POSTO_TRAFO_AEREO_BDGD_PIRA.xlsx":  {"categoria": "Erros_Posto_Trafo",      "empresa": "PIRATININGA"},  
    "POSTO_TRAFO_AEREO_BDGD_SANTA.xlsx": {"categoria": "Erros_Posto_Trafo",      "empresa": "SANTA CRUZ"},  
    # Vão Primário (Aéreo)
    "PRIMARIO_AEREO_BDGD_PIRA.xlsx":     {"categoria": "Erros_Vao_Primario",     "empresa": "PIRATININGA"},
    "PRIMARIO_AEREO_BDGD_SANTA.xlsx":    {"categoria": "Erros_Vao_Primario",     "empresa": "SANTA CRUZ"},
    # Ramal Subterrâneo
    "RAMAL_SUBT_BDGD_PIRA.xlsx":         {"categoria": "Erros_Ramal_Subterraneo", "empresa": "PIRATININGA"},
    "RAMAL_SUBT_BDGD_SANTA.xlsx":        {"categoria": "Erros_Ramal_Subterraneo", "empresa": "SANTA CRUZ"},
    # Posto Chave Subterrânea
    "POSTO_CHAVE_SUBT_BDGD_PIRA.xlsx":   {"categoria": "Erros_Posto_Chave_Subterranea", "empresa": "PIRATININGA"},
    "POSTO_CHAVE_SUBT_BDGD_SANTA.xlsx":  {"categoria": "Erros_Posto_Chave_Subterranea", "empresa": "SANTA CRUZ"},
    # Posto Capacitor
    "POSTO_CAPACITOR_BDGD_PIRA.xlsx":    {"categoria": "Erros_Posto_Capacitor",    "empresa": "PIRATININGA"},
    "POSTO_CAPACITOR_BDGD_SANTA.xlsx":   {"categoria": "Erros_Posto_Capacitor",    "empresa": "SANTA CRUZ"},
}

ALL_CATEGORIES = [
    "Erros_Consumidor", "Erros_Iluminacao_Publica", "Erros_Poste",
    "Erros_Posto_Capacitor", "Erros_Posto_Chave", "Erros_Posto_Chave_Filho",
    "Erros_Posto_Chave_Fusivel", "Erros_Posto_Chave_Fusivel_Filho",
    "Erros_Posto_Chave_Subterranea",
    "Erros_Posto_Regulador_Tensao", "Erros_Posto_Religador",
    "Erros_Posto_Trafo", "Erros_Posto_Trafo_Subt", "Erros_Ramal",
    "Erros_Ramal_Subterraneo", "Erros_Vao_Primario",
    "Erros_Vao_Secundario", "Erros_Vao_Secundario_Subt"
]
# Categorias que existem no banco mas NÃO entram na contagem principal da BDGD
EXCLUDED_BDGD_CATEGORIES = [
    "Erros_Posto_Fusivel_SC",
    "Erros_Posto_Regulador_Tensao_Filho",
]
MAPPED_CATEGORIES = [
    "Erros_Consumidor", "Erros_Iluminacao_Publica", "Erros_Poste",
    "Erros_Ramal", "Erros_Ramal_Subterraneo",
    "Erros_Vao_Primario", "Erros_Vao_Secundario", "Erros_Vao_Secundario_Subt",
    "Erros_Posto_Chave", "Erros_Posto_Chave_Filho",
    "Erros_Posto_Chave_Fusivel", "Erros_Posto_Chave_Fusivel_Filho",
    "Erros_Posto_Chave_Subterranea",
    "Erros_Posto_Capacitor",
    "Erros_Posto_Regulador_Tensao", "Erros_Posto_Religador",
    "Erros_Posto_Trafo", "Erros_Posto_Trafo_Subt",
]

ID_COLUMN_MAP = {
    "Erros_Consumidor": "INSTALACAO",
    "Erros_Iluminacao_Publica": "Id",
    "Erros_Poste": "Id",
    "Erros_Ramal": "Id",
    "Erros_Ramal_Subterraneo": "Id",
    "Erros_Vao_Primario": "Id",
    "Erros_Vao_Secundario": "Id",
    "Erros_Vao_Secundario_Subt": "Id",
    "Erros_Posto_Chave": "Id",
    "Erros_Posto_Chave_Filho": "Id",
    "Erros_Posto_Chave_Fusivel": "Id",
    "Erros_Posto_Chave_Fusivel_Filho": "Id",
    "Erros_Posto_Chave_Subterranea": "Id",
    "Erros_Posto_Capacitor": "Id",
    "Erros_Posto_Regulador_Tensao": "Id",
    "Erros_Posto_Religador": "Id",
    "Erros_Posto_Trafo": "Id",
    "Erros_Posto_Trafo_Subt": "Id",
}
MUNICIPIO_COLUMN_MAP = {"Erros_Consumidor": "MUNICIPIO"}

# Todas as subcategorias possíveis por categoria (colunas Erro_* dos arquivos Excel)
ALL_SUBCATEGORIES = {
    "Erros_Consumidor": [
        "ERRO_UC_PONTO_ENTREGA_VAZIO", "ERRO_UC_POSTO_TRAFO_INEXISTENTE",
        "ERRO_UC_POSTO_TRAFO_VAZIO", "ERRO_UC_GRPA_OU_B_OPT_TR_PROPRIO", "ERRO_UC_GRPB_TR_PARTICULAR"
    ],
    "Erros_Iluminacao_Publica": [
        "Erro_IP_Data_Instalação_Vazio", "Erro_IP_Fases_Vazio_ou_NC", "Erro_IP_Instalação_Vazio",
        "Erro_IP_Posto_Referencia_Inexistente", "Erro_IP_Posto_Referencia_Vazio",
        "Erro_IP_Qtdd_Lampada_Vazio_ou_NC", "Erro_IP_Qtdd_Luminaria_Vazio_ou_0"
    ],
    "Erros_Poste": [
        "Erro_Poste_Comprimento_Nominal_Vazio_ou_NC_ou_0", "Erro_Poste_Formato_Vazio_ou_NC",
        "Erro_Poste_Material_Vazio_ou_NC", "Erro_Poste_Nó_Estrutural_e_Estai_Inexistentes",
        "Erro_Poste_Propriedade_NC", "Erro_Poste_Resistência_Nominal_Vazio_ou_NC_ou_0",
        "Erro_Poste_Status_Dif_Existente"
    ],
    "Erros_Posto_Capacitor": [
        "Erro_Capacitor_Fase_Vazio_ou_NC", "Erro_Capacitor_Potência_Reativa_Nominal_Vazio_ou_NC_ou_0",
        "Erro_Capacitor_Quantidade_Vazio_ou_0", "Erro_Capacitor_Status_Dif_Existente",
        "Erro_Capacitor_Tensão_Nominal_Vazio_ou_NC_ou_0", "Erro_Ch_Comando_Corrente_Nominal_Vazio",
        "Erro_Ch_Comando_Estado_Normal_Vazio_ou_NC", "Erro_Ch_Comando_Fase_Vazio_ou_NC",
        "Erro_Ch_Comando_Status_Dif_Existente", "Erro_Ch_Comando_Tipo_Vazio",
        "Erro_Posto_Capacitor_Alimentador_Vazio", "Erro_Posto_Capacitor_Capacitor_Série",
        "Erro_Posto_Capacitor_Conexão_Vazio_ou_NC", "Erro_Posto_Capacitor_Data_Instalação_Vazio",
        "Erro_Posto_Capacitor_Estado_Normal_Vazio_ou_NC", "Erro_Posto_Capacitor_Fases_Vazio_ou_NC",
        "Erro_Posto_Capacitor_Número_Equipamanto_Vazio", "Erro_Posto_Capacitor_Propriedade_NC",
        "Erro_Posto_Capacitor_Sem_Capacitor", "Erro_Posto_Capacitor_Status_Dif_Existente",
        "Erro_Posto_Capacitor_Tensão_Operação_KV_Vazio_ou_NC_ou_0", "Erro_Posto_Capacitor_Tipo_Controle_Vazio_ou_NC"
    ],
    "Erros_Posto_Chave": [
        "Erro_Posto_Chave_Alimentador_Vazio", "Erro_Posto_Chave_Data_Instalação_Vazio",
        "Erro_Posto_Chave_Estado_Normal_Vazio", "Erro_Posto_Chave_Fases_NC_ou_Vazio",
        "Erro_Posto_Chave_Objeto_Scada_Vazio_ou_NC", "Erro_Posto_Chave_Propriedade_NC_ou_Vazio",
        "Erro_Posto_Chave_Sem_Chave", "Erro_Posto_Chave_Status_Dif_Existente",
        "Erro_Posto_Chave_Tensão_Nominal_0_ou_NC_ou_Vazio", "Erro_Posto_Chave_Tipo_Instalação_NC_ou_Vazio",
        "Erro_Posto_Chave_Tipo_Isolação_NC_ou_Vazio", "Erro_Posto_Chave_Tipo_Operação_Vazio"
    ],
    "Erros_Posto_Chave_Filho": [
        "Erro_Chave_Corrente_Nominal_Vazio_ou_0_ou_200", "Erro_Chave_Estado_Normal_Vazio",
        "Erro_Chave_Fase", "Erro_Chave_Meio_Isolação_Vazio",
        "Erro_Chave_Status_Dif_Existente", "Erro_Chave_Tensão_Nominal_0_ou_NC_ou_Vazio"
    ],
    "Erros_Posto_Chave_Fusivel": [
        "Erro_Posto_Chave_Fusível_Alimentador_Vazio", "Erro_Posto_Chave_Fusível_Data_Instalação_Vazio",
        "Erro_Posto_Chave_Fusível_Estado_Normal_Vazio", "Erro_Posto_Chave_Fusível_Modo_Conexão_Rede_NC_ou_Vazio",
        "Erro_Posto_Chave_Fusível_Propriedade_NC_ou_Vazio", "Erro_Posto_Chave_Fusível_Sem_Filho",
        "Erro_Posto_Chave_Fusível_Status_Dif_Existente", "Erro_Posto_Chave_Fusível_Tipo_Instalação_NC_ou_Vazio"
    ],
    "Erros_Posto_Chave_Fusivel_Filho": [
        "Erro_Chave_Fusível_Elo_NC_ou_Inexistente_ou_Vazio", "Erro_Chave_Fusível_Estado_Normal_Vazio",
        "Erro_Chave_Fusível_Fase_Vazio_ou_NC", "Erro_Chave_Fusível_Status_Dif_Existente",
        "Erro_Chave_Fusível_Tipo_0_ou_NC_ou_Vazio"
    ],
    "Erros_Posto_Chave_Subterranea": [
        "Erro_Chave_Subt_Estado_Normal_Vazio", "Erro_Chave_Subt_Fase_NC_ou_Vazio",
        "Erro_Chave_Subt_Status_Dif_Existente", "Erro_Chave_Subt_Tipo_Vazio_ou_NC",
        "Erro_Posto_Chave_Subt_Alimentador_Vazio", "Erro_Posto_Chave_Subt_Corrente_Nominal_Vazio",
        "Erro_Posto_Chave_Subt_Data_Instalação_Vazio", "Erro_Posto_Chave_Subt_Estado_Normal_Vazio",
        "Erro_Posto_Chave_Subt_Objeto_Scada_Vazio_ou_NC", "Erro_Posto_Chave_Subt_Sem_Chave_Subt",
        "Erro_Posto_Chave_Subt_Status_Dif_Existente", "Erro_Posto_Chave_Subt_Tipo_Instalação_Vazio_ou_NC"
    ],
    "Erros_Posto_Regulador_Tensao": [
        "Erro_Posto_RT_Alimentador_Vazio", "Erro_Posto_RT_Data_Instalação_Vazio",
        "Erro_Posto_RT_Fase_Vazio_ou_NC", "Erro_Posto_RT_Modo_Operação_Vazio_ou_NC",
        "Erro_Posto_RT_Objeto_Scada_Vazio_ou_NC", "Erro_Posto_RT_Propriedade_NC_ou_Vazio",
        "Erro_Posto_RT_Sem_Regulador_Tensão", "Erro_Posto_RT_Status_Dif_Existente",
        "Erro_Posto_RT_Tipo_Instalação_Vazio_ou_NC", "Erro_Posto_RT_Tipo_Ligação_Vazio_ou_NC"
    ],
    "Erros_Posto_Religador": [
        "Erro_Controle_RL_Número_Equipamento_Vazio_ou_0", "Erro_Controle_RL_Status_Dif_Existente",
        "Erro_Posto_RL_Alimentador_Vazio", "Erro_Posto_RL_Bypassado_Vazio_ou_NC",
        "Erro_Posto_RL_Data_Instalação_Vazio", "Erro_Posto_RL_Fases_Vazio_ou_NC",
        "Erro_Posto_RL_Objeto_Scada_Vazio_ou_NC", "Erro_Posto_RL_Propriedade_NC",
        "Erro_Posto_RL_Sem_Religador", "Erro_Posto_RL_Status_Dif_Existente",
        "Erro_Posto_RL_Utilização_Vazio_ou_NC", "Erro_RL_Capacidade_Chave_Bypass_Vazio",
        "Erro_RL_Fase_Vazio_ou_NC", "Erro_RL_Status_Dif_Existente"
    ],
    "Erros_Posto_Trafo": [
        "Erro_Posto_TR_Alimentador_Vazio", "Erro_Posto_TR_Corta_Circuito_A_Vazio_ou_NC_ou_0",
        "Erro_Posto_TR_Data_Instalação_Vazio", "Erro_Posto_TR_Propriedade_NC",
        "Erro_Posto_TR_Sem_Equipamento", "Erro_Posto_TR_Status_Dif_Existente",
        "Erro_Posto_TR_Tensão_Primária_Vazio", "Erro_Posto_TR_Tensão_Secundária",
        "Erro_Posto_TR_Tipo_Instalação_Vazio_ou_NC", "Erro_Posto_TR_Tipo_Ligação",
        "Erro_TR_Fase", "Erro_TR_KVA", "Erro_TR_Número_Equipamento_Vazio_ou_0",
        "Erro_TR_Tap_Ligado_AT_Vazio_ou_NC_ou_0", "Erro_TR_Tipo_Isolação_Vazio_ou_NC"
    ],
    "Erros_Posto_Trafo_Subt": [
        "Erro_Posto_TR_Subt_Alimentador_Vazio", "Erro_Posto_TR_Subt_Chave_Fusível_A",
        "Erro_Posto_TR_Subt_Data_Instalação_Vazio", "Erro_Posto_TR_Subt_Propriedade_NC",
        "Erro_Posto_TR_Subt_Sem_Carga", "Erro_Posto_TR_Subt_Sem_Equipamento",
        "Erro_Posto_TR_Subt_Status_Dif_Existente", "Erro_Posto_TR_Subt_Tensão_Primária_Vazio",
        "Erro_Posto_TR_Subt_Tensão_Secundária", "Erro_Posto_TR_Subt_Tipo_Instalação_Vazio_ou_NC",
        "Erro_Posto_TR_Subt_Tipo_Ligação", "Erro_TR_Subt_Fase", "Erro_TR_Subt_KVA",
        "Erro_TR_Subt_Número_Equipamento_Vazio_ou_0", "Erro_TR_Subt_Tap_Ligado_AT_Vazio_ou_NC_ou_0",
        "Erro_TR_Subt_Tipo_Isolação_Vazio_ou_NC"
    ],
    "Erros_Ramal": [
        "Erro_Rml_Aéreo_Alimentador_Vazio", "Erro_Rml_Aéreo_Arranjo_Vazio_ou_Contém_NC",
        "Erro_Rml_Aéreo_Cabo_Neutro_Vazio_ou_NC", "Erro_Rml_Aéreo_Comprimento_Maior_40m",
        "Erro_Rml_Aéreo_Comprimento_Menor_1m", "Erro_Rml_Aéreo_Código_Arranjo_Vazio",
        "Erro_Rml_Aéreo_Fases_Vazio_ou_NC", "Erro_Rml_Aéreo_Fases_por_Arranjo",
        "Erro_Rml_Aéreo_Posto_Referência_Vazio", "Erro_Rml_Aéreo_Posto_Trafo_Inexistente",
        "Erro_Rml_Aéreo_Propriedade_NC_ou_Vazia", "Erro_Rml_Aéreo_Status_Dif_Existente",
        "Erro_Rml_Aéreo_Tensão_Nominal_Vazio"
    ],
    "Erros_Ramal_Subterraneo": [
        "Erro_Rml_Subt_Alimentador_Vazio", "Erro_Rml_Subt_Arranjo_Vazio_ou_Contém_NC",
        "Erro_Rml_Subt_Cabo_Neutro_Vazio_ou_NC", "Erro_Rml_Subt_Comprimento_Maior_40m",
        "Erro_Rml_Subt_Comprimento_Menor_1m", "Erro_Rml_Subt_Código_Arranjo_Vazio",
        "Erro_Rml_Subt_Fases_Vazio_ou_NC", "Erro_Rml_Subt_Fases_por_Arranjo",
        "Erro_Rml_Subt_Posto_Referência_Vazio", "Erro_Rml_Subt_Posto_Trafo_Inexistente",
        "Erro_Rml_Subt_Propriedade_NC", "Erro_Rml_Subt_Status_Dif_Existente",
        "Erro_Rml_Subt_Tensão_Nominal_Vazio"
    ],
    "Erros_Vao_Primario": [
        "Erro_Vão_Prim_Alimentador_Vazio", "Erro_Vão_Prim_Arranjo_Vazio_ou_NC_ou_",
        "Erro_Vão_Prim_Comprimento_Maior_500m", "Erro_Vão_Prim_Comprimento_Menor_1m",
        "Erro_Vão_Prim_Código_Arranjo_Vazio", "Erro_Vão_Prim_Fases_Vazio_ou_NC",
        "Erro_Vão_Prim_Propriedade_NC_ou_Vazia", "Erro_Vão_Prim_Status_Dif_Existente",
        "Erro_Vão_Prim_Tipo_de_Montagem_Vazio_ou_NC"
    ],
    "Erros_Vao_Secundario": [],
    "Erros_Vao_Secundario_Subt": [
        "Erro_Vão_Sec_Subt_Alimentador_Vazio", "Erro_Vão_Sec_Subt_Arranjo_Vazio_ou_Contém_NC",
        "Erro_Vão_Sec_Subt_Cabo_Neutro_Vazio_ou_NC", "Erro_Vão_Sec_Subt_Classe_Oper_Vazio_ou_NC",
        "Erro_Vão_Sec_Subt_Comprimento_Maior_100m", "Erro_Vão_Sec_Subt_Comprimento_Menor_1m",
        "Erro_Vão_Sec_Subt_Código_Arranjo_Vazio", "Erro_Vão_Sec_Subt_Fases_Vazio_ou_NC",
        "Erro_Vão_Sec_Subt_Posto_Referência_Vazio", "Erro_Vão_Sec_Subt_Propriedade_NC",
        "Erro_Vão_Sec_Subt_Status_Dif_Existente", "Erro_Vão_Sec_Subt_Tensão_Nominal_Vazio",
        "Erro_Vão_Sec_Subt_Tipo_Montagem_Vazio_ou_NC"
    ],
}

# Subcategorias de erro que devem ser ignoradas na ingestão (case-insensitive)
EXCLUDED_ERROR_COLUMNS = {
    "erro_rml_aéreo_comprimento_maior_40m",
    "erro_rml_aereo_comprimento_maior_40m",
}

# Subcategorias que são ingeridas normalmente, mas NÃO contam no painel principal.
# Aparecem apenas em "Casos Fora da BDGD".
FORA_BDGD_SUBCATEGORIAS = {
    # Posto Trafo (Aéreo)
    "erro_posto_tr_sem_carga",
    "erro_tr_número_equipamento_vazio_ou_0",
    "erro_tr_numero_equipamento_vazio_ou_0",
    "erro_tr_status_dif_existente",
    "erro_posto_tr_status_dif_existente",
    # Posto Trafo Subterrâneo
    "erro_posto_tr_subt_sem_carga",
    "erro_posto_tr_subt_numero_equipamento_vazio_ou_0",
    "erro_tr_subt_número_equipamento_vazio_ou_0",
    "erro_tr_subt_numero_equipamento_vazio_ou_0",
    "erro_posto_tr_subt_status_dif_existente",
    "erro_tr_subt_status_dif_existente",
    "erro_posto_tr_subt_sem_carga",
}

def _is_fora_bdgd_sub(col: str) -> bool:
    return str(col).strip().lower() in FORA_BDGD_SUBCATEGORIAS

def _is_excluded_err_col(col: str) -> bool:
    return str(col).strip().lower() in EXCLUDED_ERROR_COLUMNS

LAT_COLUMN_NAMES = ["CPFL_LATITUDE", "Latitude", "LATITUDE", "Lat", "LAT"]
LON_COLUMN_NAMES = ["CPFL_LONGITUDE", "Longitude", "LONGITUDE", "Long", "LON", "Lng"]
MUN_COLUMN_NAMES = ["MUNICIPIO", "Municipio", "municipio", "MUNICÍPIO", "Município", "CIDADE", "Cidade", "City"]

FONTES_DADOS = {
    "Oracle Database": {
        "descricao": "Banco de dados Oracle corporativo - Responsável pelos dados de consumidores",
        "tipo": "oracle",
        "icone": "fa-database",
        "cor": "#f97316",
        "categorias": ["Erros_Consumidor"],
        "arquivos": ["clientes_piratininga.xlsx", "clientes_santa_cruz.xlsx"],
        "scripts_extracao": ["extracao_clientes_pira.py", "extracao_clientes_santa.py"],
    },
    "GeoSpatial Analysis": {
        "descricao": "Plataforma GeoSpatial Analysis - Responsável pelos dados de rede elétrica",
        "tipo": "gsa",
        "icone": "fa-globe",
        "cor": "#2563eb",
        "categorias": [c for c in ALL_CATEGORIES if c != "Erros_Consumidor"],
        "arquivos": ["IP_BDGD_PIRA.xlsx", "IP_BDGD_SANTA.xlsx", "POSTE_BDGD_PIRA.xlsx", "POSTE_BDGD_SANTA.xlsx",
                      "RAMAL_AEREO_BDGD_PIRA.xlsx", "RAMAL_AEREO_BDGD_SANTA.xlsx",
                      "RAMAL_SUBT_BDGD_PIRA.xlsx", "RAMAL_SUBT_BDGD_SANTA.xlsx",
                      "SECUNDARIO_BDGD_PIRA.xlsx", "SECUNDARIO_BDGD_SANTA.xlsx",
                      "RECLOSER_BDGD_PIRA.xlsx", "RECLOSER_BDGD_SANTA.xlsx",
                      "SECUNDARIO_SUBT_BDGD_PIRA.xlsx", "SECUNDARIO_SUBT_BDGD_SANTA.xlsx",
                      "PRIMARIO_AEREO_BDGD_PIRA.xlsx", "PRIMARIO_AEREO_BDGD_SANTA.xlsx",
                      "POSTO_CHAVE_FACA_BDGD_PIRA.xlsx", "POSTO_CHAVE_FACA_BDGD_SANTA.xlsx",
                      "POSTO_CHAVE_FACA_FILHO_BDGD_PIRA.xlsx", "POSTO_CHAVE_FACA_FILHO_BDGD_SANTA.xlsx",
                      "POSTO_CHAVE_FUSIVEL_BDGD_PIRA.xlsx", "POSTO_CHAVE_FUSIVEL_BDGD_SANTA.xlsx",
                      "POSTO_CHAVE_FUSIVEL_FILHO_BDGD_PIRA.xlsx", "POSTO_CHAVE_FUSIVEL_FILHO_BDGD_SANTA.xlsx",
                      "POSTO_REGULADOR_BDGD_PIRA.xlsx", "POSTO_REGULADOR_BDGD_SANTA.xlsx",
                      "POSTO_REGULADOR_FILHO_BDGD_PIRA.xlsx", "POSTO_REGULADOR_FILHO_BDGD_SANTA.xlsx",
                      "POSTO_TRAFO_AEREO_BDGD_PIRA.xlsx", "POSTO_TRAFO_AEREO_BDGD_SANTA.xlsx",
                      "POSTO_TRAFO_SUBT_BDGD_PIRA.xlsx", "POSTO_TRAFO_SUBT_BDGD_SANTA.xlsx",
                      "POSTO_CHAVE_SUBT_BDGD_PIRA.xlsx", "POSTO_CHAVE_SUBT_BDGD_SANTA.xlsx",
                      "POSTO_CHAVE_SC_PIRA.xlsx", "POSTO_CHAVE_SC_SANTA.xlsx",
                      "POSTO_CAPACITOR_BDGD_PIRA.xlsx", "POSTO_CAPACITOR_BDGD_SANTA.xlsx"],
        "scripts_extracao": [],
    },
}

BOT_SCRIPTS_CONFIG = [
    {"nome": "login_gisd", "descricao": "Acessa o site e abre o GISD da distribuidora (Piratininga ou Santa Cruz)",
     "script": "login_gisd.py", "categoria": "Erros_Ramal", "tipo": "acesso"},
    {"nome": "criar_projeto_gisd", "descricao": "Navega até o ponto com problema e cria um projeto no local",
     "script": "criar_projeto_gisd.py", "categoria": "Erros_Ramal", "tipo": "preparacao"},
    {"nome": "correcao_fases_por_arranjo", "descricao": "Corrige erros de fases por arranjo nos ramais aéreos",
     "script": "correcao_fases_por_arranjo.py", "categoria": "Erros_Ramal",
     "subcategoria": "Erro_Rml_Aéreo_Fases_por_Arranjo", "tipo": "correcao"},
]

def extract_lat_lon_from_wkt(wkt_str):
    if not wkt_str: return None, None
    m = re.search(r'POINT\s*\(\s*([\-\d.]+)\s+([\-\d.]+)\s*\)', str(wkt_str))
    if m:
        lon, lat = float(m.group(1)), float(m.group(2))
        if -90 <= lat <= 90 and -180 <= lon <= 180:
            return lat, lon
    return None, None

def find_column(df_columns, candidates):
    for c in candidates:
        if c in df_columns:
            return c
    return None

# Lock global de escrita: garante que apenas uma rotina de ingestão pesada
# escreva no SQLite por vez (evita "database is locked" entre threads).
DB_WRITE_LOCK = threading.Lock()

# ── DB ──
def _connect_db():
    """Abre conexão SQLite com PRAGMAs adequados para concorrência (WAL +
    busy_timeout 30 s) — evita "database is locked" quando o ingestor em
    background mantém uma transação aberta."""
    os.makedirs(os.path.dirname(DB_PATH), exist_ok=True)
    conn = sqlite3.connect(DB_PATH, timeout=120.0)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA journal_mode=WAL")
    conn.execute("PRAGMA busy_timeout=120000")
    conn.execute("PRAGMA synchronous=NORMAL")
    conn.execute("PRAGMA foreign_keys=ON")
    return conn

def get_db():
    if "db" not in g:
        g.db = _connect_db()
    return g.db

@app.teardown_appcontext
def close_db(exc):
    db = g.pop("db", None)
    if db: db.close()

def init_db():
    db = sqlite3.connect(DB_PATH)
    db.row_factory = sqlite3.Row
    db.execute("PRAGMA journal_mode=WAL")
    db.executescript("""
        CREATE TABLE IF NOT EXISTS users (
            id INTEGER PRIMARY KEY AUTOINCREMENT, username TEXT UNIQUE NOT NULL,
            password_hash TEXT NOT NULL, nome TEXT NOT NULL,
            perfil TEXT DEFAULT 'OPERACIONAL', ativo INTEGER DEFAULT 1,
            criado_em DATETIME DEFAULT CURRENT_TIMESTAMP);
        CREATE TABLE IF NOT EXISTS registros (
            id INTEGER PRIMARY KEY AUTOINCREMENT, categoria TEXT NOT NULL,
            empresa TEXT NOT NULL, arquivo_origem TEXT, identificador TEXT,
            municipio TEXT, dados_json TEXT, hash_registro TEXT,
            data_importacao DATETIME DEFAULT CURRENT_TIMESTAMP, ativo INTEGER DEFAULT 1);
        CREATE TABLE IF NOT EXISTS erros (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            registro_id INTEGER REFERENCES registros(id),
            categoria TEXT NOT NULL, subcategoria TEXT NOT NULL,
            empresa TEXT NOT NULL, municipio TEXT, identificador TEXT,
            atribuido_a INTEGER REFERENCES users(id),
            status TEXT DEFAULT 'PENDENTE',
            situacao TEXT DEFAULT 'NOVO',
            data_criacao DATETIME DEFAULT CURRENT_TIMESTAMP,
            data_atualizacao DATETIME);
        CREATE TABLE IF NOT EXISTS data_imports (
            id INTEGER PRIMARY KEY AUTOINCREMENT, arquivo TEXT NOT NULL,
            file_modified TEXT, data_importacao DATETIME DEFAULT CURRENT_TIMESTAMP,
            registros_total INTEGER DEFAULT 0, erros_total INTEGER DEFAULT 0);
        CREATE TABLE IF NOT EXISTS atividade_usuarios (
            id INTEGER PRIMARY KEY AUTOINCREMENT, user_id INTEGER,
            username TEXT NOT NULL, acao TEXT NOT NULL, detalhe TEXT,
            data_hora DATETIME DEFAULT CURRENT_TIMESTAMP);
        CREATE TABLE IF NOT EXISTS historico_snapshots (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            data_ref DATETIME DEFAULT CURRENT_TIMESTAMP,
            categoria TEXT NOT NULL, total_erros INTEGER DEFAULT 0,
            erros_pendentes INTEGER DEFAULT 0, erros_em_tratamento INTEGER DEFAULT 0,
            erros_resolvidos INTEGER DEFAULT 0);
        CREATE TABLE IF NOT EXISTS bot_scripts (
            id INTEGER PRIMARY KEY AUTOINCREMENT, nome TEXT NOT NULL,
            descricao TEXT, categoria TEXT, subcategoria TEXT,
            script_path TEXT, comando TEXT, ativo INTEGER DEFAULT 1,
            ultima_execucao DATETIME, resultado_ultima TEXT,
            criado_por INTEGER REFERENCES users(id),
            criado_em DATETIME DEFAULT CURRENT_TIMESTAMP);
        CREATE TABLE IF NOT EXISTS validacao_auditoria (
            id INTEGER PRIMARY KEY AUTOINCREMENT, erro_id INTEGER,
            categoria TEXT, subcategoria TEXT, identificador TEXT,
            empresa TEXT, resolvido_por TEXT, data_resolucao DATETIME,
            validado INTEGER DEFAULT 0, data_validacao DATETIME,
            observacao TEXT, fonte TEXT DEFAULT 'GISD',
            data_importacao DATETIME DEFAULT CURRENT_TIMESTAMP);
        CREATE TABLE IF NOT EXISTS identificacao_erros (
            id INTEGER PRIMARY KEY AUTOINCREMENT, categoria TEXT,
            subcategoria TEXT, identificador TEXT, empresa TEXT,
            area_responsavel TEXT, usuario_responsavel TEXT,
            data_ocorrencia DATETIME, origem TEXT, observacao TEXT,
            data_importacao DATETIME DEFAULT CURRENT_TIMESTAMP);
        CREATE INDEX IF NOT EXISTS idx_erros_categoria ON erros(categoria);
        CREATE INDEX IF NOT EXISTS idx_erros_subcategoria ON erros(subcategoria);
        CREATE INDEX IF NOT EXISTS idx_erros_status ON erros(status);
        CREATE INDEX IF NOT EXISTS idx_erros_atribuido ON erros(atribuido_a);
        CREATE INDEX IF NOT EXISTS idx_registros_hash ON registros(hash_registro);
        CREATE TABLE IF NOT EXISTS bot_schedules (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            nome TEXT NOT NULL,
            categoria TEXT,
            subcategoria TEXT,
            horario_execucao TEXT,
            condicao TEXT DEFAULT 'arquivo_atualizado',
            arquivo_monitorado TEXT,
            ativo INTEGER DEFAULT 1,
            criado_em DATETIME DEFAULT CURRENT_TIMESTAMP);
        CREATE TABLE IF NOT EXISTS bot_executions (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            bot_script_id INTEGER,
            schedule_id INTEGER,
            data_inicio DATETIME,
            data_fim DATETIME,
            status TEXT DEFAULT 'EXECUTANDO',
            casos_tratados INTEGER DEFAULT 0,
            categoria TEXT,
            subcategoria TEXT,
            empresa TEXT,
            detalhes TEXT,
            criado_em DATETIME DEFAULT CURRENT_TIMESTAMP);
    """)
    try:
        db.execute("ALTER TABLE erros ADD COLUMN situacao TEXT DEFAULT 'NOVO'")
    except: pass
    try: db.execute("ALTER TABLE erros ADD COLUMN latitude REAL")
    except: pass
    try: db.execute("ALTER TABLE erros ADD COLUMN longitude REAL")
    except: pass
    try: db.execute("ALTER TABLE erros ADD COLUMN resolvido_por_bot INTEGER DEFAULT 0")
    except: pass
    try: db.execute("ALTER TABLE erros ADD COLUMN falsa_correcao INTEGER DEFAULT 0")
    except: pass
    try: db.execute("ALTER TABLE erros ADD COLUMN data_falsa_correcao DATETIME")
    except: pass
    try: db.execute("ALTER TABLE erros ADD COLUMN usuario_falsa_correcao INTEGER REFERENCES users(id)")
    except: pass
    try: db.execute("ALTER TABLE erros ADD COLUMN justificado INTEGER DEFAULT 0")
    except: pass
    try: db.execute("ALTER TABLE erros ADD COLUMN justificativa TEXT")
    except: pass
    try: db.execute("ALTER TABLE erros ADD COLUMN dependencia INTEGER DEFAULT 0")
    except: pass
    try: db.execute("ALTER TABLE erros ADD COLUMN nota TEXT")
    except: pass
    try: db.execute("ALTER TABLE registros ADD COLUMN latitude REAL")
    except: pass
    try: db.execute("ALTER TABLE registros ADD COLUMN longitude REAL")
    except: pass
    db.executescript("""
        CREATE TABLE IF NOT EXISTS casos_consumidor (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            nr_atividade TEXT NOT NULL,
            cd_projeto TEXT,
            potencia_trafo_projeto REAL,
            nm_status TEXT,
            latitude REAL,
            longitude REAL,
            eq_id TEXT,
            eq_cpfl_num_operativo TEXT,
            eq_total_kva REAL,
            eq_latitude REAL,
            eq_longitude REAL,
            dist_metros REAL,
            status TEXT DEFAULT 'PENDENTE',
            responsavel_id INTEGER REFERENCES users(id),
            dados_extras TEXT,
            criado_em DATETIME DEFAULT CURRENT_TIMESTAMP,
            atualizado_em DATETIME DEFAULT CURRENT_TIMESTAMP);
        CREATE TABLE IF NOT EXISTS tratativas_consumidor (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            caso_id INTEGER NOT NULL REFERENCES casos_consumidor(id),
            usuario_id INTEGER NOT NULL REFERENCES users(id),
            opcao_conclusao TEXT NOT NULL,
            observacao TEXT,
            imagem_path TEXT,
            data_conclusao DATETIME DEFAULT CURRENT_TIMESTAMP);
        CREATE INDEX IF NOT EXISTS idx_casos_cons_status ON casos_consumidor(status);
        CREATE INDEX IF NOT EXISTS idx_casos_cons_resp ON casos_consumidor(responsavel_id);
        CREATE INDEX IF NOT EXISTS idx_trat_cons_caso ON tratativas_consumidor(caso_id);
        CREATE INDEX IF NOT EXISTS idx_trat_cons_user ON tratativas_consumidor(usuario_id);
        CREATE TABLE IF NOT EXISTS bdgd_audit_corrections (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            empresa TEXT NOT NULL,
            object_name TEXT,
            object_id TEXT,
            usuario TEXT,
            changed_by TEXT,
            event_description TEXT,
            event_count INTEGER DEFAULT 1,
            primeira_data DATETIME,
            ultima_data DATETIME,
            ano_mes TEXT,
            UNIQUE(empresa, object_id, object_name, usuario));
        CREATE INDEX IF NOT EXISTS idx_bdgd_audit_user ON bdgd_audit_corrections(usuario);
        CREATE INDEX IF NOT EXISTS idx_bdgd_audit_obj ON bdgd_audit_corrections(object_name);
        CREATE INDEX IF NOT EXISTS idx_bdgd_audit_emp ON bdgd_audit_corrections(empresa);
        CREATE INDEX IF NOT EXISTS idx_bdgd_audit_data ON bdgd_audit_corrections(ultima_data);
        CREATE TABLE IF NOT EXISTS bdgd_audit_imports (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            empresa TEXT NOT NULL,
            arquivo TEXT NOT NULL,
            file_modified TEXT,
            data_importacao DATETIME DEFAULT CURRENT_TIMESTAMP,
            registros_total INTEGER DEFAULT 0);
        CREATE TABLE IF NOT EXISTS bdgd_audit_history_raw (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            empresa TEXT NOT NULL,
            timestamp_iso TEXT NOT NULL,
            object_id TEXT NOT NULL,
            object_name TEXT NOT NULL,
            usuario TEXT,
            changed_by TEXT,
            event_description TEXT,
            event_hash TEXT NOT NULL,
            data_insercao DATETIME DEFAULT CURRENT_TIMESTAMP,
            UNIQUE(empresa, event_hash));
        CREATE INDEX IF NOT EXISTS idx_audit_raw_emp ON bdgd_audit_history_raw(empresa);
        CREATE INDEX IF NOT EXISTS idx_audit_raw_ts ON bdgd_audit_history_raw(timestamp_iso);
        CREATE INDEX IF NOT EXISTS idx_audit_raw_user ON bdgd_audit_history_raw(usuario);
        CREATE INDEX IF NOT EXISTS idx_audit_raw_obj ON bdgd_audit_history_raw(object_id, object_name);
    """)
    # Limpa erros legados da subcategoria removida
    try:
        db.execute("DELETE FROM erros WHERE LOWER(subcategoria) IN (?, ?)",
                   ("erro_rml_aéreo_comprimento_maior_40m", "erro_rml_aereo_comprimento_maior_40m"))
    except Exception: pass
    # Migração Filho: reclassificar registros de Filho para sua própria categoria
    _filho_migrations = [
        ("POSTO_CHAVE_FACA_FILHO_BDGD_%", "Erros_Posto_Chave", "Erros_Posto_Chave_Filho"),
        ("POSTO_CHAVE_FUSIVEL_FILHO_BDGD_%", "Erros_Posto_Chave_Fusivel", "Erros_Posto_Chave_Fusivel_Filho"),
    ]
    for pattern, old_cat, new_cat in _filho_migrations:
        try:
            reg_ids = db.execute("SELECT id FROM registros WHERE arquivo_origem LIKE ? AND categoria=?", (pattern, old_cat)).fetchall()
            if reg_ids:
                id_list = [r["id"] for r in reg_ids]
                placeholders = ",".join(["?"]*len(id_list))
                db.execute(f"UPDATE erros SET categoria=? WHERE categoria=? AND registro_id IN ({placeholders})", [new_cat, old_cat] + id_list)
                db.execute(f"UPDATE registros SET categoria=? WHERE id IN ({placeholders})", [new_cat] + id_list)
        except Exception: pass
    # Reverter Regulador_Tensao_Filho de volta para Regulador_Tensao (caso já migrado)
    try:
        db.execute("UPDATE erros SET categoria='Erros_Posto_Regulador_Tensao' WHERE categoria='Erros_Posto_Regulador_Tensao_Filho'")
        db.execute("UPDATE registros SET categoria='Erros_Posto_Regulador_Tensao' WHERE categoria='Erros_Posto_Regulador_Tensao_Filho'")
    except Exception: pass
    # (subcategorias excluídas do Posto Trafo agora vão para Casos Fora da BDGD, não são mais deletadas)
    if not db.execute("SELECT id FROM users WHERE username='admin'").fetchone():
        db.execute("INSERT INTO users (username,password_hash,nome,perfil) VALUES (?,?,?,?)",
                   ("admin", generate_password_hash("admin123"), "Administrador", "ADMINISTRADOR"))
        db.execute("INSERT INTO users (username,password_hash,nome,perfil) VALUES (?,?,?,?)",
                   ("operador1", generate_password_hash("oper123"), "Operador 1", "OPERACIONAL"))
    db.commit(); db.close()

# ── AUTH ──
def auth_required(f):
    """Exige login — redireciona páginas ou retorna 401 em APIs."""
    @wraps(f)
    def dec(*a, **kw):
        if "user_id" not in session:
            if request.path.startswith("/api/"):
                return jsonify({"ok": False, "error": "Login necessário para esta ação."}), 401
            return redirect(url_for("login"))
        return f(*a, **kw)
    return dec

def login_required(f):
    """Acesso livre — não exige login (leitura/consulta)."""
    @wraps(f)
    def dec(*a, **kw):
        return f(*a, **kw)
    return dec

def admin_required(f):
    @wraps(f)
    def dec(*a, **kw):
        if "user_id" not in session: return redirect(url_for("login"))
        if session.get("perfil") != "ADMINISTRADOR":
            flash("Acesso restrito a administradores.", "danger")
            return redirect(url_for("controle"))
        return f(*a, **kw)
    return dec

def log_activity(db, action, detail=None):
    # Logging é não-crítico: se o banco estiver bloqueado por uma ingestão em
    # andamento, tentamos algumas vezes e, em último caso, ignoramos para não
    # derrubar a request com OperationalError: "database is locked".
    sql = "INSERT INTO atividade_usuarios (user_id,username,acao,detalhe,data_hora) VALUES (?,?,?,?,?)"
    params = (session.get("user_id"), session.get("username","sistema"), action, detail, now_br().isoformat())
    for attempt in range(3):
        try:
            db.execute(sql, params)
            db.commit()
            return
        except sqlite3.OperationalError as e:
            msg = str(e).lower()
            if "locked" in msg or "busy" in msg:
                try: db.rollback()
                except Exception: pass
                _time.sleep(0.5 * (attempt + 1))
                continue
            print(f"[LOG_ACTIVITY] Erro: {e}")
            return
        except Exception as e:
            print(f"[LOG_ACTIVITY] Erro: {e}")
            return
    print("[LOG_ACTIVITY] Banco bloqueado; log ignorado para não falhar a request.")

# ── DATA INGESTION ──
def compute_row_hash(d):
    return hashlib.md5(json.dumps(d, sort_keys=True, default=str).encode()).hexdigest()

def apply_business_rules_consumidor(df):
    err_cols = [c for c in df.columns if c.startswith("ERRO")]
    mask = df["ERRO_UC_PONTO_ENTREGA_VAZIO"] == 1 if "ERRO_UC_PONTO_ENTREGA_VAZIO" in df.columns else pd.Series(False, index=df.index)
    for col in ["ERRO_UC_POSTO_TRAFO_INEXISTENTE","ERRO_UC_POSTO_TRAFO_VAZIO"]:
        if col in df.columns: df.loc[mask, col] = 0
    for col in err_cols:
        df[col] = df[col].apply(lambda x: "VERDADEIRO" if x == 1 else "FALSO")
    return df

def apply_business_rules_others(df):
    err_cols = [c for c in df.columns if c.lower().startswith("erro")]
    for col in err_cols:
        if _is_excluded_err_col(col):
            df[col] = "FALSO"
        elif "Instalação_Vazio" in col or "Instalacao_Vazio" in col:
            df[col] = "FALSO"
        else:
            df[col] = df[col].apply(lambda x: "VERDADEIRO" if x in [True, 1, "True", "VERDADEIRO"] else "FALSO")
    return df

def get_file_mod_time(fp):
    try: return datetime.fromtimestamp(os.path.getmtime(fp)).isoformat()
    except: return None

def ingest_file(db, filename, info, force=False, cleared=None):
    fp = os.path.join(ARQUIVOS_DIR, filename)
    if not os.path.exists(fp) or filename.startswith("~$"): return None
    cat, emp = info["categoria"], info["empresa"]
    fmod = get_file_mod_time(fp)
    last = db.execute("SELECT file_modified FROM data_imports WHERE arquivo=? ORDER BY data_importacao DESC LIMIT 1",(filename,)).fetchone()
    if not force and last and last["file_modified"] == fmod: return "unchanged"
    try: df = pd.read_excel(fp)
    except Exception as e: print(f"Error reading {filename}: {e}"); return None
    df = apply_business_rules_consumidor(df) if cat == "Erros_Consumidor" else apply_business_rules_others(df)
    id_col = ID_COLUMN_MAP.get(cat, "Id")
    mun_col = MUNICIPIO_COLUMN_MAP.get(cat)
    if not mun_col:
        mun_col = find_column(df.columns, MUN_COLUMN_NAMES)
    lat_col = find_column(df.columns, LAT_COLUMN_NAMES)
    lon_col = find_column(df.columns, LON_COLUMN_NAMES)
    wkt_col = find_column(df.columns, ["LOCALIZACAO_FORMATADA", "Location", "LOCATION", "WKT"])
    err_cols = [c for c in df.columns if c.lower().startswith("erro") and not _is_excluded_err_col(c)]
    # Quando múltiplos arquivos compartilham (categoria, empresa) — ex.: arquivos
    # "_FILHO" — só limpamos as tabelas na PRIMEIRA ingestão da execução para
    # não apagar dados recém inseridos pelo arquivo irmão.
    group_key = (cat, emp)
    first_in_group = (cleared is None) or (group_key not in cleared)
    prev_states = {}
    if last and first_in_group:
        old_erros = db.execute("SELECT subcategoria,identificador,status,situacao,atribuido_a,data_atualizacao,resolvido_por_bot,justificado,justificativa,dependencia,nota FROM erros WHERE categoria=? AND empresa=?",(cat,emp)).fetchall()
        for oe in old_erros:
            key = (oe["subcategoria"], oe["identificador"])
            prev_states[key] = {"status":oe["status"],"situacao":oe["situacao"],"atribuido_a":oe["atribuido_a"],"data_atualizacao":oe["data_atualizacao"],"resolvido_por_bot":oe["resolvido_por_bot"],"justificado":oe["justificado"] or 0,"justificativa":oe["justificativa"],"dependencia":oe["dependencia"] or 0,"nota":oe["nota"]}
        db.execute("DELETE FROM erros WHERE categoria=? AND empresa=?", (cat, emp))
        db.execute("UPDATE registros SET ativo=0 WHERE categoria=? AND empresa=?", (cat, emp))
        if cleared is not None:
            cleared.add(group_key)
    total_erros = 0
    for _, row in df.iterrows():
        rd = {}
        for col in df.columns:
            v = row[col]
            rd[col] = None if pd.isna(v) else (v if not hasattr(v,'item') else v.item())
        ident = str(rd.get(id_col, ""))
        mun = str(rd.get(mun_col, "")) if mun_col and rd.get(mun_col) else None
        if mun and mun in ("None", "nan", ""): mun = None
        lat_val = float(rd[lat_col]) if lat_col and rd.get(lat_col) and not pd.isna(rd.get(lat_col, float('nan'))) else None
        lon_val = float(rd[lon_col]) if lon_col and rd.get(lon_col) and not pd.isna(rd.get(lon_col, float('nan'))) else None
        if not lat_val and wkt_col and rd.get(wkt_col):
            lat_val, lon_val = extract_lat_lon_from_wkt(rd[wkt_col])
        if lat_val and (lat_val < -90 or lat_val > 90): lat_val = None
        if lon_val and (lon_val < -180 or lon_val > 180): lon_val = None
        rh = compute_row_hash(rd)
        ex = db.execute("SELECT id FROM registros WHERE hash_registro=? AND categoria=? AND empresa=?",(rh,cat,emp)).fetchone()
        if ex:
            rid = ex["id"]
            db.execute("UPDATE registros SET ativo=1, data_importacao=?, latitude=?, longitude=? WHERE id=?",(now_br().isoformat(),lat_val,lon_val,rid))
        else:
            cur = db.execute("INSERT INTO registros (categoria,empresa,arquivo_origem,identificador,municipio,dados_json,hash_registro,latitude,longitude) VALUES (?,?,?,?,?,?,?,?,?)",
                             (cat,emp,filename,ident,mun,json.dumps(rd,default=str),rh,lat_val,lon_val))
            rid = cur.lastrowid
        for ec in err_cols:
            if rd.get(ec) == "VERDADEIRO":
                if not db.execute("SELECT id FROM erros WHERE registro_id=? AND subcategoria=?",(rid,ec)).fetchone():
                    key = (ec, ident)
                    prev = prev_states.get(key)
                    if prev and prev["status"] == "RESOLVIDO":
                        resolved_date = prev.get("data_atualizacao") or ""
                        excel_is_newer = fmod and resolved_date and fmod > resolved_date
                        if excel_is_newer:
                            sit = 'REINCIDENTE'
                            restored_status = "PENDENTE"
                            restored_atrib = None
                            restored_data_at = None
                            restored_bot = 0
                        else:
                            sit = prev.get("situacao") or "NOVO"
                            restored_status = "RESOLVIDO"
                            restored_atrib = prev["atribuido_a"]
                            restored_data_at = prev["data_atualizacao"]
                            restored_bot = prev["resolvido_por_bot"] or 0
                    elif prev:
                        sit = prev.get("situacao") or "NOVO"
                        restored_status = prev["status"]
                        restored_atrib = prev["atribuido_a"]
                        restored_data_at = prev["data_atualizacao"]
                        restored_bot = prev["resolvido_por_bot"] or 0
                    else:
                        sit = 'NOVO'
                        restored_status = "PENDENTE"
                        restored_atrib = None
                        restored_data_at = None
                        restored_bot = 0
                    restored_just = prev.get("justificado",0) if prev else 0
                    restored_justificativa = prev.get("justificativa") if prev else None
                    restored_dep = prev.get("dependencia",0) if prev else 0
                    restored_nota = prev.get("nota") if prev else None
                    db.execute("INSERT INTO erros (registro_id,categoria,subcategoria,empresa,municipio,identificador,situacao,status,atribuido_a,data_atualizacao,resolvido_por_bot,latitude,longitude,justificado,justificativa,dependencia,nota) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
                               (rid,cat,ec,emp,mun,ident,sit,restored_status,restored_atrib,restored_data_at,restored_bot or 0,lat_val,lon_val,restored_just,restored_justificativa,restored_dep,restored_nota))
                    total_erros += 1
    # A reinserção de RESOLVIDO órfão só ocorre na primeira ingestão do grupo
    # (quando carregamos prev_states); arquivos subsequentes do mesmo grupo
    # apenas acrescentam novos erros sem repetir essa lógica.
    for key, ps in prev_states.items():
        if ps["status"] == "RESOLVIDO":
            sub, ident = key
            still_exists = db.execute("SELECT id FROM erros WHERE categoria=? AND subcategoria=? AND empresa=? AND identificador=?",(cat,sub,emp,ident)).fetchone()
            if not still_exists:
                db.execute("INSERT INTO erros (categoria,subcategoria,empresa,identificador,status,situacao,atribuido_a,data_atualizacao,resolvido_por_bot,justificado,justificativa,dependencia,nota) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)",
                           (cat,sub,emp,ident,"RESOLVIDO",ps.get("situacao","NOVO"),ps["atribuido_a"],ps["data_atualizacao"],ps["resolvido_por_bot"] or 0,ps.get("justificado",0),ps.get("justificativa"),ps.get("dependencia",0),ps.get("nota")))
    db.execute("INSERT INTO data_imports (arquivo,file_modified,registros_total,erros_total,data_importacao) VALUES (?,?,?,?,?)",
               (filename,fmod,len(df),total_erros,now_br().isoformat()))
    db.commit()
    return "imported"

def backup_database():
    """Faz backup usando a API oficial do SQLite (online backup), que funciona
    mesmo com o banco em WAL/aberto e não trava com escritas em paralelo."""
    try:
        backup_dir = os.path.join(BASE_DIR, "data", "backups")
        os.makedirs(backup_dir, exist_ok=True)
        ts = now_br().strftime("%Y%m%d_%H%M%S")
        backup_path = os.path.join(backup_dir, f"bdgd_backup_{ts}.db")
        src = sqlite3.connect(DB_PATH, timeout=60.0)
        try:
            dst = sqlite3.connect(backup_path)
            try:
                src.backup(dst)
            finally:
                dst.close()
        finally:
            src.close()
        backups = sorted([f for f in os.listdir(backup_dir) if f.endswith('.db')], reverse=True)
        for old in backups[10:]:
            try: os.remove(os.path.join(backup_dir, old))
            except Exception: pass
        print(f"[BACKUP] Criado: {backup_path}")
        return backup_path
    except Exception as e:
        print(f"[BACKUP] Erro: {e}")
        return None

def ingest_all_data(force=False):
    if force:
        backup_database()
    res = {}
    t_inicio = _time.time()
    print(f"[INGEST] Início (force={force}) em {now_br().isoformat()}")
    with DB_WRITE_LOCK:
        db = _connect_db()
        cleared = set()
        total = len(FILE_CATEGORY_MAP)
        for i, (fn, info) in enumerate(FILE_CATEGORY_MAP.items(), 1):
            t0 = _time.time()
            try:
                res[fn] = ingest_file(db, fn, info, force=force, cleared=cleared)
                db.commit()  # commit por arquivo evita transações longas
                print(f"[INGEST] ({i}/{total}) {fn}: {res[fn]} em {(_time.time()-t0):.1f}s")
            except Exception as e:
                print(f"[INGEST] Erro processando {fn}: {e}")
                try: db.rollback()
                except Exception: pass
                res[fn] = f"error: {e}"
                continue
        try:
            save_historical_snapshot(db); db.commit()
        except Exception as e:
            print(f"[INGEST] Erro snapshot: {e}")
        db.close()
    print(f"[INGEST] Concluído em {(_time.time()-t_inicio):.1f}s")
    return res

def save_historical_snapshot(db):
    now = now_br().isoformat()
    for cat in MAPPED_CATEGORIES:
        r = db.execute("SELECT COUNT(*) as t, SUM(CASE WHEN status='PENDENTE' THEN 1 ELSE 0 END) as p, SUM(CASE WHEN status='EM_TRATAMENTO' THEN 1 ELSE 0 END) as e, SUM(CASE WHEN status='RESOLVIDO' THEN 1 ELSE 0 END) as r FROM erros WHERE categoria=?",(cat,)).fetchone()
        db.execute("INSERT INTO historico_snapshots (data_ref,categoria,total_erros,erros_pendentes,erros_em_tratamento,erros_resolvidos) VALUES (?,?,?,?,?,?)",
                   (now,cat,r["t"],r["p"],r["e"],r["r"]))

def get_last_update_time():
    try:
        db = _connect_db()
        r = db.execute("SELECT MAX(data_importacao) as lu FROM data_imports").fetchone(); db.close()
        if r and r["lu"]: return datetime.fromisoformat(r["lu"]).strftime("%d/%m/%Y %H:%M")
    except: pass
    return "Nunca"

def check_for_file_changes():
    try:
        db = _connect_db(); changed = []
        for fn in FILE_CATEGORY_MAP:
            fp = os.path.join(ARQUIVOS_DIR, fn)
            if not os.path.exists(fp): continue
            fmod = get_file_mod_time(fp)
            last = db.execute("SELECT file_modified FROM data_imports WHERE arquivo=? ORDER BY data_importacao DESC LIMIT 1",(fn,)).fetchone()
            if not last or last["file_modified"] != fmod: changed.append(fn)
        db.close(); return changed
    except: return []

def gerar_historico_gsa():
    """Gera arquivo XLSX com coluna ID contendo todos os identificadores de erros para busca no GSA."""
    try:
        hist_dir = os.path.join(ARQUIVOS_DIR, "dados_historico")
        os.makedirs(hist_dir, exist_ok=True)
        db = _connect_db()
        rows = db.execute("SELECT identificador FROM erros WHERE identificador IS NOT NULL AND identificador!=''").fetchall()
        db.close()
        ids = [r["identificador"] for r in rows]
        if not ids:
            print(f"[HISTORICO] Nenhum ID encontrado para exportar.")
            return None
        df = pd.DataFrame({"ID": ids})
        data_str = now_br().strftime("%Y-%m-%d")
        filename = f"buscar_historico_gsa_{data_str}.xlsx"
        filepath = os.path.join(hist_dir, filename)
        df.to_excel(filepath, index=False)
        print(f"[HISTORICO] Arquivo gerado: {filename} ({len(ids)} IDs)")
        return filepath
    except Exception as e:
        print(f"[HISTORICO] Erro ao gerar arquivo: {e}")
        return None

HISTORICO_HORARIO = "06:00"

def snapshot_timer_loop():
    last_hist_date = None
    while True:
        _time.sleep(600)
        try:
            changed = check_for_file_changes()
            if changed:
                print(f"[INGEST] Detectadas alterações em {len(changed)} arquivo(s): {changed}")
                res = ingest_all_data(force=False)
                imported = sum(1 for v in res.values() if v == 'imported')
                print(f"[INGEST] Re-ingestão automática: {imported} importados.")
        except Exception as e: print(f"[INGEST] Erro na re-ingestão automática: {e}")
        try:
            db = _connect_db()
            save_historical_snapshot(db); db.commit(); db.close()
            print(f"[SNAPSHOT] {now_br().strftime('%H:%M:%S')}")
        except Exception as e: print(f"[SNAPSHOT] Erro: {e}")
        try:
            agora = now_br()
            hoje = agora.strftime("%Y-%m-%d")
            hora_atual = agora.strftime("%H:%M")
            if hora_atual >= HISTORICO_HORARIO and last_hist_date != hoje:
                gerar_historico_gsa()
                last_hist_date = hoje
        except Exception as e: print(f"[HISTORICO] Erro no timer: {e}")

# ── INGESTÃO DO HISTÓRICO BDGD (AUDIT_HISTORY) ──
HISTORICO_BDGD_DIR = os.path.join(os.path.dirname(BASE_DIR), "BDGD", "HISTORICO")
# Permite override pela variável BDGD_HISTORICO_DIR ou caminho absoluto na pasta BDGD
_HIST_BDGD_EXTERNAL = os.environ.get("BDGD_HISTORICO_DIR", "")
if _HIST_BDGD_EXTERNAL and os.path.isdir(_HIST_BDGD_EXTERNAL):
    HISTORICO_BDGD_DIR = _HIST_BDGD_EXTERNAL

AUDIT_HISTORY_FILES = {
    "PIRATININGA": os.path.join(HISTORICO_BDGD_DIR, "PIRATININGA", "HISTORICO_BDGD.csv"),
    "SANTA CRUZ":  os.path.join(HISTORICO_BDGD_DIR, "SANTA CRUZ",  "HISTORICO_BDGD.csv"),
}
BDGD_DATE_CUTOFF = datetime(2026, 1, 1)

# Mapeamento Object Name (GIS) → Categoria amigável
OBJECT_NAME_CATEGORIA = {
    "demand_point": "consumidor",
    "ed_pole": "poste",
    "ed_oh_primary_conductor": "vao_primario",
    "ed_oh_secondary_conductor": "vao_secundario",
    "ed_ug_secondary_conductor": "vao_secundario_subt",
    "ed_service_point": "ramal",
    "ed_ug_service_point": "ramal_subterraneo",
    "ed_transformer_bank": "posto_trafo",
    "ed_ug_transformer_bank": "posto_trafo_subt",
    "ed_switch_bank": "posto_chave",
    "ed_ug_switch_bank": "posto_chave_subterranea",
    "ed_recloser_bank": "posto_religador",
    "ed_fuse_bank": "posto_chave_fusivel",
    "ed_street_light": "iluminacao_publica",
    "ed_capacitor_bank": "posto_capacitor",
    "ed_regulator_bank": "regulador_tensao",
}

# Peso médio (nota lean) por categoria — média das subcategorias
CATEGORIA_PESO = {
    "consumidor": 1.4,
    "iluminacao_publica": 0.01,
    "poste": 1.5,
    "posto_chave": 1.0,
    "posto_chave_fusivel": 1.5,
    "posto_chave_subterranea": 1.0,
    "posto_religador": 2.0,
    "posto_trafo": 2.0,
    "posto_trafo_subt": 2.5,
    "ramal": 0.01,
    "ramal_subterraneo": 1.0,
    "vao_primario": 1.5,
    "vao_secundario": 1.67,
    "vao_secundario_subt": 1.5,
    "posto_capacitor": 1.0,
    "regulador_tensao": 1.0,
}

# Mapeia object_name (da tabela bdgd_audit_corrections) → chave do CATEGORIA_PESO
OBJECT_TO_PESO_KEY = {
    "ed_demand_point": "consumidor",
    "ed_light": "iluminacao_publica",
    "poste": "poste",
    "ed_switch": "posto_chave",
    "ed_fuse": "posto_chave_fusivel",
    "ed_recloser": "posto_religador",
    "ed_recloser_unit": "posto_religador",
    "ed_oh_transformer": "posto_trafo",
    "ed_oh_transformer_unit": "posto_trafo",
    "ed_capacitor": "posto_capacitor",
    "ed_capacitor_unit": "posto_capacitor",
    "ed_regulator": "regulador_tensao",
    "ed_regulator_unit": "regulador_tensao",
    "vao_primario": "vao_primario",
    "vao_secundario": "vao_secundario",
}

def get_peso_for_object(object_name):
    """Retorna o peso correto para um object_name da tabela de audit."""
    key = OBJECT_TO_PESO_KEY.get(object_name, object_name)
    return CATEGORIA_PESO.get(key, 1.0)

BOT_USER_ID = os.environ.get("BDGD_BOT_USER_ID", "BOT_DEMO")
BOT_USER_NAME = "BOT_ATL"

# ── Mapa Usuário → Departamento (USUARIOS_ATUALIZADOS_sAP.xlsx) ──
USUARIOS_XLSX = os.path.join(BASE_DIR, "USUARIOS_ATUALIZADOS_sAP.xlsx")
_dept_cache = {"mtime": None, "map": {}}

def get_dept_map():
    """Lê o xlsx de usuários e retorna dict {usuario: departamento}, com cache por mtime."""
    try:
        if not os.path.exists(USUARIOS_XLSX):
            return {}
        m = os.path.getmtime(USUARIOS_XLSX)
        if _dept_cache["mtime"] == m and _dept_cache["map"]:
            return _dept_cache["map"]
        df = pd.read_excel(USUARIOS_XLSX)
        df.columns = [str(c).strip() for c in df.columns]
        col_user = next((c for c in df.columns if c.lower().startswith("usu")), None)
        col_dep  = next((c for c in df.columns if c.lower().startswith("depart")), None)
        if not col_user or not col_dep:
            return {}
        d = {}
        for _, r in df.iterrows():
            u = str(r[col_user]).strip()
            dep = str(r[col_dep]).strip()
            if u and u.lower() != "nan":
                d[u] = dep if dep and dep.lower() != "nan" else ""
        _dept_cache["mtime"] = m
        _dept_cache["map"] = d
        return d
    except Exception as e:
        print(f"[DEPT] erro carregando {USUARIOS_XLSX}: {e}")
        return {}

def get_user_dept(usuario):
    """Retorna departamento do usuário; o robô usa BOT_USER_ID."""
    if not usuario:
        return ""
    dm = get_dept_map()
    if usuario == BOT_USER_NAME:
        return dm.get(BOT_USER_ID, "")
    return dm.get(str(usuario).strip(), "")

def is_gis_user(usuario):
    """Usuários com prefixo 'gis_' devem ser expurgados."""
    return bool(usuario) and str(usuario).strip().lower().startswith("gis_")

def _parse_audit_timestamp(ts):
    """Parse formato '20/08/2025 5:13:23 PM' -> datetime."""
    if not isinstance(ts, str):
        return None
    ts = ts.strip()
    for fmt in ("%d/%m/%Y %I:%M:%S %p", "%d/%m/%Y %H:%M:%S", "%d/%m/%Y %I:%M %p"):
        try:
            return datetime.strptime(ts, fmt)
        except Exception:
            continue
    return None

def ingest_audit_history(empresa, filepath, db, force=False):
    """Lê CSV histórico BDGD (em chunks), filtra a partir de 01/01/2026
    e agrega por (empresa, object_id, object_name, usuario).
    Aplica regras: GIS para outro usuário, robô para BOT_ATL e ponto para consumidor."""
    if not os.path.exists(filepath):
        return {"empresa": empresa, "status": "missing", "rows": 0}
    fmod = get_file_mod_time(filepath)
    if not force:
        last = db.execute(
            "SELECT file_modified FROM bdgd_audit_imports WHERE empresa=? AND arquivo=? ORDER BY data_importacao DESC LIMIT 1",
            (empresa, os.path.basename(filepath))
        ).fetchone()
        if last and last["file_modified"] == fmod:
            return {"empresa": empresa, "status": "unchanged", "rows": 0}

    # ── 1) Acumula linhas brutas em ``bdgd_audit_history_raw`` (UNIQUE por hash). ──
    total_in = 0
    novos_raw = 0
    _re_alim = re.compile(r"^Alimentador alterado de\s+\S+\s+para\s+\S+\s*$", flags=re.IGNORECASE)
    _csv_kwargs = dict(dtype=str, chunksize=200_000, encoding="utf-8",
                       encoding_errors="replace", on_bad_lines="skip")
    chunks = None
    for _engine in ("c", "python"):
        try:
            chunks = pd.read_csv(filepath, engine=_engine, **_csv_kwargs)
            print(f"[AUDIT] {empresa}: lendo com engine={_engine}")
            break
        except Exception as e:
            print(f"[AUDIT] {empresa}: engine={_engine} falhou ({e}), tentando próximo...")
            chunks = None
    if chunks is None:
        return {"empresa": empresa, "status": "error", "rows": 0, "error": "Nenhum engine conseguiu abrir o arquivo"}

    try:
        chunk_iter = iter(chunks)
    except Exception as e:
        return {"empresa": empresa, "status": "error", "rows": 0, "error": str(e)}

    while True:
        try:
            chunk = next(chunk_iter)
        except StopIteration:
            break
        except Exception as e:
            print(f"[AUDIT] Aviso: chunk ignorado em {empresa}: {e}")
            break

        chunk = chunk.fillna("")
        chunk["_dt"] = pd.to_datetime(chunk["Timestamp"], format="%d/%m/%Y %I:%M:%S %p", errors="coerce")
        mask_na = chunk["_dt"].isna()
        if mask_na.any():
            chunk.loc[mask_na, "_dt"] = pd.to_datetime(
                chunk.loc[mask_na, "Timestamp"], format="%d/%m/%Y %H:%M:%S", errors="coerce"
            )
        chunk = chunk[chunk["_dt"].notna() & (chunk["_dt"] >= BDGD_DATE_CUTOFF)]
        if "Changed By" in chunk.columns:
            chunk = chunk[chunk["Changed By"].astype(str).str.contains("BDGD", case=False, na=False)]
        if chunk.empty:
            continue

        # Buffer de linhas a inserir no RAW
        buf = []
        for _, row in chunk.iterrows():
            obj_id = (row.get("Object Id") or "").strip()
            obj_name_raw = (row.get("Object Name") or "").strip()
            user_raw = (row.get("User") or "").strip()
            chg_by = (row.get("Changed By") or "").strip()
            ev_desc = (row.get("Event Description") or "").strip()
            if not obj_id or not obj_name_raw:
                continue
            ev_clean = ev_desc.rstrip(";").strip()
            if _re_alim.match(ev_clean):
                continue
            dt = row["_dt"]
            ts_iso = dt.isoformat() if hasattr(dt, "isoformat") else str(dt)
            total_in += 1
            event_hash = hashlib.md5(
                f"{empresa}|{ts_iso}|{obj_id}|{obj_name_raw}|{user_raw}|{chg_by}|{ev_desc}".encode("utf-8")
            ).hexdigest()
            buf.append((empresa, ts_iso, obj_id, obj_name_raw, user_raw, chg_by, ev_desc, event_hash))

        if buf:
            cur = db.executemany(
                """INSERT OR IGNORE INTO bdgd_audit_history_raw
                   (empresa, timestamp_iso, object_id, object_name, usuario, changed_by, event_description, event_hash)
                   VALUES (?,?,?,?,?,?,?,?)""",
                buf,
            )
            # ``rowcount`` em executemany no sqlite3 reporta total de tentativas; usamos changes() para precisão.
            novos_raw += db.execute("SELECT changes()").fetchone()[0]
    db.commit()

    # ── 2) Reagrega tudo para ``bdgd_audit_corrections`` a partir do RAW (histórico completo). ──
    aggregates = {}  # key=(obj_id, obj_name, chg_by, user) -> dict
    rows_raw = db.execute(
        """SELECT timestamp_iso, object_id, object_name, usuario, changed_by, event_description
           FROM bdgd_audit_history_raw WHERE empresa=?""",
        (empresa,)
    ).fetchall()
    for r in rows_raw:
        obj_id = r["object_id"]
        obj_name_raw = r["object_name"]
        obj_name = OBJECT_NAME_CATEGORIA.get(obj_name_raw, obj_name_raw)
        user_raw = (r["usuario"] or "").strip()
        user = BOT_USER_NAME if user_raw == BOT_USER_ID else user_raw
        chg_by = r["changed_by"] or ""
        ev_desc = r["event_description"] or ""
        try:
            dt = datetime.fromisoformat(r["timestamp_iso"])
        except Exception:
            continue
        key = (obj_id, obj_name, chg_by, user)
        agg = aggregates.get(key)
        if agg is None:
            aggregates[key] = {
                "object_id": obj_id, "object_name": obj_name, "usuario": user,
                "changed_by": chg_by, "events": [ev_desc] if ev_desc else [],
                "primeira_data": dt, "ultima_data": dt, "count": 1,
            }
        else:
            if ev_desc:
                agg["events"].append(ev_desc)
            if dt < agg["primeira_data"]:
                agg["primeira_data"] = dt
            if dt > agg["ultima_data"]:
                agg["ultima_data"] = dt
            agg["count"] += 1

    # ── Pós-processamento: reatribuição de usuários gis (escopo: mesmo projeto + mesmo objeto) ──
    from collections import defaultdict
    obj_users = defaultdict(list)
    for key in list(aggregates.keys()):
        obj_id, obj_name, chg_by, user = key
        obj_users[(obj_id, obj_name, chg_by)].append((user, key))

    def _is_gis(u):
        return "gis" in (u or "").lower()

    for (obj_id, obj_name, chg_by), user_keys in obj_users.items():
        if len(user_keys) < 2:
            continue
        gis_keys = [(u, k) for u, k in user_keys if _is_gis(u)]
        non_gis = [(u, k) for u, k in user_keys if not _is_gis(u)]
        if not gis_keys or not non_gis:
            continue
        target_user, target_key = non_gis[0]
        target_agg = aggregates[target_key]
        for gis_user, gis_key in gis_keys:
            gis_agg = aggregates.pop(gis_key)
            target_agg["events"].extend(gis_agg["events"])
            target_agg["count"] += gis_agg["count"]
            if gis_agg["primeira_data"] < target_agg["primeira_data"]:
                target_agg["primeira_data"] = gis_agg["primeira_data"]
            if gis_agg["ultima_data"] > target_agg["ultima_data"]:
                target_agg["ultima_data"] = gis_agg["ultima_data"]

    # Limpa dados anteriores desta empresa e regrava (sempre regravado a partir do RAW completo)
    db.execute("DELETE FROM bdgd_audit_corrections WHERE empresa=?", (empresa,))
    for (obj_id, obj_name, chg_by, user), agg in aggregates.items():
        events_unique = []
        seen = set()
        for e in agg["events"]:
            e_norm = e.strip().rstrip(";").strip()
            if e_norm and e_norm not in seen:
                seen.add(e_norm)
                events_unique.append(e_norm)
        ev_join = ", ".join(events_unique)
        ano_mes = agg["ultima_data"].strftime("%Y-%m")
        db.execute(
            """INSERT OR REPLACE INTO bdgd_audit_corrections
            (empresa, object_name, object_id, usuario, changed_by, event_description,
             event_count, primeira_data, ultima_data, ano_mes)
            VALUES (?,?,?,?,?,?,?,?,?,?)""",
            (empresa, obj_name, obj_id, user, agg["changed_by"], ev_join,
             agg["count"], agg["primeira_data"].isoformat(),
             agg["ultima_data"].isoformat(), ano_mes)
        )
    db.execute(
        "INSERT INTO bdgd_audit_imports (empresa, arquivo, file_modified, registros_total) VALUES (?,?,?,?)",
        (empresa, os.path.basename(filepath), fmod, len(aggregates))
    )
    db.commit()
    print(f"[AUDIT] {empresa}: {novos_raw} eventos novos no histórico RAW, {len(aggregates)} agregações geradas (de {len(rows_raw)} eventos RAW).")
    return {"empresa": empresa, "status": "imported", "rows": len(aggregates),
            "raw_total": len(rows_raw), "raw_novos": novos_raw, "csv_lidos": total_in}

def ingest_all_audit_history(force=False):
    out = []
    with DB_WRITE_LOCK:
        db = _connect_db()
        for empresa, fp in AUDIT_HISTORY_FILES.items():
            out.append(ingest_audit_history(empresa, fp, db, force=force))
        db.close()
    return out

def _ingest_audit_background():
    """Executa ingestão pesada do Audit_History em thread separada (não bloqueia startup)."""
    try:
        print("[AUDIT] Iniciando ingestão em background do histórico BDGD...")
        res = ingest_all_audit_history(force=False)
        print(f"[AUDIT] Concluído: {res}")
    except Exception as e:
        print(f"[AUDIT] Erro: {e}")

# ── AUTH ROUTES ──
@app.route("/login", methods=["GET","POST"])
def login():
    if "user_id" in session:
        return redirect(url_for("controle"))
    if request.method == "POST":
        un = request.form.get("username","").strip()
        pw = request.form.get("password","")
        db = get_db()
        u = db.execute("SELECT * FROM users WHERE username=? AND ativo=1",(un,)).fetchone()
        if u and check_password_hash(u["password_hash"], pw):
            session["user_id"]=u["id"]; session["username"]=u["username"]
            session["nome"]=u["nome"]; session["perfil"]=u["perfil"]
            log_activity(db,"LOGIN",f"Usuário {un} fez login")
            return redirect(url_for("controle"))
        flash("Usuário ou senha inválidos.","danger")
    return render_template("login.html")

@app.route("/logout")
def logout():
    if "user_id" in session:
        db = get_db(); log_activity(db,"LOGOUT",f"Usuário {session.get('username')} fez logout")
    session.clear(); return redirect(url_for("controle"))

# ── PAGE ROUTES ──
@app.route("/")
@login_required
def index(): return redirect(url_for("controle"))

@app.route("/controle")
@login_required
def controle():
    db=get_db(); log_activity(db,"ACESSO","Acessou aba Controle")
    return render_template("controle.html", active_tab="controle")

@app.route("/casos")
@auth_required
def casos():
    db=get_db(); log_activity(db,"ACESSO","Acessou aba Casos")
    return render_template("casos.html", active_tab="casos")

@app.route("/meus-casos")
@auth_required
def meus_casos():
    db=get_db(); log_activity(db,"ACESSO","Acessou aba Meus Casos")
    return render_template("meus_casos.html", active_tab="meus_casos")

@app.route("/evolucao")
@login_required
def evolucao():
    db=get_db(); log_activity(db,"ACESSO","Acessou aba Evolução Histórica")
    return render_template("evolucao.html", active_tab="evolucao")

@app.route("/bot")
@auth_required
def bot():
    db=get_db(); log_activity(db,"ACESSO","Acessou aba BOT de Correção de Erros")
    return render_template("bot.html", active_tab="bot")

@app.route("/fontes-dados")
@auth_required
def fontes_dados():
    db=get_db(); log_activity(db,"ACESSO","Acessou aba Fontes de Dados")
    return render_template("fontes_dados.html", active_tab="fontes_dados")

@app.route("/usuarios")
@admin_required
def usuarios():
    db=get_db(); log_activity(db,"ACESSO","Acessou aba Controle de Usuários")
    return render_template("usuarios.html", active_tab="usuarios")

@app.route("/historico-validacao")
@auth_required
def historico_validacao():
    db=get_db(); log_activity(db,"ACESSO","Acessou aba Histórico e Validação")
    return render_template("historico_validacao.html", active_tab="historico_validacao")

@app.route("/identificacao-erros")
@auth_required
def identificacao_erros():
    db=get_db(); log_activity(db,"ACESSO","Acessou aba Identificação de Erros")
    return render_template("identificacao_erros.html", active_tab="identificacao_erros")

@app.route("/produtividade")
@login_required
def produtividade():
    db=get_db(); log_activity(db,"ACESSO","Acessou aba Produtividade BDGD")
    return render_template("produtividade.html", active_tab="produtividade")

@app.route("/casos-fora-bdgd")
@auth_required
def casos_fora_bdgd():
    db=get_db(); log_activity(db,"ACESSO","Acessou aba Casos Fora da BDGD")
    return render_template("casos_fora_bdgd.html", active_tab="casos_fora_bdgd")

@app.route("/em-desenvolvimento")
@login_required
def em_desenvolvimento():
    db=get_db(); log_activity(db,"ACESSO","Acessou aba Em Desenvolvimento")
    return render_template("em_desenvolvimento.html", active_tab="em_desenvolvimento")

@app.route("/api/evolucao-erros-data")
@login_required
def api_evolucao_erros_data():
    db = get_db()
    # Agrupa extrações por data (dia) e soma erros novos
    rows = db.execute("""
        SELECT DATE(data_importacao) as data_extracao,
               SUM(erros_total) as total_erros,
               COUNT(*) as num_arquivos,
               GROUP_CONCAT(DISTINCT arquivo) as arquivos
        FROM data_imports
        GROUP BY DATE(data_importacao)
        ORDER BY DATE(data_importacao) ASC
    """).fetchall()
    result = [dict(r) for r in rows]
    # Também retorna erros por categoria ao longo do tempo
    cat_rows = db.execute("""
        SELECT DATE(e.data_criacao) as data_extracao,
               e.categoria,
               COUNT(*) as total
        FROM erros e
        WHERE e.categoria IN ({})
        GROUP BY DATE(e.data_criacao), e.categoria
        ORDER BY DATE(e.data_criacao) ASC
    """.format(",".join(["?"]*len(ALL_CATEGORIES))), list(ALL_CATEGORIES)).fetchall()
    cat_result = [dict(r) for r in cat_rows]
    return jsonify({"extracoes": result, "erros_por_categoria": cat_result})

# ── API ROUTES ──
@app.route("/api/empresa-cores")
@login_required
def api_empresa_cores(): return jsonify(EMPRESA_CORES)

@app.route("/api/dashboard-data")
@login_required
def api_dashboard_data():
    db = get_db()
    empresa_filter = request.args.get("empresa", "")
    emp_clause = ""
    emp_params = []
    if empresa_filter:
        emp_clause = " AND empresa=?"
        emp_params = [empresa_filter]
    # Clause to exclude 'fora BDGD' subcategories from main dashboard counts
    fora_ph = ",".join(["?"]*len(FORA_BDGD_SUBCATEGORIAS))
    fora_excl = f" AND LOWER(subcategoria) NOT IN ({fora_ph})" if FORA_BDGD_SUBCATEGORIAS else ""
    fora_params = list(FORA_BDGD_SUBCATEGORIAS) if FORA_BDGD_SUBCATEGORIAS else []
    categorias = []
    for cat in ALL_CATEGORIES:
        mapped = cat in MAPPED_CATEGORIES
        t=p=e=r=a=0
        j=0
        if mapped:
            row = db.execute("SELECT COUNT(*) as t, SUM(CASE WHEN status='PENDENTE' AND (justificado IS NULL OR justificado=0) THEN 1 ELSE 0 END) as p, SUM(CASE WHEN status='EM_TRATAMENTO' AND (justificado IS NULL OR justificado=0) THEN 1 ELSE 0 END) as e, SUM(CASE WHEN status='RESOLVIDO' THEN 1 ELSE 0 END) as r, SUM(CASE WHEN status!='RESOLVIDO' AND (justificado IS NULL OR justificado=0) THEN 1 ELSE 0 END) as a, SUM(CASE WHEN justificado=1 THEN 1 ELSE 0 END) as j FROM erros WHERE categoria=?" + fora_excl + emp_clause,(cat, *fora_params, *emp_params)).fetchone()
            t=row["t"] or 0; p=row["p"] or 0; e=row["e"] or 0; r=row["r"] or 0; a=row["a"] or 0; j=row["j"] or 0
        categorias.append({"categoria":cat,"mapeada":mapped,"total":t,"pendentes":p,"em_tratamento":e,"resolvidos":r,"ativos":a,"justificados":j})
    categorias_por_empresa = []
    if not empresa_filter:
        for cat in ALL_CATEGORIES:
            if cat in MAPPED_CATEGORIES:
                row_pira = db.execute("SELECT SUM(CASE WHEN status!='RESOLVIDO' AND (justificado IS NULL OR justificado=0) THEN 1 ELSE 0 END) as ativos FROM erros WHERE categoria=? AND empresa='PIRATININGA'" + fora_excl,(cat, *fora_params)).fetchone()
                row_santa = db.execute("SELECT SUM(CASE WHEN status!='RESOLVIDO' AND (justificado IS NULL OR justificado=0) THEN 1 ELSE 0 END) as ativos FROM erros WHERE categoria=? AND empresa='SANTA CRUZ'" + fora_excl,(cat, *fora_params)).fetchone()
                categorias_por_empresa.append({"categoria":cat,"piratininga":(row_pira["ativos"] or 0),"santa_cruz":(row_santa["ativos"] or 0)})
    all_cat_in = ",".join(["?"]*len(ALL_CATEGORIES))
    empresas = db.execute("SELECT empresa, COUNT(DISTINCT identificador) as total FROM erros WHERE status!='RESOLVIDO' AND categoria IN ({})" .format(all_cat_in) + fora_excl + emp_clause, list(ALL_CATEGORIES) + fora_params + emp_params).fetchall()
    municipios = db.execute("SELECT municipio, COUNT(DISTINCT identificador) as total FROM erros WHERE municipio IS NOT NULL AND municipio!='' AND municipio!='None' AND municipio!='nan' AND categoria IN ({})" .format(all_cat_in) + fora_excl + emp_clause, list(ALL_CATEGORIES) + fora_params + emp_params).fetchall()
    bot_q_clause = " AND empresa=?" if empresa_filter else ""
    bot_resolvidos_erros = db.execute("SELECT COUNT(*) as total FROM erros WHERE resolvido_por_bot=1" + bot_q_clause, emp_params).fetchone()["total"] or 0
    bot_resolvidos_audit = db.execute("SELECT COUNT(*) as total FROM bdgd_audit_corrections WHERE usuario=?", (BOT_USER_NAME,)).fetchone()["total"] or 0
    bot_resolvidos_total = bot_resolvidos_erros + bot_resolvidos_audit
    # Corrigidos pelos usuários (resolvidos não-bot)
    user_resolvidos_erros = db.execute("SELECT COUNT(*) as total FROM erros WHERE status='RESOLVIDO' AND (resolvido_por_bot IS NULL OR resolvido_por_bot=0)" + bot_q_clause, emp_params).fetchone()["total"] or 0
    user_resolvidos_audit = db.execute("SELECT COUNT(*) as total FROM bdgd_audit_corrections WHERE usuario!=?", (BOT_USER_NAME,)).fetchone()["total"] or 0
    user_resolvidos_total = user_resolvidos_erros + user_resolvidos_audit
    atividades = db.execute("SELECT username,acao,detalhe,data_hora FROM atividade_usuarios ORDER BY data_hora DESC LIMIT 20").fetchall()
    usuarios_tratando = db.execute("SELECT u.nome,u.username,COUNT(e.id) as casos, GROUP_CONCAT(DISTINCT e.categoria) as categorias FROM users u JOIN erros e ON e.atribuido_a=u.id WHERE e.status='EM_TRATAMENTO'" + emp_clause + " GROUP BY u.id ORDER BY casos DESC", emp_params).fetchall()
    kpi = db.execute("SELECT SUM(CASE WHEN status!='RESOLVIDO' THEN 1 ELSE 0 END) as total, SUM(CASE WHEN status='PENDENTE' AND (justificado IS NULL OR justificado=0) THEN 1 ELSE 0 END) as pendentes, SUM(CASE WHEN status='EM_TRATAMENTO' AND (justificado IS NULL OR justificado=0) THEN 1 ELSE 0 END) as em_tratamento, SUM(CASE WHEN status='RESOLVIDO' THEN 1 ELSE 0 END) as resolvidos, COALESCE(SUM(CASE WHEN justificado=1 THEN 1 ELSE 0 END),0) as justificados FROM erros WHERE categoria IN ({})" .format(all_cat_in) + fora_excl + emp_clause, list(ALL_CATEGORIES) + fora_params + emp_params).fetchone()
    sit = db.execute("SELECT COALESCE(SUM(CASE WHEN situacao='NOVO' THEN 1 ELSE 0 END),0) as novos, COALESCE(SUM(CASE WHEN situacao='REINCIDENTE' THEN 1 ELSE 0 END),0) as reincidentes, COALESCE(SUM(CASE WHEN falsa_correcao=1 THEN 1 ELSE 0 END),0) as falsas_correcoes FROM erros WHERE categoria IN ({})" .format(all_cat_in) + fora_excl + emp_clause, list(ALL_CATEGORIES) + fora_params + emp_params).fetchone()
    # Montante de erros únicos: mês atual vs mês anterior
    agora = now_br()
    mes_atual_ini = agora.replace(day=1, hour=0, minute=0, second=0, microsecond=0).isoformat()
    if agora.month == 1:
        mes_anterior_ini = agora.replace(year=agora.year-1, month=12, day=1, hour=0, minute=0, second=0, microsecond=0).isoformat()
    else:
        mes_anterior_ini = agora.replace(month=agora.month-1, day=1, hour=0, minute=0, second=0, microsecond=0).isoformat()
    erros_mes_atual = db.execute("SELECT COUNT(DISTINCT identificador) as total FROM erros WHERE data_criacao >= ? AND categoria IN ({})" .format(all_cat_in) + fora_excl + emp_clause, [mes_atual_ini] + list(ALL_CATEGORIES) + fora_params + emp_params).fetchone()["total"] or 0
    erros_mes_anterior = db.execute("SELECT COUNT(DISTINCT identificador) as total FROM erros WHERE data_criacao >= ? AND data_criacao < ? AND categoria IN ({})" .format(all_cat_in) + fora_excl + emp_clause, [mes_anterior_ini, mes_atual_ini] + list(ALL_CATEGORIES) + fora_params + emp_params).fetchone()["total"] or 0
    return jsonify({"categorias":categorias,"categorias_por_empresa":categorias_por_empresa,
        "empresas":[dict(x) for x in empresas],"municipios":[dict(x) for x in municipios],
        "atividades":[dict(x) for x in atividades],"usuarios_tratando":[dict(x) for x in usuarios_tratando],
        "kpi":dict(kpi),"situacao":dict(sit),"last_update":get_last_update_time(),"files_changed":check_for_file_changes(),
        "all_categories":ALL_CATEGORIES,"mapped_categories":MAPPED_CATEGORIES,"empresa_cores":EMPRESA_CORES,
        "bot_resolvidos":bot_resolvidos_total,"user_resolvidos":user_resolvidos_total,
        "erros_mes_atual":erros_mes_atual,"erros_mes_anterior":erros_mes_anterior})

@app.route("/api/subcategorias/<categoria>")
@login_required
def api_subcategorias(categoria):
    db = get_db()
    empresa_filter = request.args.get("empresa", "")
    emp_clause = ""
    emp_params = []
    if empresa_filter:
        emp_clause = " AND empresa=?"
        emp_params = [empresa_filter]
    fora_ph = ",".join(["?"]*len(FORA_BDGD_SUBCATEGORIAS))
    fora_excl = f" AND LOWER(subcategoria) NOT IN ({fora_ph})" if FORA_BDGD_SUBCATEGORIAS else ""
    fora_params = list(FORA_BDGD_SUBCATEGORIAS) if FORA_BDGD_SUBCATEGORIAS else []
    subs = db.execute("SELECT subcategoria, SUM(CASE WHEN justificado=1 THEN 1 ELSE 0 END) as justificados, SUM(CASE WHEN status='PENDENTE' AND (justificado IS NULL OR justificado=0) THEN 1 ELSE 0 END) as pendentes, SUM(CASE WHEN status='EM_TRATAMENTO' THEN 1 ELSE 0 END) as em_tratamento, SUM(CASE WHEN status='RESOLVIDO' THEN 1 ELSE 0 END) as resolvidos, SUM(CASE WHEN atribuido_a IS NOT NULL AND status!='RESOLVIDO' THEN 1 ELSE 0 END) as atribuidos FROM erros WHERE categoria=?" + fora_excl + emp_clause + " GROUP BY subcategoria ORDER BY (SUM(CASE WHEN justificado=1 THEN 1 ELSE 0 END) + SUM(CASE WHEN status='PENDENTE' AND (justificado IS NULL OR justificado=0) THEN 1 ELSE 0 END)) DESC",(categoria, *fora_params, *emp_params)).fetchall()
    # Merge com ALL_SUBCATEGORIES para garantir que TODAS apareçam
    db_map = {}
    for s in subs:
        d = dict(s)
        d["total"] = (d["justificados"] or 0) + (d["pendentes"] or 0)
        d["atribuidos"] = d["atribuidos"] or 0
        db_map[d["subcategoria"]] = d
    all_subs = ALL_SUBCATEGORIES.get(categoria, [])
    results = []
    seen = set()
    # Primeiro as que existem no banco (ordenadas por contagem)
    for sub_name, data in db_map.items():
        results.append(data)
        seen.add(sub_name)
    # Depois as que estão em ALL_SUBCATEGORIES mas não no banco (zeradas)
    for sub_name in all_subs:
        if sub_name not in seen:
            results.append({"subcategoria": sub_name, "justificados": 0, "pendentes": 0, "em_tratamento": 0, "resolvidos": 0, "atribuidos": 0, "total": 0})
    return jsonify(results)

@app.route("/api/casos-fora-bdgd-data")
@login_required
def api_casos_fora_bdgd_data():
    db = get_db()
    empresa_filter = request.args.get("empresa", "")
    emp_clause = ""
    emp_params = []
    if empresa_filter:
        emp_clause = " AND empresa=?"
        emp_params = [empresa_filter]
    all_cat_set = set(ALL_CATEGORIES)
    categorias = []
    subcategorias = {}
    # ── PARTE 1: Categorias inteiras fora da BDGD ──
    db_cats = db.execute("SELECT DISTINCT categoria FROM erros").fetchall()
    fora_cats = sorted({r["categoria"] for r in db_cats if r["categoria"] not in all_cat_set})
    for ec in EXCLUDED_BDGD_CATEGORIES:
        if ec not in fora_cats:
            fora_cats.append(ec)
    fora_cats = sorted(set(fora_cats))
    for cat in fora_cats:
        row = db.execute("SELECT COUNT(*) as total, SUM(CASE WHEN status='PENDENTE' AND (justificado IS NULL OR justificado=0) THEN 1 ELSE 0 END) as pendentes, SUM(CASE WHEN status='EM_TRATAMENTO' AND (justificado IS NULL OR justificado=0) THEN 1 ELSE 0 END) as em_tratamento, SUM(CASE WHEN status='RESOLVIDO' THEN 1 ELSE 0 END) as resolvidos, SUM(CASE WHEN justificado=1 THEN 1 ELSE 0 END) as justificados FROM erros WHERE categoria=?" + emp_clause, (cat, *emp_params)).fetchone()
        t = row["total"] or 0
        if t == 0:
            continue
        categorias.append({"categoria": cat, "total": t, "pendentes": row["pendentes"] or 0, "em_tratamento": row["em_tratamento"] or 0, "resolvidos": row["resolvidos"] or 0, "justificados": row["justificados"] or 0})
        subs = db.execute("SELECT subcategoria, COUNT(*) as total, SUM(CASE WHEN status='PENDENTE' AND (justificado IS NULL OR justificado=0) THEN 1 ELSE 0 END) as pendentes, SUM(CASE WHEN status='EM_TRATAMENTO' THEN 1 ELSE 0 END) as em_tratamento, SUM(CASE WHEN status='RESOLVIDO' THEN 1 ELSE 0 END) as resolvidos, SUM(CASE WHEN justificado=1 THEN 1 ELSE 0 END) as justificados FROM erros WHERE categoria=?" + emp_clause + " GROUP BY subcategoria ORDER BY total DESC", (cat, *emp_params)).fetchall()
        subcategorias[cat] = [dict(s) for s in subs]
    # ── PARTE 2: Subcategorias excluídas de categorias que ESTÃO na BDGD ──
    if FORA_BDGD_SUBCATEGORIAS:
        fora_ph = ",".join(["?"]*len(FORA_BDGD_SUBCATEGORIAS))
        fora_incl = f"LOWER(subcategoria) IN ({fora_ph})"
        fora_params_list = list(FORA_BDGD_SUBCATEGORIAS)
        # Encontra quais categorias principais têm essas subcategorias
        cats_com_fora = db.execute(f"SELECT DISTINCT categoria FROM erros WHERE {fora_incl}", fora_params_list).fetchall()
        for cr in cats_com_fora:
            parent_cat = cr["categoria"]
            virtual_cat = parent_cat + " (Fora BDGD)"
            row = db.execute(f"SELECT COUNT(*) as total, SUM(CASE WHEN status='PENDENTE' AND (justificado IS NULL OR justificado=0) THEN 1 ELSE 0 END) as pendentes, SUM(CASE WHEN status='EM_TRATAMENTO' AND (justificado IS NULL OR justificado=0) THEN 1 ELSE 0 END) as em_tratamento, SUM(CASE WHEN status='RESOLVIDO' THEN 1 ELSE 0 END) as resolvidos, SUM(CASE WHEN justificado=1 THEN 1 ELSE 0 END) as justificados FROM erros WHERE categoria=? AND {fora_incl}" + emp_clause, [parent_cat] + fora_params_list + emp_params).fetchone()
            t = row["total"] or 0
            if t == 0:
                continue
            categorias.append({"categoria": virtual_cat, "categoria_real": parent_cat, "total": t, "pendentes": row["pendentes"] or 0, "em_tratamento": row["em_tratamento"] or 0, "resolvidos": row["resolvidos"] or 0, "justificados": row["justificados"] or 0})
            subs = db.execute(f"SELECT subcategoria, COUNT(*) as total, SUM(CASE WHEN status='PENDENTE' AND (justificado IS NULL OR justificado=0) THEN 1 ELSE 0 END) as pendentes, SUM(CASE WHEN status='EM_TRATAMENTO' THEN 1 ELSE 0 END) as em_tratamento, SUM(CASE WHEN status='RESOLVIDO' THEN 1 ELSE 0 END) as resolvidos, SUM(CASE WHEN justificado=1 THEN 1 ELSE 0 END) as justificados FROM erros WHERE categoria=? AND {fora_incl}" + emp_clause + " GROUP BY subcategoria ORDER BY total DESC", [parent_cat] + fora_params_list + emp_params).fetchall()
            subcategorias[virtual_cat] = [dict(s) for s in subs]
    # Empresas disponíveis (de todos os erros)
    empresas = db.execute("SELECT DISTINCT empresa FROM erros ORDER BY empresa").fetchall()
    return jsonify({"categorias": categorias, "subcategorias": subcategorias, "empresas": [r["empresa"] for r in empresas], "empresa_cores": EMPRESA_CORES})

@app.route("/api/exportar-fora-bdgd")
@login_required
def api_exportar_fora_bdgd():
    db = get_db()
    empresa_filter = request.args.get("empresa", "")
    if not empresa_filter:
        return jsonify({"error": "Selecione uma empresa para exportar"}), 400
    all_cat_set = set(ALL_CATEGORIES)
    fora_ph = ",".join(["?"]*len(FORA_BDGD_SUBCATEGORIAS)) if FORA_BDGD_SUBCATEGORIAS else ""
    fora_params = list(FORA_BDGD_SUBCATEGORIAS) if FORA_BDGD_SUBCATEGORIAS else []
    # Erros de categorias fora da BDGD
    q1 = "SELECT e.id,e.categoria,e.subcategoria,e.empresa,e.municipio,e.identificador,e.status,e.situacao,e.data_criacao,e.data_atualizacao,e.justificado,e.justificativa,e.nota FROM erros e WHERE e.empresa=? AND e.categoria NOT IN ({})".format(",".join(["?"]*len(all_cat_set)))
    p1 = [empresa_filter] + list(all_cat_set)
    rows1 = db.execute(q1, p1).fetchall()
    # Erros de subcategorias fora da BDGD dentro de categorias principais
    rows2 = []
    if FORA_BDGD_SUBCATEGORIAS:
        q2 = f"SELECT e.id,e.categoria,e.subcategoria,e.empresa,e.municipio,e.identificador,e.status,e.situacao,e.data_criacao,e.data_atualizacao,e.justificado,e.justificativa,e.nota FROM erros e WHERE e.empresa=? AND LOWER(e.subcategoria) IN ({fora_ph})"
        rows2 = db.execute(q2, [empresa_filter] + fora_params).fetchall()
    all_rows = [dict(r) for r in rows1] + [dict(r) for r in rows2]
    if not all_rows:
        return jsonify({"error": "Nenhum dado encontrado para esta empresa"}), 404
    df = pd.DataFrame(all_rows)
    col_order = ["id","categoria","subcategoria","empresa","municipio","identificador","status","situacao","data_criacao","data_atualizacao","justificado","justificativa","nota"]
    df = df[[c for c in col_order if c in df.columns]]
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Casos Fora BDGD")
    output.seek(0)
    fname = f"Casos_Fora_BDGD_{empresa_filter}_{now_br().strftime('%Y%m%d_%H%M%S')}.xlsx"
    log_activity(db, "EXPORTACAO", f"Exportou Casos Fora BDGD - {empresa_filter}")
    return send_file(output, as_attachment=True, download_name=fname, mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

@app.route("/api/erros-detalhe")
@login_required
def api_erros_detalhe():
    cat = request.args.get("categoria",""); sub = request.args.get("subcategoria","")
    emp = request.args.get("empresa",""); st = request.args.get("status",""); atr = request.args.get("atribuido","")
    sit = request.args.get("situacao","")  # NOVO, REINCIDENTE, FALSA_CORRECAO
    q = "SELECT e.id,e.categoria,e.subcategoria,e.empresa,e.municipio,e.identificador,e.status,e.situacao,e.data_criacao,e.data_atualizacao,e.resolvido_por_bot,e.falsa_correcao,e.data_falsa_correcao,e.latitude,e.longitude,e.justificado,e.justificativa,e.dependencia,e.nota,e.atribuido_a,u.nome as atribuido_nome,uf.nome as usuario_falsa_correcao_nome,r.dados_json FROM erros e LEFT JOIN users u ON e.atribuido_a=u.id LEFT JOIN users uf ON e.usuario_falsa_correcao=uf.id LEFT JOIN registros r ON e.registro_id=r.id WHERE 1=1"
    p = []
    if cat: q+=" AND e.categoria=?"; p.append(cat)
    if sub: q+=" AND e.subcategoria=?"; p.append(sub)
    if emp: q+=" AND e.empresa=?"; p.append(emp)
    if st: q+=" AND e.status=?"; p.append(st)
    si = request.args.get("status_in","")
    if si:
        opts = [s.strip() for s in si.split(",") if s.strip()]
        if opts:
            q += " AND e.status IN (" + ",".join(["?"]*len(opts)) + ")"
            p.extend(opts)
    if sit: 
        if sit == "FALSA_CORRECAO":
            q+=" AND e.falsa_correcao=1"
        else:
            q+=" AND e.situacao=?"; p.append(sit)
    if atr=="__meus__": q+=" AND e.atribuido_a=?"; p.append(session.get("user_id"))
    elif atr=="__sem__": q+=" AND e.atribuido_a IS NULL"
    elif atr=="__disponiveis__": q+=" AND e.atribuido_a IS NULL AND e.status='PENDENTE' AND e.falsa_correcao=0"  # Apenas casos disponíveis para tomar propriedade
    q+=" ORDER BY e.data_criacao DESC LIMIT 5000"
    db = get_db(); rows = db.execute(q, p).fetchall()
    result = []
    for r in rows:
        item = dict(r)
        if item.get("dados_json"):
            try: item["dados"] = json.loads(item["dados_json"])
            except: item["dados"] = {}
        del item["dados_json"]
        result.append(item)
    return jsonify(result)

@app.route("/api/meus-casos-data")
@login_required
def api_meus_casos_data():
    db = get_db(); uid = session.get("user_id")
    em_t = db.execute("SELECT e.id,e.categoria,e.subcategoria,e.empresa,e.municipio,e.identificador,e.status,e.situacao,e.resolvido_por_bot,e.data_criacao,e.data_atualizacao,e.justificado,e.justificativa,e.dependencia,e.nota FROM erros e WHERE e.atribuido_a=? AND e.status IN ('EM_TRATAMENTO','JUSTIFICADO') ORDER BY e.data_atualizacao DESC",(uid,)).fetchall()
    resv = db.execute("SELECT e.id,e.categoria,e.subcategoria,e.empresa,e.municipio,e.identificador,e.status,e.situacao,e.resolvido_por_bot,e.data_criacao,e.data_atualizacao,e.justificado,e.justificativa,e.dependencia,e.nota FROM erros e WHERE e.atribuido_a=? AND e.status='RESOLVIDO' ORDER BY e.data_atualizacao DESC",(uid,)).fetchall()
    summ = db.execute("SELECT COUNT(*) as total, SUM(CASE WHEN status IN ('EM_TRATAMENTO','JUSTIFICADO') THEN 1 ELSE 0 END) as em_tratamento, SUM(CASE WHEN status='JUSTIFICADO' THEN 1 ELSE 0 END) as justificados, SUM(CASE WHEN status='RESOLVIDO' THEN 1 ELSE 0 END) as resolvidos FROM erros WHERE atribuido_a=?",(uid,)).fetchone()
    by_cat = db.execute("SELECT categoria,status,COUNT(*) as total FROM erros WHERE atribuido_a=? GROUP BY categoria,status ORDER BY categoria",(uid,)).fetchall()
    return jsonify({"em_tratamento":[dict(x) for x in em_t],"resolvidos":[dict(x) for x in resv],
                     "summary":dict(summ),"by_category":[dict(x) for x in by_cat],"empresa_cores":EMPRESA_CORES})

@app.route("/api/atribuir", methods=["POST"])
@auth_required
def api_atribuir():
    data = request.get_json(); ids = data.get("erro_ids",[]); db = get_db()
    uid = session.get("user_id"); is_admin = session.get("perfil") == "ADMINISTRADOR"
    if not ids: return jsonify({"ok":False,"error":"Nenhum caso selecionado."}),400
    # Operacional só pode tomar posse de casos sem atribuição ou já seus
    if not is_admin:
        blocked = db.execute("SELECT COUNT(*) as n FROM erros WHERE id IN (" + ",".join(["?"]*len(ids)) + ") AND atribuido_a IS NOT NULL AND atribuido_a!=?", ids+[uid]).fetchone()
        if blocked and blocked["n"] > 0:
            return jsonify({"ok":False,"error":f"{blocked['n']} caso(s) já estão atribuídos a outro usuário. Apenas administradores podem reatribuir."}),403
    now = now_br().isoformat()
    for eid in ids: db.execute("UPDATE erros SET atribuido_a=?,status='EM_TRATAMENTO',data_atualizacao=? WHERE id=?",(uid,now,eid))
    db.commit(); log_activity(db,"ATRIBUICAO",f"Atribuiu {len(ids)} erros a si mesmo")
    return jsonify({"ok":True,"count":len(ids)})

@app.route("/api/atribuir-para", methods=["POST"])
@admin_required
def api_atribuir_para():
    data = request.get_json(); ids = data.get("erro_ids",[]); target_uid = data.get("user_id"); db = get_db()
    if not ids or not target_uid:
        return jsonify({"ok":False,"error":"Selecione casos e um usuário destino."}),400
    target = db.execute("SELECT id,nome FROM users WHERE id=? AND ativo=1",(target_uid,)).fetchone()
    if not target: return jsonify({"ok":False,"error":"Usuário inválido."}),400
    now = now_br().isoformat()
    for eid in ids: db.execute("UPDATE erros SET atribuido_a=?,status='EM_TRATAMENTO',data_atualizacao=? WHERE id=?",(target_uid,now,eid))
    db.commit(); log_activity(db,"ATRIBUICAO_ADMIN",f"Atribuiu {len(ids)} erros a {target['nome']}")
    return jsonify({"ok":True,"count":len(ids)})

@app.route("/api/resolver", methods=["POST"])
@auth_required
def api_resolver():
    data = request.get_json(); ids = data.get("erro_ids",[]); db = get_db()
    now = now_br().isoformat()
    user_id = session.get("user_id")
    for eid in ids:
        # Verificar se o erro já está atribuído a alguém
        erro = db.execute("SELECT atribuido_a FROM erros WHERE id=?", (eid,)).fetchone()
        if erro and erro["atribuido_a"] is None:
            # Se não está atribuído, associar ao usuário que está resolvendo
            db.execute("UPDATE erros SET status='RESOLVIDO',atribuido_a=?,data_atualizacao=?,justificado=0,justificativa=NULL,dependencia=0,nota=NULL WHERE id=?",(user_id,now,eid))
        else:
            # Se já está atribuído, apenas marcar como resolvido (limpa justificativa)
            db.execute("UPDATE erros SET status='RESOLVIDO',data_atualizacao=?,justificado=0,justificativa=NULL,dependencia=0,nota=NULL WHERE id=?",(now,eid))
    db.commit(); log_activity(db,"RESOLUCAO",f"Marcou {len(ids)} erros como resolvidos")
    return jsonify({"ok":True,"count":len(ids)})

@app.route("/api/justificar", methods=["POST"])
@auth_required
def api_justificar():
    data = request.get_json(); ids = data.get("erro_ids",[]); db = get_db()
    comentario = data.get("comentario", ""); dependencia = int(data.get("dependencia", 0)); nota = data.get("nota", "")
    now = now_br().isoformat()
    for eid in ids:
        db.execute("UPDATE erros SET justificado=1,justificativa=?,dependencia=?,nota=?,status='JUSTIFICADO',data_atualizacao=? WHERE id=?",(comentario,dependencia,nota,now,eid))
    db.commit(); log_activity(db,"JUSTIFICATIVA",f"Justificou {len(ids)} erros: {comentario[:80]}")
    return jsonify({"ok":True,"count":len(ids)})

@app.route("/api/remover-justificativa", methods=["POST"])
@auth_required
def api_remover_justificativa():
    data = request.get_json(); ids = data.get("erro_ids",[]); db = get_db()
    now = now_br().isoformat()
    for eid in ids:
        # Reverte para EM_TRATAMENTO se ainda atribuído, senão PENDENTE
        row = db.execute("SELECT atribuido_a FROM erros WHERE id=?",(eid,)).fetchone()
        new_status = 'EM_TRATAMENTO' if (row and row['atribuido_a']) else 'PENDENTE'
        db.execute("UPDATE erros SET justificado=0,justificativa=NULL,dependencia=0,nota=NULL,status=?,data_atualizacao=? WHERE id=?",(new_status,now,eid))
    db.commit(); log_activity(db,"JUSTIFICATIVA",f"Removeu justificativa de {len(ids)} erros")
    return jsonify({"ok":True,"count":len(ids)})

@app.route("/api/falsa-correcao", methods=["POST"])
@auth_required
def api_falsa_correcao():
    data = request.get_json(); ids = data.get("erro_ids",[]); db = get_db()
    now = now_br().isoformat()
    user_id = session.get("user_id")
    for eid in ids: 
        # Marcar como falsa correção e voltar para pendente
        db.execute("UPDATE erros SET status='PENDENTE',falsa_correcao=1,data_falsa_correcao=?,usuario_falsa_correcao=?,data_atualizacao=?,atribuido_a=NULL WHERE id=?",(now,user_id,now,eid))
    db.commit(); log_activity(db,"FALSA_CORRECAO",f"Marcou {len(ids)} erros como falsa correção")
    return jsonify({"ok":True,"count":len(ids)})

@app.route("/api/exportar-xlsx")
@login_required
def api_exportar_xlsx():
    cat = request.args.get("categoria",""); sub = request.args.get("subcategoria","")
    db = get_db()
    q = "SELECT r.dados_json,e.subcategoria,e.empresa,e.status,e.identificador,e.municipio,e.categoria FROM erros e JOIN registros r ON e.registro_id=r.id WHERE 1=1"
    p = []
    if cat: q+=" AND e.categoria=?"; p.append(cat)
    if sub: q+=" AND e.subcategoria=?"; p.append(sub)
    rows = db.execute(q, p).fetchall()
    log_activity(db,"EXPORTACAO",f"Exportou XLSX: {cat}/{sub} ({len(rows)} registros)")
    if not rows: return Response("Sem dados", mimetype="text/plain")
    records = []
    for row in rows:
        try: dados = json.loads(row["dados_json"])
        except: dados = {}
        rec = {"ERRO_TRATADO": row["subcategoria"], "CATEGORIA": row["categoria"], "EMPRESA": row["empresa"], "STATUS": row["status"]}
        for k,v in dados.items():
            if not k.lower().startswith("erro"): rec[k] = v
        for k,v in dados.items():
            if k.lower().startswith("erro"): rec[k] = v
        records.append(rec)
    df = pd.DataFrame(records)
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Erros")
        ws = writer.sheets["Erros"]
        from openpyxl.styles import Font, PatternFill, Alignment
        hfill = PatternFill(start_color="1a3a5c", end_color="1a3a5c", fill_type="solid")
        hfont = Font(color="FFFFFF", bold=True, size=10)
        for cell in ws[1]: cell.fill=hfill; cell.font=hfont; cell.alignment=Alignment(horizontal="center")
        for col in ws.columns:
            ml = max(len(str(c.value or "")) for c in col)
            ws.column_dimensions[col[0].column_letter].width = min(ml+3, 40)
    output.seek(0)
    fname = f"erros_{cat}_{sub}.xlsx".replace(" ","_")
    return send_file(output, mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                     as_attachment=True, download_name=fname)

@app.route("/api/evolucao-data")
@login_required
def api_evolucao_data():
    db = get_db()
    snaps = db.execute("SELECT data_ref,categoria,total_erros,erros_pendentes,erros_em_tratamento,erros_resolvidos FROM historico_snapshots ORDER BY data_ref ASC").fetchall()
    cur = db.execute("SELECT categoria, COUNT(*) as total, SUM(CASE WHEN status='PENDENTE' THEN 1 ELSE 0 END) as pendentes, SUM(CASE WHEN status='EM_TRATAMENTO' THEN 1 ELSE 0 END) as em_tratamento, SUM(CASE WHEN status='RESOLVIDO' THEN 1 ELSE 0 END) as resolvidos FROM erros GROUP BY categoria").fetchall()
    return jsonify({"snapshots":[dict(s) for s in snaps],"current":[dict(c) for c in cur],
                     "last_update":get_last_update_time(),"empresa_cores":EMPRESA_CORES})

@app.route("/api/usuarios-online")
@login_required
def api_usuarios_online():
    db = get_db(); cutoff = (now_br()-timedelta(minutes=30)).isoformat()
    users = db.execute("SELECT DISTINCT a.username,a.acao,a.detalhe,MAX(a.data_hora) as ultima_acao FROM atividade_usuarios a WHERE a.data_hora>=? GROUP BY a.username ORDER BY ultima_acao DESC",(cutoff,)).fetchall()
    return jsonify([dict(u) for u in users])

_refresh_state = {"running": False, "started_at": None, "finished_at": None, "results": None, "error": None}
_refresh_lock = threading.Lock()

def _refresh_worker(user_id, username):
    global _refresh_state
    try:
        res = ingest_all_data(force=True)
        with _refresh_lock:
            _refresh_state.update({"results": res, "finished_at": now_br().isoformat(), "error": None})
        # Loga atividade em conexão própria (a thread não tem flask.g)
        try:
            db = _connect_db()
            db.execute(
                "INSERT INTO atividade_usuarios (user_id,username,acao,detalhe,data_hora) VALUES (?,?,?,?,?)",
                (user_id, username, "ATUALIZACAO", f"Atualizou dados: {json.dumps(res)[:500]}", now_br().isoformat())
            )
            db.commit(); db.close()
        except Exception as e:
            print(f"[REFRESH] log_activity falhou: {e}")
    except Exception as e:
        with _refresh_lock:
            _refresh_state.update({"error": str(e), "finished_at": now_br().isoformat()})
    finally:
        with _refresh_lock:
            _refresh_state["running"] = False

# Tempo máximo razoável para considerar uma atualização pendurada (minutos)
REFRESH_STALE_MIN = 30

@app.route("/api/refresh-data", methods=["POST"])
@auth_required
def api_refresh_data():
    body = request.get_json(silent=True) or {}
    force_reset = bool(body.get("reset")) or request.args.get("reset") == "1"
    with _refresh_lock:
        if _refresh_state["running"]:
            # Auto-reset se passou muito tempo desde started_at — a thread pode
            # ter morrido sem limpar a flag.
            stale = False
            try:
                started = _refresh_state.get("started_at")
                if started:
                    dt = datetime.fromisoformat(started)
                    stale = (now_br() - dt).total_seconds() > REFRESH_STALE_MIN * 60
            except Exception: pass
            if not (force_reset or stale):
                return jsonify({"ok": True, "started": False, "message": "Atualização já em andamento", "started_at": _refresh_state["started_at"]})
            print(f"[REFRESH] Resetando estado pendurado (force_reset={force_reset}, stale={stale})")
        _refresh_state.update({"running": True, "started_at": now_br().isoformat(), "finished_at": None, "results": None, "error": None})
    user_id = session.get("user_id")
    username = session.get("username", "")
    threading.Thread(target=_refresh_worker, args=(user_id, username), daemon=True).start()
    return jsonify({"ok": True, "started": True, "message": "Atualização iniciada em background"})

@app.route("/api/refresh-reset", methods=["POST"])
@auth_required
def api_refresh_reset():
    with _refresh_lock:
        _refresh_state.update({"running": False, "finished_at": now_br().isoformat(), "error": "reset manual"})
    return jsonify({"ok": True})

@app.route("/api/refresh-status")
@login_required
def api_refresh_status():
    with _refresh_lock:
        return jsonify(dict(_refresh_state))

# ── USER MANAGEMENT ──
@app.route("/api/users")
@login_required
def api_users():
    db = get_db()
    return jsonify([dict(u) for u in db.execute("SELECT id,username,nome,perfil,ativo,criado_em FROM users ORDER BY id").fetchall()])

@app.route("/api/users/create", methods=["POST"])
@admin_required
def api_users_create():
    d = request.get_json(); db = get_db()
    un=d.get("username","").strip(); nm=d.get("nome","").strip(); pw=d.get("senha",""); pf=d.get("perfil","OPERACIONAL")
    if not un or not nm or not pw: return jsonify({"ok":False,"error":"Campos obrigatórios: username, nome, senha"}),400
    if db.execute("SELECT id FROM users WHERE username=?",(un,)).fetchone(): return jsonify({"ok":False,"error":"Username já existe"}),400
    db.execute("INSERT INTO users (username,password_hash,nome,perfil) VALUES (?,?,?,?)",(un,generate_password_hash(pw),nm,pf))
    db.commit(); log_activity(db,"ADMIN",f"Criou usuário {un}")
    return jsonify({"ok":True})

@app.route("/api/users/<int:uid>/update", methods=["POST"])
@admin_required
def api_users_update(uid):
    d = request.get_json(); db = get_db()
    u = db.execute("SELECT * FROM users WHERE id=?",(uid,)).fetchone()
    if not u: return jsonify({"ok":False,"error":"Não encontrado"}),404
    db.execute("UPDATE users SET nome=?,perfil=?,ativo=? WHERE id=?",(d.get("nome",u["nome"]),d.get("perfil",u["perfil"]),int(d.get("ativo",u["ativo"])),uid))
    if d.get("senha"): db.execute("UPDATE users SET password_hash=? WHERE id=?",(generate_password_hash(d["senha"]),uid))
    db.commit(); log_activity(db,"ADMIN",f"Atualizou usuário id={uid}")
    return jsonify({"ok":True})

@app.route("/api/users/<int:uid>/delete", methods=["POST"])
@admin_required
def api_users_delete(uid):
    db = get_db()
    u = db.execute("SELECT * FROM users WHERE id=?",(uid,)).fetchone()
    if not u: return jsonify({"ok":False,"error":"Não encontrado"}),404
    if u["username"] == "admin": return jsonify({"ok":False,"error":"Não é possível excluir o usuário admin"}),400
    if uid == session.get("user_id"): return jsonify({"ok":False,"error":"Não é possível excluir seu próprio usuário"}),400
    db.execute("DELETE FROM users WHERE id=?",(uid,))
    db.commit(); log_activity(db,"ADMIN",f"Excluiu usuário {u['username']}")
    return jsonify({"ok":True})

# ── BOT SCRIPTS ──
@app.route("/api/bots")
@login_required
def api_bots():
    db = get_db()
    return jsonify([dict(b) for b in db.execute("SELECT b.*,u.nome as criado_por_nome FROM bot_scripts b LEFT JOIN users u ON b.criado_por=u.id ORDER BY b.criado_em DESC").fetchall()])

@app.route("/api/bots/create", methods=["POST"])
@auth_required
def api_bots_create():
    d = request.get_json(); db = get_db()
    db.execute("INSERT INTO bot_scripts (nome,descricao,categoria,subcategoria,script_path,comando,criado_por) VALUES (?,?,?,?,?,?,?)",
               (d.get("nome"),d.get("descricao"),d.get("categoria"),d.get("subcategoria"),d.get("script_path"),d.get("comando"),session.get("user_id")))
    db.commit(); log_activity(db,"BOT",f"Cadastrou bot: {d.get('nome')}")
    return jsonify({"ok":True})

@app.route("/api/bots/<int:bid>/update", methods=["POST"])
@auth_required
def api_bots_update(bid):
    d = request.get_json(); db = get_db()
    db.execute("UPDATE bot_scripts SET nome=?,descricao=?,categoria=?,subcategoria=?,script_path=?,comando=?,ativo=? WHERE id=?",
               (d.get("nome"),d.get("descricao"),d.get("categoria"),d.get("subcategoria"),d.get("script_path"),d.get("comando"),d.get("ativo",1),bid))
    db.commit(); log_activity(db,"BOT",f"Atualizou bot id={bid}")
    return jsonify({"ok":True})

@app.route("/api/bots/<int:bid>/delete", methods=["POST"])
@auth_required
def api_bots_delete(bid):
    db = get_db(); db.execute("DELETE FROM bot_scripts WHERE id=?",(bid,)); db.commit()
    log_activity(db,"BOT",f"Removeu bot id={bid}")
    return jsonify({"ok":True})

# ── VALIDACAO / IDENTIFICACAO ──
@app.route("/api/validacao-data")
@login_required
def api_validacao_data():
    db = get_db()
    validacoes = db.execute("SELECT * FROM validacao_auditoria ORDER BY data_importacao DESC LIMIT 500").fetchall()
    resolvidos_sys = db.execute("SELECT e.id,e.categoria,e.subcategoria,e.empresa,e.identificador,e.data_atualizacao,u.nome as resolvido_por FROM erros e LEFT JOIN users u ON e.atribuido_a=u.id WHERE e.status='RESOLVIDO' ORDER BY e.data_atualizacao DESC LIMIT 1000").fetchall()
    resolvidos = [dict(r) for r in resolvidos_sys]
    for r in resolvidos:
        r["fonte"] = "Plataforma"
    # Correções BDGD (Audit_History) entram como casos resolvidos da plataforma BDGD
    bdgd_rows = db.execute(
        "SELECT id, empresa, object_name as categoria, object_id as identificador, usuario as resolvido_por, ultima_data as data_atualizacao, event_description, event_count FROM bdgd_audit_corrections ORDER BY ultima_data DESC LIMIT 2000"
    ).fetchall()
    for b in bdgd_rows:
        item = dict(b)
        item["subcategoria"] = (item.get("event_description") or "")[:120]
        item["fonte"] = "BDGD"
        resolvidos.append(item)
    return jsonify({"validacoes":[dict(v) for v in validacoes],"resolvidos":resolvidos,"empresa_cores":EMPRESA_CORES})

@app.route("/api/identificacao-data")
@login_required
def api_identificacao_data():
    db = get_db()
    idents = db.execute("SELECT * FROM identificacao_erros ORDER BY data_importacao DESC LIMIT 500").fetchall()
    return jsonify({"identificacoes":[dict(i) for i in idents],"empresa_cores":EMPRESA_CORES})

@app.route("/api/validacao/importar", methods=["POST"])
@auth_required
def api_validacao_importar():
    if 'file' not in request.files: return jsonify({"ok":False,"error":"Nenhum arquivo"}),400
    f = request.files['file']
    try: df = pd.read_excel(f)
    except: return jsonify({"ok":False,"error":"Erro ao ler arquivo"}),400
    db = get_db(); count = 0
    for _, row in df.iterrows():
        rd = {col: (None if pd.isna(row[col]) else row[col]) for col in df.columns}
        db.execute("INSERT INTO validacao_auditoria (categoria,subcategoria,identificador,empresa,resolvido_por,data_resolucao,observacao,fonte) VALUES (?,?,?,?,?,?,?,?)",
                   (rd.get("categoria"),rd.get("subcategoria"),rd.get("identificador"),rd.get("empresa"),rd.get("resolvido_por"),rd.get("data_resolucao"),rd.get("observacao"),rd.get("fonte","GISD")))
        count += 1
    db.commit(); log_activity(db,"VALIDACAO",f"Importou {count} registros de validação")
    return jsonify({"ok":True,"count":count})

@app.route("/api/identificacao/importar", methods=["POST"])
@auth_required
def api_identificacao_importar():
    if 'file' not in request.files: return jsonify({"ok":False,"error":"Nenhum arquivo"}),400
    f = request.files['file']
    try: df = pd.read_excel(f)
    except: return jsonify({"ok":False,"error":"Erro ao ler arquivo"}),400
    db = get_db(); count = 0
    for _, row in df.iterrows():
        rd = {col: (None if pd.isna(row[col]) else row[col]) for col in df.columns}
        db.execute("INSERT INTO identificacao_erros (categoria,subcategoria,identificador,empresa,area_responsavel,usuario_responsavel,data_ocorrencia,origem,observacao) VALUES (?,?,?,?,?,?,?,?,?)",
                   (rd.get("categoria"),rd.get("subcategoria"),rd.get("identificador"),rd.get("empresa"),rd.get("area_responsavel"),rd.get("usuario_responsavel"),rd.get("data_ocorrencia"),rd.get("origem"),rd.get("observacao")))
        count += 1
    db.commit(); log_activity(db,"IDENTIFICACAO",f"Importou {count} registros de identificação")
    return jsonify({"ok":True,"count":count})

# ── BOT DATA & SCHEDULE ──
@app.route("/api/bot-data")
@login_required
def api_bot_data():
    db = get_db()
    scripts = BOT_SCRIPTS_CONFIG
    schedules = [dict(s) for s in db.execute("SELECT * FROM bot_schedules ORDER BY id").fetchall()]
    executions = [dict(e) for e in db.execute("SELECT * FROM bot_executions ORDER BY data_inicio DESC LIMIT 50").fetchall()]
    bot_resolvidos_erros = db.execute("SELECT COUNT(*) as total FROM erros WHERE resolvido_por_bot=1").fetchone()["total"] or 0
    bot_resolvidos_audit = db.execute("SELECT COUNT(*) as total FROM bdgd_audit_corrections WHERE usuario=?", (BOT_USER_NAME,)).fetchone()["total"] or 0
    bot_resolvidos = bot_resolvidos_erros + bot_resolvidos_audit
    bot_por_cat = [dict(r) for r in db.execute("SELECT categoria, COUNT(*) as total FROM erros WHERE resolvido_por_bot=1 GROUP BY categoria").fetchall()]
    bot_audit_cat = db.execute("SELECT object_name as categoria, COUNT(*) as total FROM bdgd_audit_corrections WHERE usuario=? GROUP BY object_name", (BOT_USER_NAME,)).fetchall()
    for r in bot_audit_cat:
        bot_por_cat.append(dict(r))
    bot_por_empresa = [dict(r) for r in db.execute("SELECT empresa, COUNT(*) as total FROM erros WHERE resolvido_por_bot=1 GROUP BY empresa").fetchall()]
    bot_audit_emp = db.execute("SELECT empresa, COUNT(*) as total FROM bdgd_audit_corrections WHERE usuario=? GROUP BY empresa", (BOT_USER_NAME,)).fetchall()
    for r in bot_audit_emp:
        bot_por_empresa.append(dict(r))
    # Dias de execução baseados nas correções feitas pelo BOT_ATL no histórico BDGD
    bot_dias_rows = db.execute(
        """SELECT DATE(ultima_data) as dia, empresa, COUNT(*) as total
           FROM bdgd_audit_corrections WHERE usuario=?
           GROUP BY DATE(ultima_data), empresa
           ORDER BY dia DESC""",
        (BOT_USER_NAME,)
    ).fetchall()
    bot_dias_execucao = [dict(r) for r in bot_dias_rows]
    # Injeta execuções sintéticas (1 por dia/empresa) para aparecer no histórico do BOT
    synth_execs = []
    for r in bot_dias_execucao:
        synth_execs.append({
            "id": None,
            "bot_script_id": None,
            "schedule_id": None,
            "data_inicio": r["dia"] + "T08:00:00",
            "data_fim":    r["dia"] + "T08:00:00",
            "status": "CONCLUIDO",
            "empresa": r["empresa"],
            "total_corrigidos": r["total"],
            "origem": "BOT_ATL",
        })
    executions = synth_execs + executions
    total_execucoes = (db.execute("SELECT COUNT(*) as total FROM bot_executions").fetchone()["total"] or 0) + len(synth_execs)
    ultima_exec = db.execute("SELECT MAX(data_fim) as ultima FROM bot_executions WHERE status='CONCLUIDO'").fetchone()
    ultima_execucao = ultima_exec["ultima"] if ultima_exec and ultima_exec["ultima"] else None
    if bot_dias_execucao:
        primeiro = bot_dias_execucao[0]["dia"]
        if not ultima_execucao or primeiro > (ultima_execucao or ""):
            ultima_execucao = primeiro + "T08:00:00"
    if not ultima_execucao:
        ultima_execucao = "Nunca"
    files_status = []
    for fn, info in FILE_CATEGORY_MAP.items():
        fp = os.path.join(ARQUIVOS_DIR, fn)
        fmod = get_file_mod_time(fp) if os.path.exists(fp) else None
        files_status.append({"arquivo": fn, "categoria": info["categoria"], "empresa": info["empresa"], "modificado": fmod})
    return jsonify({"scripts": scripts, "schedules": schedules, "executions": executions,
                     "bot_resolvidos": bot_resolvidos, "bot_por_categoria": bot_por_cat,
                     "bot_por_empresa": bot_por_empresa, "total_execucoes": total_execucoes,
                     "ultima_execucao": ultima_execucao, "files_status": files_status,
                     "bot_dias_execucao": bot_dias_execucao,
                     "empresa_cores": EMPRESA_CORES,
                     "categorias_automatizadas": ["Erros_Ramal", "Erros_Iluminacao_Publica"]})

@app.route("/api/bot/schedule", methods=["POST"])
@auth_required
def api_bot_schedule():
    d = request.get_json(); db = get_db()
    sid = d.get("id")
    if sid:
        db.execute("UPDATE bot_schedules SET nome=?,categoria=?,subcategoria=?,horario_execucao=?,condicao=?,arquivo_monitorado=?,ativo=? WHERE id=?",
                   (d.get("nome"),d.get("categoria"),d.get("subcategoria"),d.get("horario_execucao"),d.get("condicao","arquivo_atualizado"),d.get("arquivo_monitorado"),d.get("ativo",1),sid))
    else:
        db.execute("INSERT INTO bot_schedules (nome,categoria,subcategoria,horario_execucao,condicao,arquivo_monitorado) VALUES (?,?,?,?,?,?)",
                   (d.get("nome"),d.get("categoria"),d.get("subcategoria"),d.get("horario_execucao"),d.get("condicao","arquivo_atualizado"),d.get("arquivo_monitorado")))
    db.commit(); log_activity(db,"BOT",f"Configurou agendamento: {d.get('nome')}")
    return jsonify({"ok":True})

@app.route("/api/bot/schedule/<int:sid>/delete", methods=["POST"])
@auth_required
def api_bot_schedule_delete(sid):
    db = get_db(); db.execute("DELETE FROM bot_schedules WHERE id=?",(sid,)); db.commit()
    log_activity(db,"BOT",f"Removeu agendamento id={sid}")
    return jsonify({"ok":True})

@app.route("/api/fontes-dados-data")
@login_required
def api_fontes_dados_data():
    db = get_db()
    result = {}
    for fonte_nome, fonte_info in FONTES_DADOS.items():
        cats_data = []
        for cat in fonte_info["categorias"]:
            mapped = cat in MAPPED_CATEGORIES
            row = None
            if mapped:
                row = db.execute("SELECT COUNT(*) as total FROM erros WHERE categoria=?",(cat,)).fetchone()
            cats_data.append({"categoria": cat, "mapeada": mapped, "total": (row["total"] if row else 0)})
        files_info = []
        for arq in fonte_info.get("arquivos", []):
            fp = os.path.join(ARQUIVOS_DIR, arq)
            exists = os.path.exists(fp)
            fmod = get_file_mod_time(fp) if exists else None
            last_import = db.execute("SELECT data_importacao FROM data_imports WHERE arquivo=? ORDER BY data_importacao DESC LIMIT 1",(arq,)).fetchone()
            files_info.append({"arquivo": arq, "existe": exists, "modificado": fmod,
                               "ultima_importacao": last_import["data_importacao"] if last_import else None})
        result[fonte_nome] = {**fonte_info, "categorias_data": cats_data, "arquivos_status": files_info}
    return jsonify(result)

@app.route("/api/municipios-todos")
@login_required
def api_municipios_todos():
    db = get_db()
    municipios = db.execute("""SELECT municipio, empresa, categoria, COUNT(*) as total,
        SUM(CASE WHEN status='PENDENTE' THEN 1 ELSE 0 END) as pendentes,
        SUM(CASE WHEN status='RESOLVIDO' THEN 1 ELSE 0 END) as resolvidos
        FROM erros WHERE municipio IS NOT NULL AND municipio!='' AND municipio!='None' AND municipio!='nan'
        GROUP BY municipio, empresa, categoria ORDER BY total DESC""").fetchall()
    return jsonify([dict(m) for m in municipios])

@app.route("/api/gerar-historico-gsa", methods=["POST"])
@auth_required
def api_gerar_historico_gsa():
    filepath = gerar_historico_gsa()
    if filepath:
        db = get_db(); log_activity(db, "HISTORICO", f"Gerou arquivo de histórico GSA: {os.path.basename(filepath)}")
        return jsonify({"ok": True, "arquivo": os.path.basename(filepath)})
    return jsonify({"ok": False, "error": "Nenhum ID encontrado ou erro ao gerar"}), 400

@app.route("/api/historico-gsa-arquivos")
@login_required
def api_historico_gsa_arquivos():
    hist_dir = os.path.join(ARQUIVOS_DIR, "dados_historico")
    if not os.path.exists(hist_dir):
        return jsonify([])
    files = []
    for f in sorted(os.listdir(hist_dir), reverse=True):
        if f.startswith("buscar_historico_gsa_") and f.endswith(".xlsx"):
            fp = os.path.join(hist_dir, f)
            fmod = get_file_mod_time(fp)
            fsize = os.path.getsize(fp)
            files.append({"arquivo": f, "data_criacao": fmod, "tamanho": fsize})
    return jsonify(files)

@app.route("/api/download-historico/<filename>")
@login_required
def api_download_historico(filename):
    hist_dir = os.path.join(ARQUIVOS_DIR, "dados_historico")
    fp = os.path.join(hist_dir, filename)
    if not os.path.exists(fp):
        return jsonify({"error": "Arquivo não encontrado"}), 404
    return send_file(fp, as_attachment=True, download_name=filename)

# ── PASSWORD CHANGE ──
@app.route("/api/alterar-senha", methods=["POST"])
@auth_required
def api_alterar_senha():
    d = request.get_json(); db = get_db()
    senha_atual = d.get("senha_atual", "")
    nova_senha = d.get("nova_senha", "")
    if not senha_atual or not nova_senha:
        return jsonify({"ok": False, "error": "Preencha todos os campos"}), 400
    if len(nova_senha) < 4:
        return jsonify({"ok": False, "error": "Nova senha deve ter pelo menos 4 caracteres"}), 400
    user = db.execute("SELECT * FROM users WHERE id=?", (session.get("user_id"),)).fetchone()
    if not user or not check_password_hash(user["password_hash"], senha_atual):
        return jsonify({"ok": False, "error": "Senha atual incorreta"}), 400
    db.execute("UPDATE users SET password_hash=? WHERE id=?", (generate_password_hash(nova_senha), session.get("user_id")))
    db.commit()
    log_activity(db, "SENHA", "Alterou a própria senha")
    return jsonify({"ok": True})

# ── TRATATIVAS CONSUMIDORES ──
UPLOADS_CONSUMIDOR_DIR = os.path.join(BASE_DIR, "static", "uploads_consumidor")

@app.route("/tratativas-consumidores")
@auth_required
def tratativas_consumidores():
    db=get_db(); log_activity(db,"ACESSO","Acessou aba Tratativas Consumidores")
    return render_template("tratativas_consumidores.html", active_tab="tratativas_consumidores")

@app.route("/api/consumidor/dashboard-data")
@login_required
def api_consumidor_dashboard():
    db = get_db()
    uid = session.get("user_id")
    total = db.execute("SELECT COUNT(*) as t FROM casos_consumidor").fetchone()["t"] or 0
    pendentes = db.execute("SELECT COUNT(*) as t FROM casos_consumidor WHERE status='PENDENTE'").fetchone()["t"] or 0
    concluidos = db.execute("SELECT COUNT(*) as t FROM casos_consumidor WHERE status='CONCLUIDO'").fetchone()["t"] or 0
    meus = db.execute("SELECT COUNT(*) as t FROM tratativas_consumidor WHERE usuario_id=?",(uid,)).fetchone()["t"] or 0
    hoje = now_br().strftime("%Y-%m-%d")
    ativos_hoje = db.execute("SELECT COUNT(DISTINCT usuario_id) as t FROM tratativas_consumidor WHERE date(data_conclusao)=?",(hoje,)).fetchone()["t"] or 0
    casos = db.execute("""SELECT c.*, u.nome as responsavel_nome,
        t.opcao_conclusao, t.observacao as trat_obs, t.data_conclusao as trat_data, t.imagem_path,
        tu.nome as trat_usuario_nome
        FROM casos_consumidor c
        LEFT JOIN users u ON c.responsavel_id=u.id
        LEFT JOIN tratativas_consumidor t ON t.caso_id=c.id
        LEFT JOIN users tu ON t.usuario_id=tu.id
        ORDER BY c.criado_em DESC LIMIT 2000""").fetchall()
    prod = db.execute("""SELECT u.nome, u.username, COUNT(t.id) as total,
        SUM(CASE WHEN t.opcao_conclusao='BASE_ATUALIZADA' THEN 1 ELSE 0 END) as base_atualizada,
        SUM(CASE WHEN t.opcao_conclusao='JA_ATUALIZADA' THEN 1 ELSE 0 END) as ja_atualizada,
        SUM(CASE WHEN t.opcao_conclusao='NAO_POSSIVEL' THEN 1 ELSE 0 END) as nao_possivel
        FROM tratativas_consumidor t JOIN users u ON t.usuario_id=u.id
        GROUP BY u.id ORDER BY total DESC""").fetchall()
    recentes = db.execute("""SELECT t.caso_id, c.nr_atividade, c.eq_cpfl_num_operativo,
        c.potencia_trafo_projeto, u.nome as usuario_nome, t.opcao_conclusao,
        t.observacao, t.data_conclusao, t.imagem_path
        FROM tratativas_consumidor t
        JOIN casos_consumidor c ON t.caso_id=c.id
        JOIN users u ON t.usuario_id=u.id
        ORDER BY t.data_conclusao DESC LIMIT 50""").fetchall()
    last_imp = db.execute("SELECT MAX(criado_em) as ultima FROM casos_consumidor").fetchone()
    ultima_importacao = last_imp["ultima"] if last_imp and last_imp["ultima"] else None
    return jsonify({"total":total,"pendentes":pendentes,"concluidos":concluidos,"meus_concluidos":meus,
                     "ativos_hoje":ativos_hoje,
                     "casos":[dict(c) for c in casos],"produtividade":[dict(p) for p in prod],
                     "tratativas_recentes":[dict(r) for r in recentes],
                     "ultima_importacao":ultima_importacao})

@app.route("/api/consumidor/concluir", methods=["POST"])
@auth_required
def api_consumidor_concluir():
    db = get_db(); uid = session.get("user_id")
    caso_id = request.form.get("caso_id")
    opcao = request.form.get("opcao_conclusao","")
    obs = request.form.get("observacao","")
    imagem = request.files.get("imagem")
    if not caso_id or not opcao:
        return jsonify({"ok":False,"error":"Caso e opção de conclusão são obrigatórios."}),400
    caso = db.execute("SELECT * FROM casos_consumidor WHERE id=?",(caso_id,)).fetchone()
    if not caso:
        return jsonify({"ok":False,"error":"Caso não encontrado."}),404
    if caso["status"] == "CONCLUIDO":
        return jsonify({"ok":False,"error":"Este caso já foi concluído."}),400
    img_path = ""
    if imagem and imagem.filename:
        os.makedirs(UPLOADS_CONSUMIDOR_DIR, exist_ok=True)
        ts = now_br().strftime("%Y%m%d_%H%M%S")
        safe_name = f"trat_{caso_id}_{ts}_{imagem.filename}"
        img_full = os.path.join(UPLOADS_CONSUMIDOR_DIR, safe_name)
        imagem.save(img_full)
        img_path = f"uploads_consumidor/{safe_name}"
    now = now_br().isoformat()
    db.execute("INSERT INTO tratativas_consumidor (caso_id,usuario_id,opcao_conclusao,observacao,imagem_path,data_conclusao) VALUES (?,?,?,?,?,?)",
               (caso_id,uid,opcao,obs,img_path,now))
    db.execute("UPDATE casos_consumidor SET status='CONCLUIDO',responsavel_id=?,atualizado_em=? WHERE id=?",(uid,now,caso_id))
    db.commit()
    log_activity(db,"TRATATIVA_CONSUMIDOR",f"Concluiu caso consumidor #{caso_id}: {opcao}")
    return jsonify({"ok":True})

@app.route("/api/consumidor/importar", methods=["POST"])
@auth_required
def api_consumidor_importar():
    if 'file' not in request.files:
        return jsonify({"ok":False,"error":"Nenhum arquivo enviado."}),400
    f = request.files['file']
    try: df = pd.read_excel(f)
    except Exception as e: return jsonify({"ok":False,"error":f"Erro ao ler arquivo: {e}"}),400
    db = get_db(); count = 0; now = now_br().isoformat()
    col_map = {
        "nr_atividade": ["NR_ATIVIDADE","Nr_Atividade","nr_atividade","ATIVIDADE","Atividade"],
        "cd_projeto": ["CD_PROJETO","Cd_Projeto","cd_projeto","PROJETO"],
        "potencia_trafo_projeto": ["POTENCIA_TRAFO_PROJETO","Potencia_Trafo_Projeto","potencia_trafo_projeto","POTENCIA","POT_TRAFO"],
        "nm_status": ["NM_STATUS","Nm_Status","nm_status","STATUS_PARECER"],
        "latitude": ["LATITUDE","Latitude","latitude","LAT"],
        "longitude": ["LONGITUDE","Longitude","longitude","LONG","LNG"],
        "eq_id": ["EQ_ID","Eq_Id","eq_id","ID_EQUIPAMENTO"],
        "eq_cpfl_num_operativo": ["EQ_CPFL_NUM_OPERATIVO","Eq_Cpfl_Num_Operativo","NUM_OPERATIVO","OPERATIVO"],
        "eq_total_kva": ["EQ_TOTAL_KVA","Eq_Total_Kva","eq_total_kva","TOTAL_KVA"],
        "eq_latitude": ["EQ_LATITUDE","Eq_Latitude","eq_latitude"],
        "eq_longitude": ["EQ_LONGITUDE","Eq_Longitude","eq_longitude"],
        "dist_metros": ["DIST_METROS","Dist_Metros","dist_metros","DISTANCIA"],
    }
    def find_col(df_cols, candidates):
        for c in candidates:
            if c in df_cols: return c
        return None
    resolved = {}
    for field, candidates in col_map.items():
        resolved[field] = find_col(df.columns, candidates)
    for _, row in df.iterrows():
        nr = str(row[resolved["nr_atividade"]]) if resolved["nr_atividade"] and pd.notna(row.get(resolved["nr_atividade"])) else None
        if not nr: continue
        existing = db.execute("SELECT id,status FROM casos_consumidor WHERE nr_atividade=?",(nr,)).fetchone()
        if existing:
            if existing["status"] == "CONCLUIDO": continue
            vals = {}
            for field, col in resolved.items():
                if col and field != "nr_atividade":
                    v = row.get(col)
                    vals[field] = None if pd.isna(v) else (float(v) if isinstance(v,(int,float)) and not pd.isna(v) else str(v) if v is not None else None)
            sets = ",".join(f"{k}=?" for k in vals)
            if sets:
                db.execute(f"UPDATE casos_consumidor SET {sets},atualizado_em=? WHERE id=?",
                           list(vals.values())+[now,existing["id"]])
            continue
        vals = {"nr_atividade": nr}
        for field, col in resolved.items():
            if col and field != "nr_atividade":
                v = row.get(col)
                vals[field] = None if pd.isna(v) else (float(v) if isinstance(v,(int,float)) and not pd.isna(v) else str(v) if v is not None else None)
        cols = ",".join(vals.keys())
        placeholders = ",".join(["?"]*len(vals))
        db.execute(f"INSERT INTO casos_consumidor ({cols},criado_em,atualizado_em) VALUES ({placeholders},?,?)",
                   list(vals.values())+[now,now])
        count += 1
    db.commit()
    log_activity(db,"IMPORTACAO_CONSUMIDOR",f"Importou {count} novos casos de consumidor")
    return jsonify({"ok":True,"count":count,"total":len(df)})

@app.route("/api/consumidor/exportar-xlsx")
@login_required
def api_consumidor_exportar():
    db = get_db()
    rows = db.execute("""SELECT c.nr_atividade,c.cd_projeto,c.potencia_trafo_projeto,c.nm_status,
        c.latitude,c.longitude,c.eq_id,c.eq_cpfl_num_operativo,c.eq_total_kva,
        c.eq_latitude,c.eq_longitude,c.dist_metros,c.status,
        u.nome as responsavel, t.opcao_conclusao,t.observacao,t.data_conclusao
        FROM casos_consumidor c LEFT JOIN users u ON c.responsavel_id=u.id
        LEFT JOIN tratativas_consumidor t ON t.caso_id=c.id
        ORDER BY c.criado_em DESC""").fetchall()
    if not rows: return Response("Sem dados",mimetype="text/plain")
    df = pd.DataFrame([dict(r) for r in rows])
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Consumidores")
    output.seek(0)
    log_activity(db,"EXPORTACAO","Exportou XLSX tratativas consumidores")
    return send_file(output,mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                     as_attachment=True,download_name="tratativas_consumidores.xlsx")

@app.route("/api/consumidor/atualizar-dados", methods=["POST"])
@auth_required
def api_consumidor_atualizar():
    """Executa em processo a extração Oracle (Pira+Santa+PPART) e atualiza a base."""
    db = get_db()
    try:
        from consumidor_extractor import extrair_dados_consumidores
        df = extrair_dados_consumidores()
    except ImportError as e:
        return jsonify({"ok":False,"error":f"Módulo de extração indisponível: {e}"}),500
    except Exception as e:
        import traceback; traceback.print_exc()
        return jsonify({"ok":False,"error":f"Erro na extração: {e}"}),500

    if df is None or df.empty:
        return jsonify({"ok":False,"error":"Nenhum dado retornado pelas consultas Oracle."}),500

    now = now_br().isoformat(); count_new = 0; count_upd = 0
    col_map = {
        "nr_atividade":"NR_ATIVIDADE","cd_projeto":"CD_PROJETO",
        "potencia_trafo_projeto":"POTENCIA_TRAFO","nm_status":"NM_STATUS",
        "latitude":"LATITUDE","longitude":"LONGITUDE","eq_id":"EQ_ID",
        "eq_cpfl_num_operativo":"EQ_CPFL_NUM_OPERATIVO","eq_total_kva":"EQ_TOTAL_KVA",
        "eq_latitude":"EQ_LATITUDE","eq_longitude":"EQ_LONGITUDE","dist_metros":"DIST_METROS",
    }
    for _, row in df.iterrows():
        nr = str(row.get("NR_ATIVIDADE","")).strip()
        if not nr or nr == "nan": continue
        existing = db.execute("SELECT id,status FROM casos_consumidor WHERE nr_atividade=?",(nr,)).fetchone()
        vals = {}
        for field, col in col_map.items():
            if field == "nr_atividade": continue
            v = row.get(col)
            if pd.isna(v): vals[field] = None
            elif isinstance(v,(int,float)): vals[field] = float(v)
            else: vals[field] = str(v) if v is not None else None
        if existing:
            if existing["status"] == "CONCLUIDO": continue
            sets = ",".join(f"{k}=?" for k in vals)
            if sets:
                db.execute(f"UPDATE casos_consumidor SET {sets},atualizado_em=? WHERE id=?",
                           list(vals.values())+[now, existing["id"]])
            count_upd += 1
        else:
            vals["nr_atividade"] = nr
            cols = ",".join(vals.keys())
            placeholders = ",".join(["?"]*len(vals))
            db.execute(f"INSERT INTO casos_consumidor ({cols},criado_em,atualizado_em) VALUES ({placeholders},?,?)",
                       list(vals.values())+[now,now])
            count_new += 1
    db.commit()
    log_activity(db,"ATUALIZAR_CONSUMIDOR",f"Atualizou base: {count_new} novos, {count_upd} atualizados")
    return jsonify({"ok":True,"novos":count_new,"atualizados":count_upd,
                     "total_arquivo":len(df),
                     "data_arquivo":now_br().strftime("%d/%m/%Y %H:%M")})

# ── PRODUTIVIDADE BDGD (Audit History) ──
@app.route("/api/produtividade-data")
@login_required
def api_produtividade_data():
    db = get_db()
    empresa = request.args.get("empresa", "").strip()
    user_filter = request.args.get("user", "").strip()
    obj_name = request.args.get("object_name", "").strip()
    data_ini = request.args.get("data_ini", "").strip()
    data_fim = request.args.get("data_fim", "").strip()
    dept_filter = request.args.get("departamento", "").strip()

    where = ["1=1"]; params = []
    if empresa: where.append("empresa=?"); params.append(empresa)
    if user_filter: where.append("usuario=?"); params.append(user_filter)
    if obj_name: where.append("object_name=?"); params.append(obj_name)
    if data_ini: where.append("ultima_data>=?"); params.append(data_ini)
    if data_fim: where.append("ultima_data<=?"); params.append(data_fim + "T23:59:59")
    wsql = " AND ".join(where)

    rows = db.execute(
        f"SELECT empresa,object_name,object_id,usuario,changed_by,event_description,event_count,primeira_data,ultima_data,ano_mes FROM bdgd_audit_corrections WHERE {wsql} ORDER BY ultima_data DESC LIMIT 50000",
        params
    ).fetchall()
    # Expurga usuários "gis_*" e (opcionalmente) filtra por departamento
    items = []
    for r in rows:
        d = dict(r)
        if is_gis_user(d.get("usuario")):
            continue
        d["departamento"] = get_user_dept(d.get("usuario")) or "—"
        if dept_filter and d["departamento"] != dept_filter:
            continue
        items.append(d)

    # Filtros disponíveis (também expurgando gis_* da lista de usuários)
    usuarios = [r["usuario"] for r in db.execute("SELECT DISTINCT usuario FROM bdgd_audit_corrections WHERE usuario IS NOT NULL AND usuario!='' ORDER BY usuario").fetchall() if not is_gis_user(r["usuario"])]
    object_names = [r["object_name"] for r in db.execute("SELECT DISTINCT object_name FROM bdgd_audit_corrections WHERE object_name IS NOT NULL AND object_name!='' ORDER BY object_name").fetchall()]
    departamentos = sorted({get_user_dept(u) for u in usuarios if get_user_dept(u)})

    # Por usuário (ranking) e cálculos de peso
    by_user = {}
    by_user_peso = {}
    by_obj = {}
    by_month = {}
    by_user_obj = {}
    by_dept = {}
    bot_total = 0
    for it in items:
        u = it["usuario"] or "—"; o = it["object_name"] or "—"; m = it["ano_mes"] or "—"
        dep = it.get("departamento") or "—"
        peso = get_peso_for_object(o)
        it["peso"] = peso
        it["score"] = round(peso * it.get("event_count", 1), 2)
        by_user[u] = by_user.get(u, 0) + 1
        by_user_peso[u] = by_user_peso.get(u, 0.0) + peso
        by_obj[o] = by_obj.get(o, 0) + 1
        by_month[m] = by_month.get(m, 0) + 1
        by_dept[dep] = by_dept.get(dep, 0) + 1
        k = (u, o)
        by_user_obj[k] = by_user_obj.get(k, 0) + 1
        if u == BOT_USER_NAME:
            bot_total += 1

    ranking = sorted([{"usuario": u, "departamento": get_user_dept(u) or "—", "total": v, "score": round(by_user_peso.get(u, 0), 2)} for u, v in by_user.items()], key=lambda x: -x["total"])
    por_objeto = sorted([{"object_name": o, "total": v, "peso": get_peso_for_object(o)} for o, v in by_obj.items()], key=lambda x: -x["total"])
    por_mes = sorted([{"ano_mes": m, "total": v} for m, v in by_month.items()], key=lambda x: x["ano_mes"])
    por_departamento = sorted([{"departamento": d, "total": v} for d, v in by_dept.items()], key=lambda x: -x["total"])
    matriz = [{"usuario": u, "object_name": o, "total": v} for (u, o), v in by_user_obj.items()]

    last_imp = db.execute("SELECT MAX(data_importacao) as ultima FROM bdgd_audit_imports").fetchone()
    return jsonify({
        "items": items,
        "ranking": ranking,
        "por_objeto": por_objeto,
        "por_mes": por_mes,
        "por_departamento": por_departamento,
        "matriz": matriz,
        "usuarios": usuarios,
        "object_names": object_names,
        "departamentos": departamentos,
        "total": len(items),
        "bot_total": bot_total,
        "categoria_pesos": CATEGORIA_PESO,
        "ultima_importacao": last_imp["ultima"] if last_imp and last_imp["ultima"] else None,
        "empresa_cores": EMPRESA_CORES,
    })

@app.route("/api/produtividade/atualizar", methods=["POST"])
@auth_required
def api_produtividade_atualizar():
    force = bool(request.get_json(silent=True) and request.get_json(silent=True).get("force"))
    try:
        res = ingest_all_audit_history(force=force)
        db = get_db(); log_activity(db, "PRODUTIVIDADE", f"Atualizou histórico BDGD: {res}")
        return jsonify({"ok": True, "results": res})
    except Exception as e:
        import traceback; traceback.print_exc()
        return jsonify({"ok": False, "error": str(e)}), 500

@app.route("/api/produtividade/exportar-xlsx")
@login_required
def api_produtividade_exportar():
    db = get_db()
    empresa = request.args.get("empresa", "").strip()
    user_filter = request.args.get("user", "").strip()
    obj_name = request.args.get("object_name", "").strip()
    data_ini = request.args.get("data_ini", "").strip()
    data_fim = request.args.get("data_fim", "").strip()
    dept_filter = request.args.get("departamento", "").strip()
    where = ["1=1"]; params = []
    if empresa: where.append("empresa=?"); params.append(empresa)
    if user_filter: where.append("usuario=?"); params.append(user_filter)
    if obj_name: where.append("object_name=?"); params.append(obj_name)
    if data_ini: where.append("ultima_data>=?"); params.append(data_ini)
    if data_fim: where.append("ultima_data<=?"); params.append(data_fim + "T23:59:59")
    wsql = " AND ".join(where)

    rows = db.execute(
        f"SELECT empresa,object_name,object_id,usuario,changed_by,event_description,event_count,primeira_data,ultima_data,ano_mes FROM bdgd_audit_corrections WHERE {wsql} ORDER BY ultima_data DESC",
        params
    ).fetchall()
    rows = [r for r in rows if not is_gis_user(r["usuario"])]
    if not rows:
        return Response("Sem dados", mimetype="text/plain")
    df = pd.DataFrame([dict(r) for r in rows])
    df["departamento"] = df["usuario"].map(lambda u: get_user_dept(u) or "—")
    if dept_filter:
        df = df[df["departamento"] == dept_filter]
        if df.empty:
            return Response("Sem dados", mimetype="text/plain")
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Geral")
        # Por Object Name
        for on, sub in df.groupby("object_name"):
            sheet = (on or "outros")[:31].replace("/", "_")
            sub.to_excel(writer, index=False, sheet_name=sheet)
        # Ranking
        rank = df.groupby("usuario").size().reset_index(name="total").sort_values("total", ascending=False)
        rank.to_excel(writer, index=False, sheet_name="Ranking")
        from openpyxl.styles import Font, PatternFill, Alignment
        for ws_name in writer.sheets:
            ws = writer.sheets[ws_name]
            hfill = PatternFill(start_color="1a3a5c", end_color="1a3a5c", fill_type="solid")
            hfont = Font(color="FFFFFF", bold=True, size=10)
            for cell in ws[1]:
                cell.fill = hfill; cell.font = hfont; cell.alignment = Alignment(horizontal="center")
            for col in ws.columns:
                ml = max(len(str(c.value or "")) for c in col)
                ws.column_dimensions[col[0].column_letter].width = min(ml + 3, 50)
    output.seek(0)
    log_activity(db, "EXPORTACAO", f"Exportou produtividade XLSX ({len(rows)} registros)")
    return send_file(output, mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                     as_attachment=True, download_name="produtividade_bdgd.xlsx")

DADOS_BI_DIR = os.path.join(BASE_DIR, "DADOS_BI")

@app.route("/api/produtividade/exportar-powerbi", methods=["POST"])
@auth_required
def api_produtividade_exportar_powerbi():
    """Gera Excel com múltiplas abas para Power BI e salva em DADOS_BI."""
    db = get_db()
    rows = db.execute(
        "SELECT empresa,object_name,object_id,usuario,changed_by,event_description,event_count,primeira_data,ultima_data,ano_mes FROM bdgd_audit_corrections ORDER BY ultima_data DESC"
    ).fetchall()
    rows = [r for r in rows if not is_gis_user(r["usuario"])]
    if not rows:
        return jsonify({"ok": False, "error": "Sem dados para exportar"}), 400
    df = pd.DataFrame([dict(r) for r in rows])
    df["peso"] = df["object_name"].map(get_peso_for_object)
    df["score"] = df["event_count"].astype(int) * df["peso"]
    df["departamento"] = df["usuario"].map(lambda u: get_user_dept(u) or "—")

    os.makedirs(DADOS_BI_DIR, exist_ok=True)
    filepath = os.path.join(DADOS_BI_DIR, "produtividade_bdgd_powerbi.xlsx")
    with pd.ExcelWriter(filepath, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Geral")
        # Por Categoria
        for cat, sub in df.groupby("object_name"):
            sheet = (cat or "outros")[:31].replace("/", "_")
            sub.to_excel(writer, index=False, sheet_name=sheet)
        # Ranking por usuário
        rank = df.groupby("usuario").agg(
            departamento=("departamento", "first"),
            total=("object_id", "count"),
            score_total=("score", "sum")
        ).reset_index().sort_values("score_total", ascending=False)
        rank.to_excel(writer, index=False, sheet_name="Ranking")
        # Ranking por departamento
        dept_rank = df.groupby("departamento").agg(
            total=("object_id", "count"),
            score_total=("score", "sum"),
            usuarios=("usuario", "nunique")
        ).reset_index().sort_values("score_total", ascending=False)
        dept_rank.to_excel(writer, index=False, sheet_name="Por Departamento")
        # Pesos por categoria
        pesos_df = pd.DataFrame([
            {"categoria": k, "peso_medio": v} for k, v in CATEGORIA_PESO.items()
        ]).sort_values("peso_medio", ascending=False)
        pesos_df.to_excel(writer, index=False, sheet_name="Pesos")
        # Formatação
        from openpyxl.styles import Font, PatternFill, Alignment
        for ws_name in writer.sheets:
            ws = writer.sheets[ws_name]
            hfill = PatternFill(start_color="1a3a5c", end_color="1a3a5c", fill_type="solid")
            hfont = Font(color="FFFFFF", bold=True, size=10)
            for cell in ws[1]:
                cell.fill = hfill; cell.font = hfont; cell.alignment = Alignment(horizontal="center")
            for col in ws.columns:
                ml = max(len(str(c.value or "")) for c in col)
                ws.column_dimensions[col[0].column_letter].width = min(ml + 3, 50)
    log_activity(db, "EXPORTACAO", f"Exportou produtividade Power BI ({len(rows)} registros)")
    return jsonify({"ok": True, "arquivo": "produtividade_bdgd_powerbi.xlsx", "registros": len(rows)})

@app.route("/api/casos/exportar-powerbi", methods=["POST"])
@auth_required
def api_casos_exportar_powerbi():
    """Exporta todos os casos (erros) para Excel BI — uma aba única com coluna Categoria."""
    db = get_db()
    rows = db.execute(
        """SELECT e.id, e.categoria, e.subcategoria, e.empresa, e.municipio, e.identificador,
                  e.status, e.situacao, e.resolvido_por_bot, e.falsa_correcao,
                  e.data_criacao, e.data_atualizacao, e.justificado, e.justificativa,
                  e.dependencia, e.nota, e.latitude, e.longitude,
                  u.nome as responsavel
           FROM erros e
           LEFT JOIN users u ON e.atribuido_a = u.id
           ORDER BY e.categoria, e.empresa, e.data_criacao DESC"""
    ).fetchall()
    if not rows:
        return jsonify({"ok": False, "error": "Sem casos para exportar"}), 400

    df = pd.DataFrame([dict(r) for r in rows])

    col_rename = {
        "id": "ID", "categoria": "Categoria", "subcategoria": "Subcategoria",
        "empresa": "Empresa", "municipio": "Município", "identificador": "Identificador",
        "status": "Status", "situacao": "Situação", "resolvido_por_bot": "Resolvido por BOT",
        "falsa_correcao": "Falsa Correção", "data_criacao": "Data Criação",
        "data_atualizacao": "Data Atualização", "justificado": "Justificado",
        "justificativa": "Justificativa", "dependencia": "Dependência",
        "nota": "Nota", "latitude": "Latitude", "longitude": "Longitude",
        "responsavel": "Responsável",
    }
    df = df.rename(columns=col_rename)

    os.makedirs(DADOS_BI_DIR, exist_ok=True)
    filepath = os.path.join(DADOS_BI_DIR, "casos_bdgd.xlsx")

    with pd.ExcelWriter(filepath, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Casos BDGD")
        from openpyxl.styles import Font, PatternFill, Alignment
        ws = writer.sheets["Casos BDGD"]
        hfill = PatternFill(start_color="1a3a5c", end_color="1a3a5c", fill_type="solid")
        hfont = Font(color="FFFFFF", bold=True, size=10)
        for cell in ws[1]:
            cell.fill = hfill; cell.font = hfont; cell.alignment = Alignment(horizontal="center")
        for col in ws.columns:
            ml = max(len(str(c.value or "")) for c in col)
            ws.column_dimensions[col[0].column_letter].width = min(ml + 3, 60)

    log_activity(db, "EXPORTACAO", f"Exportou casos BI ({len(rows)} registros) → {os.path.basename(filepath)}")
    return jsonify({"ok": True, "arquivo": os.path.basename(filepath), "registros": len(rows)})

# ── STARTUP ──
if __name__ == "__main__":
    os.makedirs(os.path.join(BASE_DIR, "data"), exist_ok=True)
    os.makedirs(os.path.join(BASE_DIR, "templates"), exist_ok=True)
    os.makedirs(os.path.join(BASE_DIR, "static"), exist_ok=True)
    os.makedirs(UPLOADS_CONSUMIDOR_DIR, exist_ok=True)
    init_db()
    def _ingest_data_background():
        try:
            # Se o banco não tem erros mas já tem imports, força re-ingestão
            _db_check = _connect_db()
            _has_imports = _db_check.execute("SELECT COUNT(*) as c FROM data_imports").fetchone()["c"]
            _has_erros = _db_check.execute("SELECT COUNT(*) as c FROM erros").fetchone()["c"]
            _db_check.close()
            need_force = (_has_imports > 0 and _has_erros == 0)
            if need_force:
                print("[INGEST] Base de erros vazia com imports anteriores — forçando re-ingestão completa...")
            else:
                print("[INGEST] Iniciando ingestão de dados (xlsx) em background...")
            res = ingest_all_data(force=need_force)
            print(f"[INGEST] Concluído: {sum(1 for v in res.values() if v=='imported')} importados, {sum(1 for v in res.values() if v=='unchanged')} inalterados.")
        except Exception as e:
            print(f"[INGEST] Erro: {e}")
    threading.Thread(target=_ingest_data_background, daemon=True).start()
    threading.Thread(target=_ingest_audit_background, daemon=True).start()
    t = threading.Thread(target=snapshot_timer_loop, daemon=True); t.start()
    print(f"\n{'='*50}")
    print("  BDGD Governança - Sistema de Qualidade")
    print(f"  Última atualização: {get_last_update_time()}")
    print(f"  Acesse: http://localhost:5000")
    print(f"  Login padrão: admin / admin123")
    print(f"  Snapshots a cada 10 minutos")
    print(f"{'='*50}\n")
    app.run(debug=True, host="0.0.0.0", port=5000, use_reloader=False)
