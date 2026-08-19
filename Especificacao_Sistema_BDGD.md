# Sistema de Governança de Qualidade BDGD
## Especificação Técnica do Sistema – v1.0 | Março 2026

---

## 1. Objetivo

Aplicação web para **monitoramento, gestão e tratamento de erros** da BDGD (Base de Dados Geográfica da Distribuição), consolidando dados do **Oracle Database** e do **GSA (Geospatial Analytics)**, com execução em servidor local da empresa.

---

## 2. Arquitetura do Sistema

```
┌─────────────────────────────────────────────────────────────┐
│                        FRONTEND                             │
│         HTML + Bootstrap + DataTables + Chart.js            │
└────────────────────────┬────────────────────────────────────┘
                         │ HTTP / REST API
┌────────────────────────▼────────────────────────────────────┐
│                        BACKEND                              │
│              Python + FastAPI / Flask                       │
│         SQLAlchemy · Pandas · APScheduler                   │
└────────────┬─────────────────────────────┬──────────────────┘
             │                             │
  ┌──────────▼──────────┐    ┌─────────────▼──────────────┐
  │   Banco Aplicação   │    │      ETL Diário             │
  │       SQLite        │    │  Oracle DB + GSA → Processo │
  │  (histórico/status) │    │  de Comparação e Status     │
  └─────────────────────┘    └────────────────────────────┘
```

---

## 3. Stack Tecnológico

| Camada | Tecnologia |
|--------|-----------|
| Backend | Python 3.10+, FastAPI ou Flask |
| ORM | SQLAlchemy |
| ETL | Pandas, cx_Oracle / python-oracledb |
| Agendamento | APScheduler (job diário) |
| Exportação | openpyxl, csv |
| Banco Aplicação | **SQLite** (banco local da máquina servidor) |
| Frontend | HTML5, Bootstrap 5, DataTables.js, Chart.js |
| Templates | Jinja2 |
| Deploy Linux | Gunicorn + Nginx |
| Deploy Windows | NSSM + Python como serviço Windows |

---

## 4. Módulos da Aplicação

### 4.1 ETL – Extração, Transformação e Carga (Diário)

```
1. Executar queries no Oracle Database (17 categorias)
2. Importar arquivos de saída do GSA
3. Padronizar campos para esquema único
4. Comparar com registros existentes no banco da aplicação
5. Classificar status de cada erro
6. Atualizar banco da aplicação
7. Registrar log de execução
```

### 4.2 Dashboard Gerencial

Indicadores exibidos na tela inicial:

- Total de erros ativos
- Erros novos no período
- Erros resolvidos
- Erros antigos (> 30 dias)
- Erros por categoria (gráfico de barras)
- Erros por regional (gráfico de pizza)
- Erros por município (ranking)
- Evolução histórica mensal (gráfico de linha)

### 4.3 Tela Operacional (por categoria)

Tabela com colunas:

| Campo | Descrição |
|-------|-----------|
| ID | Identificador único do registro |
| Tipo de Erro | Descrição do erro |
| Equipamento | Identificador do objeto/equipamento |
| Alimentador | Código do alimentador |
| Município | Município do erro |
| Regional | Regional responsável |
| Data Detecção | Primeira ocorrência |
| Data Atualização | Última atualização |
| Status | NOVO / ATIVO / ANTIGO / RECORRENTE / RESOLVIDO |
| Em Tratativa Por | Usuário responsável pelo tratamento atual |

Filtros disponíveis: Tipo de erro · Município · Regional · Alimentador · Status · Período · **Em Tratativa Por**

> **Filtro especial "Em Tratativa Por":** permite selecionar um usuário específico ou a opção
> **"Sem usuário atribuído"** para visualizar apenas os erros que ainda não possuem responsável definido.

### 4.4 Exportação de Dados

- Exportar tabela filtrada para **Excel (.xlsx)**
- Exportar tabela filtrada para **CSV**

### 4.5 Histórico de Erros

Cada erro possui timeline:
- Data de detecção
- Datas de atualização de status
- Data de resolução
- Usuário responsável pela resolução

### 4.6 Sistema de Alertas

Alertas configuráveis:
- Erro aberto há mais de 30 / 60 / 90 dias
- Aumento repentino de erros em determinada regional/município
- Erro crítico em equipamento específico

Alertas exibidos no dashboard (banner / badge de notificação).

### 4.7 Sistema de Busca

Busca global por:
- Número do equipamento / poste
- Alimentador
- Município
- Tipo de erro

### 4.8 Ranking de Desempenho

- Regionais com maior número de erros ativos
- Municípios com maior concentração de erros
- Usuários com mais erros resolvidos

---

## 5. Modelo de Dados

### 5.1 Tabela `erros`

```sql
CREATE TABLE erros (
    id                INTEGER PRIMARY KEY AUTOINCREMENT,
    tipo_erro         TEXT,
    categoria         TEXT,
    tabela_origem     TEXT,
    id_equipamento    TEXT,
    alimentador       TEXT,
    municipio         TEXT,
    regional          TEXT,
    data_deteccao     DATE,
    data_resolucao    DATE,
    status            TEXT,              -- NOVO | ATIVO | ANTIGO | RECORRENTE | RESOLVIDO
    usuario_resolucao TEXT,
    usuario_tratativa TEXT,              -- usuário atualmente responsável pelo tratamento (NULL = sem atribuição)
    data_atualizacao  DATETIME DEFAULT CURRENT_TIMESTAMP
);
```

### 5.2 Tabela `historico_erros`

```sql
CREATE TABLE historico_erros (
    id          INTEGER PRIMARY KEY AUTOINCREMENT,
    erro_id     INTEGER REFERENCES erros(id),
    status_ant  TEXT,
    status_novo TEXT,
    data_evento DATETIME DEFAULT CURRENT_TIMESTAMP,
    usuario     TEXT,
    observacao  TEXT
);
```

### 5.3 Tabela `usuarios`

```sql
CREATE TABLE usuarios (
    id        INTEGER PRIMARY KEY AUTOINCREMENT,
    nome      TEXT,
    login     TEXT UNIQUE,
    perfil    TEXT,              -- ADMINISTRADOR | GESTOR | OPERACIONAL
    ativo     INTEGER DEFAULT 1, -- 1 = ativo, 0 = inativo
    criado_em DATETIME DEFAULT CURRENT_TIMESTAMP
);
```

### 5.4 Tabela `auditoria`

```sql
CREATE TABLE auditoria (
    id        INTEGER PRIMARY KEY AUTOINCREMENT,
    usuario   TEXT,
    acao      TEXT,
    detalhe   TEXT,
    data_hora DATETIME DEFAULT CURRENT_TIMESTAMP,
    ip        TEXT
);
```

### 5.5 Tabela `metricas_historicas`

```sql
CREATE TABLE metricas_historicas (
    id             INTEGER PRIMARY KEY AUTOINCREMENT,
    data_ref       DATE,
    categoria      TEXT,
    qtd_novo       INTEGER,
    qtd_ativo      INTEGER,
    qtd_antigo     INTEGER,
    qtd_recorrente INTEGER,
    qtd_resolvido  INTEGER
);
```

---

## 6. Regras de Negócio – Classificação de Status

| Status | Regra |
|--------|-------|
| **NOVO** | Aparece na extração atual e **não existe** no banco da aplicação |
| **ATIVO** | Aparece na extração atual, já existe no banco, ≤ 30 dias sem resolução |
| **ANTIGO** | Aparece na extração atual, já existe no banco, **> 30 dias** sem resolução |
| **RECORRENTE** | Aparece na extração atual, porém já havia sido marcado como RESOLVIDO anteriormente |
| **RESOLVIDO** | Estava no banco como ativo/antigo mas **não aparece** mais na extração atual |

### Faixas de Antiguidade (para relatórios)

| Faixa | Critério |
|-------|---------|
| Recente | 0 – 30 dias |
| Intermediário | 31 – 60 dias |
| Crítico | 61 – 90 dias |
| Muito Crítico | > 90 dias |

---

## 7. Categorias de Erro Monitoradas (17)

| # | Categoria |
|---|-----------|
| 1 | Erros_Consumidor |
| 2 | Erros_Iluminacao_Publica |
| 3 | Erros_Poste |
| 4 | Erros_Posto_Capacitor |
| 5 | Erros_Posto_Chave |
| 6 | Erros_Posto_Chave_Fusivel |
| 7 | Erros_Posto_Chave_Subterranea |
| 8 | Erros_Posto_Fusivel_SC |
| 9 | Erros_Posto_Regulador_Tensao |
| 10 | Erros_Posto_Religador |
| 11 | Erros_Posto_Trafo |
| 12 | Erros_Posto_Trafo_Subt |
| 13 | Erros_Ramal |
| 14 | Erros_Ramal_Subterraneo |
| 15 | Erros_Vao_Primario |
| 16 | Erros_Vao_Secundario |
| 17 | Erros_Vao_Secundario_Subt |

---

## 8. Perfis de Usuário e Permissões

| Funcionalidade | Administrador | Gestor | Operacional |
|----------------|:---:|:---:|:---:|
| Ver dashboard | ✅ | ✅ | ✅ |
| Ver erros operacionais | ✅ | ✅ | ✅ |
| Filtrar e pesquisar | ✅ | ✅ | ✅ |
| Exportar Excel/CSV | ✅ | ✅ | ✅ |
| Ver histórico de erros | ✅ | ✅ | ✅ |
| Ver ranking | ✅ | ✅ | ❌ |
| Configurar alertas | ✅ | ✅ | ❌ |
| Gerenciar usuários | ✅ | ❌ | ❌ |
| Ver auditoria | ✅ | ❌ | ❌ |
| Executar ETL manual | ✅ | ❌ | ❌ |

---

## 9. Identificação do Usuário Responsável pela Resolução

Quando um erro passa para status **RESOLVIDO**, o sistema consulta campos de auditoria do Oracle:

```sql
-- Exemplo de query de auditoria Oracle
SELECT
    id_equipamento,
    usuario_alteracao,
    data_alteracao
FROM tabela_auditoria_oracle
WHERE id_equipamento = :id_equipamento
  AND data_alteracao >= :data_ultima_execucao
ORDER BY data_alteracao DESC
FETCH FIRST 1 ROW ONLY;
```

O `usuario_alteracao` e `data_alteracao` são registrados no banco da aplicação no campo `usuario_resolucao` e no `historico_erros`.

---

## 10. Estrutura de Diretórios do Projeto

```
bdgd-qualidade/
├── app/
│   ├── __init__.py
│   ├── main.py               # Ponto de entrada FastAPI/Flask
│   ├── config.py             # Configurações (DB, Oracle, GSA)
│   ├── models/
│   │   ├── erros.py
│   │   ├── usuarios.py
│   │   └── auditoria.py
│   ├── routes/
│   │   ├── dashboard.py
│   │   ├── operacional.py
│   │   ├── exportacao.py
│   │   └── usuarios.py
│   ├── services/
│   │   ├── etl_oracle.py     # Extração Oracle
│   │   ├── etl_gsa.py        # Importação GSA
│   │   ├── classificador.py  # Lógica de status
│   │   └── alertas.py
│   ├── templates/
│   │   ├── base.html
│   │   ├── dashboard.html
│   │   ├── operacional.html
│   │   └── historico.html
│   └── static/
│       ├── css/
│       └── js/
├── etl/
│   ├── queries/              # Queries Oracle por categoria
│   └── scheduler.py          # Job diário
├── data/
│   └── bdgd.db               # Arquivo SQLite (banco local)
├── tests/
├── requirements.txt
├── .env                      # Variáveis de ambiente (não versionar)
└── README.md
```

---

## 11. Configuração de Deploy (Máquina Local como Servidor)

> **Definição de ambiente:** toda a aplicação roda em uma máquina local Windows ou Linux da empresa.
> O banco de dados é um arquivo SQLite (`data/bdgd.db`) na própria máquina, sem necessidade de
> instalar um servidor de banco de dados separado.

### Windows (Máquina Local)

```powershell
# 1. Instalar dependências
pip install -r requirements.txt

# 2. Configurar variáveis de ambiente
copy .env.example .env

# 3. O banco SQLite é criado automaticamente na primeira execução
#    Arquivo gerado em: data/bdgd.db

# 4. Iniciar a aplicação diretamente
python app/main.py

# 5. Registrar como serviço Windows (execução automática) com NSSM
nssm install BDGD-Qualidade python app/main.py
nssm start BDGD-Qualidade
```

### Linux (Máquina Local)

```bash
# 1. Instalar dependências
pip install -r requirements.txt

# 2. Configurar variáveis de ambiente
cp .env.example .env

# 3. Iniciar com Gunicorn
gunicorn -w 4 -b 0.0.0.0:8000 app.main:app

# 4. Nginx como proxy reverso (opcional)
server {
    listen 80;
    server_name bdgd.empresa.local;
    location / { proxy_pass http://127.0.0.1:8000; }
}
```

**Notas sobre o SQLite em produção local:**
- Suporta múltiplos leitores simultâneos sem configuração adicional
- Recomenda-se habilitar `WAL mode` para melhor concorrência: `PRAGMA journal_mode=WAL;`
- Fazer backup periódico do arquivo `data/bdgd.db` (script diário de cópia)

---

## 12. Auditoria

Ações registradas automaticamente:

- Login / logout de usuários
- Exportação de dados (quem exportou, filtros aplicados, timestamp)
- Execução do ETL (manual ou automático)
- Atualização manual de status de erros
- Criação / inativação de usuários

---

## 13. Benefícios Esperados

| Benefício | Métrica de Sucesso |
|-----------|-------------------|
| Redução de erros BDGD | Queda no total de erros ATIVOS mês a mês |
| Visibilidade gerencial | Dashboard atualizado diariamente |
| Velocidade operacional | Tempo médio de resolução (TM_RES) monitorado |
| Monitoramento contínuo | ETL automático diário sem intervenção manual |
| Rastreabilidade | 100% dos erros resolvidos com usuário identificado |

---

*Sistema de Governança de Qualidade BDGD · Especificação Técnica v1.0 · Março 2026*
