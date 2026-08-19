# BDGD Data Pipeline

Plataforma de qualidade de dados para importar registros de ativos, identificar inconsistências, distribuir correções e medir a evolução da base geográfica.

> **Versão de portfólio:** utiliza dados fictícios e conexões externas exclusivamente por variáveis de ambiente. Credenciais e bases corporativas não são distribuídas.

## O problema que a ferramenta resolve

Uma base regulatória pode reunir milhões de objetos, diferentes empresas e regras de validação. O sistema organiza esse ciclo em um só lugar: importa snapshots, classifica erros, encaminha casos a responsáveis, registra a tratativa e produz indicadores de qualidade e produtividade.

## Fluxo ponta a ponta

1. Fontes tabulares ou conectores opcionais alimentam a área de importação.
2. O pipeline normaliza registros e cria um snapshot ativo.
3. As validações geram erros com empresa, município, categoria, objeto e localização.
4. Um operador assume o caso, resolve, justifica ou marca uma falsa correção.
5. Bots configuráveis podem executar rotinas e registrar agenda, status, saída e falhas.
6. Histórico e auditoria preservam a evolução dos objetos entre importações.
7. Dashboards e exportações entregam resultados para XLSX e Power BI.

## Módulos em detalhes

| Módulo | O que faz |
| --- | --- |
| Controle | Totais, filtros por empresa/categoria e situação atual da qualidade. |
| Casos | Detalhe de inconsistências, atribuição individual ou direcionada, resolução e justificativa. |
| Meus casos | Fila pessoal do operador e ações de tratamento. |
| Evolução | Série histórica dos erros e comparação entre snapshots. |
| Fora da BDGD | Identifica consumidores ou objetos sem correspondência e exporta o recorte. |
| Validação | Importa e consulta resultados de auditoria. |
| Identificação | Carrega resultados do processo de descoberta de erros. |
| Consumidores | Importa casos, distribui responsáveis, registra tratativas e conclui itens. |
| Bots | CRUD de scripts, agendamento, execuções e acompanhamento do resultado. |
| Fontes | Situação das bases e acionamento controlado da atualização. |
| Produtividade | Volume por usuário e período, exportação XLSX e arquivo para Power BI. |
| Usuários | Administração de contas, atividade e alteração de senha. |

## Modelo de dados

| Grupo | Entidades principais |
| --- | --- |
| Identidade | `users`, `atividade_usuarios` |
| Dados e qualidade | `registros`, `erros`, `data_imports`, `historico_snapshots` |
| Validação | `validacao_auditoria`, `identificacao_erros` |
| Automação | `bot_scripts`, `bot_schedules`, `bot_executions` |
| Consumidores | `casos_consumidor`, `tratativas_consumidor` |
| Auditoria BDGD | correções, importações e histórico bruto com chaves únicas e índices de consulta |

## Arquitetura

```mermaid
flowchart LR
    SRC[Planilhas / Bancos opcionais] --> ETL[Pandas + GeoPandas]
    ETL --> DB[(SQLite)]
    DB --> API[Flask]
    API --> OPS[Filas e tratativas]
    API --> DASH[Dashboards e mapa]
    API --> EXP[XLSX / Power BI]
```

## Stack

Python, Flask, SQLite, Pandas, NumPy, GeoPandas, Shapely, openpyxl e MapLibre GL JS.

## Executar

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install -r requirements.txt
$env:BDGD_SECRET_KEY = "chave-local"
python app.py
```

Acesse `http://localhost:5000`. Sem conexões externas, a interface e a base local continuam disponíveis.

Conectores opcionais seguem o padrão `EMPRESA_A_DB_HOST`, `EMPRESA_A_DB_SERVICE`, `EMPRESA_A_DB_USER` e `EMPRESA_A_DB_PASSWORD`, repetido para cada empresa configurada.

## Segurança e limites

Segredos, bancos locais, relatórios e artefatos de execução devem permanecer fora do Git. Em produção, o SQLite deve dar lugar a um banco gerenciado; atualizações e bots devem rodar em workers isolados, com cofre de segredos, autorização granular, logs estruturados e testes das regras de qualidade.
