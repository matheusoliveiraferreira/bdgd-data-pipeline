# BDGD Data Pipeline

Aplicação demonstrativa para ingestão, validação e acompanhamento da qualidade de dados de ativos geográficos. Reúne rotinas de ETL, indicadores operacionais e visualização cartográfica em uma interface Flask.

> Esta versão de portfólio usa dados fictícios e integrações configuradas exclusivamente por variáveis de ambiente. Credenciais, bases corporativas e artefatos de execução não fazem parte do repositório.

## Recursos

- ingestão e normalização de dados tabulares;
- identificação e acompanhamento de inconsistências;
- indicadores de produtividade e evolução;
- trilha de histórico das validações;
- visualização de registros georreferenciados com MapLibre;
- perfis administrativo e operacional;
- pipeline espacial para associação de consumidores e ativos.

## Stack

Python, Flask, SQLite, Pandas, NumPy, GeoPandas, Shapely e MapLibre GL JS.

## Executar

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install -r requirements.txt
$env:BDGD_SECRET_KEY = "chave-local"
python app.py
```

A aplicação inicia em `http://localhost:5000`.

As conexões externas opcionais usam variáveis como `EMPRESA_A_DB_HOST`, `EMPRESA_A_DB_SERVICE`, `EMPRESA_A_DB_USER` e `EMPRESA_A_DB_PASSWORD`. Sem essas configurações, as telas demonstrativas e os dados locais continuam disponíveis.

## Aviso

O servidor Flask e o armazenamento SQLite são adequados para demonstração local. Um ambiente produtivo exige servidor WSGI, banco gerenciado, gestão centralizada de segredos e testes adicionais.
