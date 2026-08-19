"""
Extração de dados de consumidores Grupo A.
Replica a lógica de scripts_grupo_a do core_sapinfra1.2 em processo único,
sem gerar arquivos intermediários.

Pipeline:
  1. Consulta Oracle Piratininga (transformadores particulares)
  2. Consulta Oracle Santa Cruz (transformadores particulares)
  3. Consulta Oracle PPART (atividades / projetos)
  4. Concatena equipamentos, formata coordenadas (EPSG:32722 -> EPSG:4326)
  5. Faz match espacial (haversine, raio 100m + tolerância de kVA)
  6. Retorna DataFrame final equivalente ao 'dados_gerais_com_equipamento.xlsx'
"""
import os
import re
import pandas as pd
import numpy as np

# ── CONFIG ──
def oracle_config(prefix):
    """Carrega uma conexão Oracle exclusivamente pelo ambiente."""
    return {
        "host": os.environ.get(f"{prefix}_DB_HOST", ""),
        "port": os.environ.get(f"{prefix}_DB_PORT", "1521"),
        "service_name": os.environ.get(f"{prefix}_DB_SERVICE", ""),
        "user": os.environ.get(f"{prefix}_DB_USER", ""),
        "password": os.environ.get(f"{prefix}_DB_PASSWORD", ""),
    }


ORACLE_PIRA = oracle_config("EMPRESA_A")
ORACLE_SANTA = oracle_config("EMPRESA_B")
ORACLE_PPART = oracle_config("EMPRESA_C")

QUERY_TRAFOS = """
SELECT
    ID, TOTAL_KVA, CPFL_NUM_OPERATIVO,
    DBMS_LOB.SUBSTR(SDO_UTIL.TO_WKTGEOMETRY(LOCATION), 4000, 1) AS LOCALIZACAO_FORMATADA,
    CUSTOMER_COUNT, OWNER_TYPE
FROM SW_GIS.OR_ED_OH_TRANSFORMER
WHERE OWNER_TYPE = 'Particular'
"""

QUERY_ATIVIDADES = """
WITH base AS (
    SELECT
        A.NR_ATIVIDADE, A.CD_PROJETO,
        A.VL_TRAFO AS POTENCIA_TRAFO,
        B.DT_PARECER AS DT_PARECER_STATUS,
        C.NM_STATUS,
        D.LATUTUDE AS LATITUDE, D.LONGITUDE,
        ROW_NUMBER() OVER (
            PARTITION BY A.NR_ATIVIDADE
            ORDER BY B.DT_PARECER DESC, A.CD_PROJETO DESC
        ) AS rn
    FROM PPART.PROJETO A
    LEFT JOIN PPART.PROJETO_STATUS B ON A.CD_PROJETO = B.CD_PROJETO
    LEFT JOIN PPART.STATUS C         ON B.CD_STATUS  = C.CD_STATUS
    LEFT JOIN PPART.PROJETO_INFORMACOES_ADICIONAIS D ON D.CD_PROJETO = A.CD_PROJETO
    WHERE A.CD_EMPRESA IN ('2', '11', '12', '13', '14', '15')
)
SELECT *
FROM base
WHERE rn = 1
  AND NM_STATUS = 'ANALISE ESTUDO DE PROTECAO APROVADA'
"""
# Observação: o original usa 'PROTEÇÃO' (com acento). Mantemos a string exata abaixo.
QUERY_ATIVIDADES = QUERY_ATIVIDADES.replace("PROTECAO", "PROTEÇÃO")

RAIO_METROS = 100
TOL_KVA = 0.0001


def _connect(cfg):
    import cx_Oracle
    dsn = cx_Oracle.makedsn(host=cfg["host"], port=cfg["port"], service_name=cfg["service_name"])
    return cx_Oracle.connect(user=cfg["user"], password=cfg["password"], dsn=dsn)


def _fetch_trafos(cfg, label):
    conn = _connect(cfg)
    try:
        df = pd.read_sql(QUERY_TRAFOS, con=conn)
    finally:
        conn.close()
    print(f"[{label}] {len(df)} transformadores")
    return df


def _fetch_atividades():
    conn = _connect(ORACLE_PPART)
    try:
        df = pd.read_sql(QUERY_ATIVIDADES, con=conn)
    finally:
        conn.close()
    print(f"[PPART] {len(df)} atividades")
    return df


def _extrair_primeira_coordenada(geom):
    if pd.isna(geom):
        return None, None
    g = str(geom)
    m = re.search(r'POINT\s*\(\s*([-\d\.]+)\s+([-\d\.]+)\s*\)', g)
    if m:
        return float(m.group(1)), float(m.group(2))
    m = re.search(r'MULTILINESTRING\s*\(\(\s*([^\)]+)\)\)', g)
    if m:
        primeiro = m.group(1).split(",")[0].strip().split()
        if len(primeiro) == 2:
            return float(primeiro[0]), float(primeiro[1])
    return None, None


def _formatar_coordenadas(equip):
    """Converte LOCALIZACAO_FORMATADA (EPSG:32722, em centímetros) para LAT/LON (EPSG:4326)."""
    from pyproj import Transformer
    df = equip.copy()
    coords = df["LOCALIZACAO_FORMATADA"].apply(lambda x: pd.Series(_extrair_primeira_coordenada(x)))
    df[["e_cm", "n_cm"]] = coords
    mask = df["e_cm"].notna() & df["n_cm"].notna()
    transformer = Transformer.from_crs("EPSG:32722", "EPSG:4326", always_xy=True)
    east_m = df.loc[mask, "e_cm"] / 100.0
    north_m = df.loc[mask, "n_cm"] / 100.0
    lon, lat = transformer.transform(east_m.values, north_m.values)
    df.loc[mask, "LATITUDE"] = lat
    df.loc[mask, "LONGITUDE"] = lon
    df.loc[mask, "COORDENADAS"] = (
        df.loc[mask, "LONGITUDE"].astype(str) + ";" + df.loc[mask, "LATITUDE"].astype(str)
    )
    return df


def _haversine_m(lat1, lon1, lat2, lon2):
    R = 6371000.0
    lat1 = np.radians(lat1); lon1 = np.radians(lon1)
    lat2 = np.radians(lat2); lon2 = np.radians(lon2)
    dlat = lat2 - lat1; dlon = lon2 - lon1
    a = np.sin(dlat / 2.0) ** 2 + np.cos(lat1) * np.cos(lat2) * (np.sin(dlon / 2.0) ** 2)
    c = 2 * np.arctan2(np.sqrt(a), np.sqrt(1 - a))
    return R * c


def _to_num(s):
    return pd.to_numeric(s, errors="coerce")


def _buffer_match(gerais, equip):
    """Para cada atividade, encontra o equipamento mais próximo (mesmo kVA, raio <=100m)."""
    gerais = gerais.copy()
    equip = equip.copy()

    gerais["LATITUDE"] = _to_num(gerais["LATITUDE"])
    gerais["LONGITUDE"] = _to_num(gerais["LONGITUDE"])
    gerais["POTENCIA_TRAFO"] = _to_num(gerais["POTENCIA_TRAFO"])

    equip["LATITUDE"] = _to_num(equip["LATITUDE"])
    equip["LONGITUDE"] = _to_num(equip["LONGITUDE"])
    equip["TOTAL_KVA"] = _to_num(equip["TOTAL_KVA"])
    equip["CUSTOMER_COUNT"] = pd.to_numeric(equip.get("CUSTOMER_COUNT"), errors="coerce").fillna(0).astype(int)
    equip = equip[equip["CUSTOMER_COUNT"] == 0].copy()

    gerais = gerais.dropna(subset=["LATITUDE", "LONGITUDE", "POTENCIA_TRAFO"]).copy()
    equip = equip.dropna(subset=["LATITUDE", "LONGITUDE", "TOTAL_KVA"]).copy()

    def kva_key(x): return np.round(x, 4)
    equip["_KVAKEY"] = equip["TOTAL_KVA"].apply(kva_key)
    gerais["_KVAKEY"] = gerais["POTENCIA_TRAFO"].apply(kva_key)

    equip_groups = {k: df for k, df in equip.groupby("_KVAKEY", sort=False)}

    out_cols = ["EQ_ID", "EQ_CPFL_NUM_OPERATIVO", "EQ_TOTAL_KVA",
                "EQ_LATITUDE", "EQ_LONGITUDE", "EQ_COORDENADAS", "DIST_METROS"]
    for c in out_cols:
        gerais[c] = np.nan

    for idx, row in gerais.iterrows():
        cand = equip_groups.get(row["_KVAKEY"])
        if cand is None or cand.empty:
            continue
        cand2 = cand[np.abs(cand["TOTAL_KVA"] - row["POTENCIA_TRAFO"]) <= TOL_KVA]
        if cand2.empty:
            continue
        d = _haversine_m(row["LATITUDE"], row["LONGITUDE"],
                         cand2["LATITUDE"].to_numpy(), cand2["LONGITUDE"].to_numpy())
        min_pos = int(np.argmin(d))
        min_dist = float(d[min_pos])
        if min_dist <= RAIO_METROS:
            chosen = cand2.iloc[min_pos]
            gerais.at[idx, "EQ_ID"] = chosen.get("ID")
            gerais.at[idx, "EQ_CPFL_NUM_OPERATIVO"] = chosen.get("CPFL_NUM_OPERATIVO")
            gerais.at[idx, "EQ_TOTAL_KVA"] = chosen.get("TOTAL_KVA")
            gerais.at[idx, "EQ_LATITUDE"] = chosen.get("LATITUDE")
            gerais.at[idx, "EQ_LONGITUDE"] = chosen.get("LONGITUDE")
            gerais.at[idx, "EQ_COORDENADAS"] = chosen.get("COORDENADAS")
            gerais.at[idx, "DIST_METROS"] = min_dist

    gerais.drop(columns=["_KVAKEY"], inplace=True, errors="ignore")
    return gerais


def extrair_dados_consumidores():
    """
    Executa o pipeline completo e retorna o DataFrame final
    (equivalente a dados_gerais_com_equipamento.xlsx).
    """
    pira = _fetch_trafos(ORACLE_PIRA, "PIRA")
    santa = _fetch_trafos(ORACLE_SANTA, "SANTA")
    equip = pd.concat([pira, santa], ignore_index=True)
    equip = _formatar_coordenadas(equip)

    atividades = _fetch_atividades()
    final = _buffer_match(atividades, equip)
    print(f"[FINAL] {len(final)} linhas | com equipamento: {final['EQ_ID'].notna().sum()}")
    return final


if __name__ == "__main__":
    df = extrair_dados_consumidores()
    print(df.head())
