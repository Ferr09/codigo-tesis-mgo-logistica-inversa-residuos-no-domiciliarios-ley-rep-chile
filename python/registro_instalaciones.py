#!/usr/bin/env python3
"""Registro unico de instalaciones (generadores, IRAR, gestores y destinatarios) con coordenadas.

Cruza por ID Ventanilla Unica (id_vu) las bases descargadas del RETC que estan en data/geo/:
  - establecimientos_registrados_ventanilla_unica/  registro oficial de establecimientos (con calle)
  - irar_residuos_no_peligrosos/                    declaraciones de IRAR (2020-2024)
  - destinatarios_finales_residuos_no_peligrosos/   declaraciones de destinatarios finales (2014-2024)
  - gestores_destinatarios_residuos_no_peligrosos/  declaraciones de gestores destinatarios (2025)
  - data/raw/gi-sinader-*.xlsx                      declaraciones de generadores (2014-2025)

Salida: data/geo/registro_instalaciones.csv, una fila por id_vu con:
  nombre, razon_social, rut, calle, comuna, region, lat, lon, fuente_coordenada,
  roles (generador / IRAR / destinatario / gestor), anios declarados, numero de fuentes con
  coordenadas, distancia maxima entre fuentes (km) y alertas de calidad.

Coordenada elegida, por prioridad:
  1. registro oficial de Ventanilla Unica
  2. la declarada por la propia instalacion como IRAR, gestor o destinatario (la mas reciente)
  3. la declarada como generador (la mas reciente)
Solo se aceptan coordenadas dentro de Chile continental o insular.

Uso:
  python python/registro_instalaciones.py
(la primera vez lee ~250 MB; se guarda un cache en .cache/)
"""
import glob, math, os, pickle, unicodedata
import pandas as pd

GEO = os.path.join("data", "geo")
RAW = os.path.join("data", "raw")
OUT = os.path.join(GEO, "registro_instalaciones.csv")
CACHE = os.path.join(".cache", "registro_fuentes.pkl")
PRIORIDAD = {"registro_vu": 0, "irar": 1, "gestor": 1, "destinatario": 1, "generador": 2}

# nombres de columna equivalentes en las distintas versiones de las bases
ALIAS = {
    "id_vu": ["id_vu", "id ventanilla única", "id establecimiento (vu)"],
    "nombre": ["nombre_establecimiento", "nombre de establecimiento", "nombre establecimiento"],
    "razon_social": ["razon_social", "razón social"],
    "rut": ["rut_razon_social", "rut"],
    "comuna": ["comuna"],
    "region": ["region", "región"],
    "calle": ["calle"],
    "lat": ["latitud", "latitude"],
    "lon": ["longitud", "longitude"],
    "anio": ["año", "a�o", "ano"],
}


def norm(s):
    return unicodedata.normalize("NFKD", str(s)).encode("ascii", "ignore").decode().upper().strip()


def leer(path):
    if path.lower().endswith(".csv"):
        for enc in ("utf-8-sig", "latin1"):
            try:
                return pd.read_csv(path, sep=";", dtype=str, encoding=enc, low_memory=False)
            except UnicodeDecodeError:
                continue
    xl = pd.ExcelFile(path)
    return xl.parse("Datos" if "Datos" in xl.sheet_names else xl.sheet_names[0], dtype=str)


def num(s):
    return pd.to_numeric(s.astype(str).str.strip().str.replace(",", ".", regex=False), errors="coerce")


def estandarizar(df, fuente):
    cols = {c.strip().lower(): c for c in df.columns}
    out = pd.DataFrame(index=df.index)
    for k, alts in ALIAS.items():
        src = next((cols[a] for a in alts if a in cols), None)
        out[k] = df[src] if src is not None else None
    out["id_vu"] = out["id_vu"].astype(str).str.strip().str.replace(r"\.0$", "", regex=True)
    out = out[out["id_vu"].str.fullmatch(r"\d+")]
    out["lat"], out["lon"] = num(out["lat"]), num(out["lon"])
    # lat/lon invertidas
    inv = out["lat"].lt(-60) & out["lon"].between(-60, -15)
    out.loc[inv, ["lat", "lon"]] = out.loc[inv, ["lon", "lat"]].values
    ok = out["lat"].between(-56.5, -17.4) & out["lon"].between(-110, -66)
    out.loc[~ok, ["lat", "lon"]] = None
    out["anio"] = num(out["anio"])
    out["fuente"] = fuente
    # una fila por (id_vu, coordenada) para no cargar millones de filas repetidas
    agg = (out.groupby(["id_vu", "lat", "lon"], dropna=False)
              .agg(nombre=("nombre", "last"), razon_social=("razon_social", "last"), rut=("rut", "last"),
                   comuna=("comuna", "last"), region=("region", "last"), calle=("calle", "last"),
                   anio_min=("anio", "min"), anio_max=("anio", "max"), n=("id_vu", "size"))
              .reset_index())
    agg["fuente"] = fuente
    return agg


def fuentes():
    files = []
    files += [(f, "registro_vu") for f in glob.glob(os.path.join(GEO, "establecimientos_registrados_ventanilla_unica", "*.xls*"))]
    files += [(f, "irar") for f in glob.glob(os.path.join(GEO, "irar_residuos_no_peligrosos", "*"))]
    files += [(f, "gestor") for f in glob.glob(os.path.join(GEO, "gestores_destinatarios_residuos_no_peligrosos", "*"))]
    # la v3 2014-2017 solo trae UTM y repite lo que ya traen los df-sinader-2014..2017
    files += [(f, "destinatario") for f in glob.glob(os.path.join(GEO, "destinatarios_finales_residuos_no_peligrosos", "*"))
              if "v3" not in os.path.basename(f)]
    files += [(f, "generador") for f in glob.glob(os.path.join(RAW, "gi-sinader-*.xlsx"))]
    return sorted(f for f in files if f[0].lower().endswith((".csv", ".xlsx", ".xls")))


def cargar():
    files = fuentes()
    stamp = [(os.path.basename(f), os.path.getsize(f)) for f, _ in files]
    if os.path.exists(CACHE):
        with open(CACHE, "rb") as fh:
            saved = pickle.load(fh)
        if saved["stamp"] == stamp:
            print("Usando cache", CACHE)
            return saved["data"]
    parts = []
    for f, src in files:
        print(f"Leyendo [{src}] {os.path.basename(f)} ...", flush=True)
        parts.append(estandarizar(leer(f), src))
    data = pd.concat(parts, ignore_index=True)
    os.makedirs(os.path.dirname(CACHE), exist_ok=True)
    with open(CACHE, "wb") as fh:
        pickle.dump({"stamp": stamp, "data": data}, fh)
    return data


def km(la1, lo1, la2, lo2):
    la1, lo1, la2, lo2 = map(math.radians, (la1, lo1, la2, lo2))
    h = math.sin((la2 - la1) / 2) ** 2 + math.cos(la1) * math.cos(la2) * math.sin((lo2 - lo1) / 2) ** 2
    return 12742 * math.asin(math.sqrt(h))


def primero(serie):
    s = serie.dropna()
    s = s[s.astype(str).str.strip().ne("") & s.astype(str).str.lower().ne("nan")]
    return s.iloc[0] if len(s) else None


def construir(data):
    data = data.copy()
    data["prio"] = data["fuente"].map(PRIORIDAD)
    # orden: prioridad de la fuente y, dentro de ella, lo mas reciente y mas repetido
    data = data.sort_values(["id_vu", "prio", "anio_max", "n"], ascending=[True, True, False, False])
    rows = []
    for k, g in data.groupby("id_vu", sort=False):
        con = g.dropna(subset=["lat", "lon"])
        if len(con):
            best = con.iloc[0]
            lat, lon, fuente = best["lat"], best["lon"], best["fuente"]
            dists = [km(lat, lon, a, b) for a, b in zip(con["lat"], con["lon"])]
            dmax = max(dists)
            n_coord = con[["lat", "lon"]].round(3).drop_duplicates().shape[0]
        else:
            lat = lon = None; fuente = "sin coordenada"; dmax = None; n_coord = 0
        reg = g[g["fuente"] == "registro_vu"]
        roles = sorted(set(g["fuente"]) - {"registro_vu"})
        alertas = []
        if dmax is not None and dmax > 20:
            alertas.append(f"coordenadas discrepantes ({dmax:.0f} km)")
        if not len(reg):
            alertas.append("no esta en el registro de Ventanilla Unica")
        comunas = {norm(c) for c in g["comuna"].dropna() if str(c).strip()}
        if len(comunas) > 1:
            alertas.append("comuna distinta entre fuentes")
        rows.append(dict(
            id_vu=k,
            nombre=primero(g["nombre"]), razon_social=primero(g["razon_social"]), rut=primero(g["rut"]),
            calle=primero(reg["calle"]) if len(reg) else None,
            comuna=primero(g["comuna"]), region=primero(g["region"]),
            lat=lat, lon=lon, fuente_coordenada=fuente,
            roles=" | ".join(roles), en_registro_vu=bool(len(reg)),
            anio_min=g["anio_min"].min(), anio_max=g["anio_max"].max(),
            n_coordenadas_distintas=n_coord, dist_max_km=None if dmax is None else round(dmax, 1),
            alertas="; ".join(alertas)))
    reg = pd.DataFrame(rows)
    for c in ("anio_min", "anio_max"):
        reg[c] = reg[c].astype("Int64")
    reg["lat"] = reg["lat"].round(6)
    reg["lon"] = reg["lon"].round(6)
    return reg


def main():
    reg = construir(cargar())
    reg.to_csv(OUT, index=False, encoding="utf-8-sig")
    print(f"\n{len(reg)} instalaciones -> {OUT}")
    print(reg["fuente_coordenada"].value_counts().to_string())
    print("\nPor rol (una instalacion puede tener varios):")
    for r in ("generador", "irar", "destinatario", "gestor"):
        m = reg["roles"].str.contains(r)
        print(f"  {r:13s} {m.sum():6d}  con coordenada: {reg.loc[m, 'lat'].notna().mean():.1%}")
    print("\nAlertas:")
    for a in ("discrepantes", "no esta en el registro", "comuna distinta"):
        print(f"  {a:25s} {reg['alertas'].str.contains(a).sum()}")


if __name__ == "__main__":
    main()
