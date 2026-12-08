#!/usr/bin/env python3
"""Mapa interactivo de la red generador -> IRAR -> planta / disposicion final (SINADER).

Lee todos los archivos gi-sinader-*.xlsx, une los anios y genera en --out:
  - mapa_IRAR.html            mapa Leaflet sobre OpenStreetMap con tres tipos de nodo
                              (generadores, IRAR, plantas y disposicion final) y los dos
                              tramos de flujo; filtros por anio, material y toneladas
  - irar_tabla.csv            una fila por IRAR, con toneladas recibidas por anio
  - flujos_generador_irar.csv tramo 1: (anio, generador, IRAR, material, toneladas)
  - flujos_irar_destino.csv   tramo 2: (anio, IRAR, destino, tipo_destino, material, toneladas)
  - resumen_tramo2.csv        por anio: toneladas recibidas por las IRAR y cuanto tiene destino declarado

Ubicacion de cada instalacion, en este orden de prioridad:
  1. correcciones manuales en data/geo/coordenadas_instalaciones.csv (fuente = manual)
  2. data/geo/registro_instalaciones.csv (python/registro_instalaciones.py: registro de
     Ventanilla Unica y declaraciones RETC de IRAR, gestores, destinatarios y generadores)
  3. geocodificadas con python/geocodificar.py (Nominatim)
  4. exacta: la instalacion declara como generador en data/raw y trae lat/lon
  5. centroide de su comuna, calculado con los generadores de esa comuna
Ademas se escribe data/geo/instalaciones_sin_coordenadas.csv, la lista que geocodificar.py
intenta resolver.

Uso:
  python python/irar_map.py --data-dir data/raw --out outputs/mapas
La primera lectura de los .xlsx es lenta; se guarda un cache en .cache/ para las siguientes.
"""
import argparse, glob, json, os, pickle, random, unicodedata
import pandas as pd

CACHE_VERSION = 3
COLS = ["año", "id_vu", "nombre_establecimiento", "razon_social", "rubro", "comuna", "region",
        "latitud", "longitud", "cantidad_toneladas", "tratamiento_n1_name", "tratamiento_n2_name",
        "tratamiento_n3_name", "ler", "trazabilidad__id_vu", "trazabilidad__nombre_establecimiento",
        "trazabilidad__razon_social", "trazabilidad__comuna", "trazabilidad__region", "es_outlier"]
DEST = ["trazabilidad__id_vu", "trazabilidad__nombre_establecimiento", "trazabilidad__razon_social",
        "trazabilidad__comuna", "trazabilidad__region"]

MATS = ["Papel y cartón", "Metales", "Plásticos", "Madera", "Aceites y grasas",
        "Vidrio", "Neumáticos", "Rechazo de clasificación", "Otros"]
MAT_COLORS = ["#2b7bba", "#6b7280", "#d97706", "#8b5a2b", "#9333ea", "#0d9488", "#111827", "#be185d", "#9ca3af"]
RECHAZO = 7
# respaldo por codigo LER (6 digitos) cuando el tratamiento no indica el material
LER_MAT = {"150101": 0, "191201": 0, "200101": 0, "030308": 0,
           "150104": 1, "191202": 1, "191203": 1, "200140": 1, "170405": 1, "170407": 1,
           "150102": 2, "191204": 2, "200139": 2, "170203": 2,
           "150103": 3, "191207": 3, "200138": 3, "170201": 3, "030105": 3,
           "200125": 4, "150107": 5, "191205": 5, "200102": 5, "170202": 5, "160103": 6}
TIPOS = ["IRAR", "Planta (valorización)", "Disposición final", "Otro"]
GEO_FILE = os.path.join("data", "geo", "coordenadas_instalaciones.csv")
REG_FILE = os.path.join("data", "geo", "registro_instalaciones.csv")
PEND_FILE = os.path.join("data", "geo", "instalaciones_sin_coordenadas.csv")


def norm(s):
    s = unicodedata.normalize("NFKD", str(s)).encode("ascii", "ignore").decode()
    return s.upper().strip()


def material(n3, ler):
    s = norm(n3).lower()
    for key, i in (("papel", 0), ("carton", 0), ("metal", 1), ("chatarra", 1), ("plastic", 2),
                   ("madera", 3), ("aceite", 4), ("vidrio", 5), ("neumatico", 6)):
        if key in s:
            return i
    code = ler6(ler)
    if code.startswith("1912"):      # residuos del tratamiento mecanico (clasificacion) sin material propio
        return RECHAZO
    return LER_MAT.get(code, len(MATS) - 1)


def ler6(ler):
    return "".join(ch for ch in str(ler)[:9] if ch.isdigit())[:6]


def tipo(n1, n2):
    n1, n2 = norm(n1), norm(n2)
    if "I.R.A.R" in n2:
        return 0
    if "VALORIZ" in n1 or "RECICLAJE" in n1:
        return 1
    if "ELIMINACION" in n1:
        return 2
    return 3


def read_file(path):
    """Devuelve (coordenadas de declarantes, flujos agregados por par origen-destino)."""
    print("Leyendo", os.path.basename(path), "...", flush=True)
    xl = pd.ExcelFile(path)
    sheet = "Datos" if "Datos" in xl.sheet_names else xl.sheet_names[0]
    df = xl.parse(sheet, dtype=str, usecols=lambda c: c.strip().lower() in COLS)
    df.columns = [c.strip().lower() for c in df.columns]
    for c in COLS:
        if c not in df:
            df[c] = None
    df["lat"] = pd.to_numeric(df["latitud"], errors="coerce")
    df["lon"] = pd.to_numeric(df["longitud"], errors="coerce")
    df["t"] = pd.to_numeric(df["cantidad_toneladas"].str.replace(",", ".", regex=False), errors="coerce")
    df["anio"] = pd.to_numeric(df["año"], errors="coerce")
    coords = (df.dropna(subset=["lat", "lon"])
                [["id_vu", "nombre_establecimiento", "razon_social", "rubro", "comuna", "region", "lat", "lon"]]
                .drop_duplicates())
    ok = (df["es_outlier"].fillna("0") != "1") & (df["t"] > 0) & df["anio"].notna() & df["trazabilidad__id_vu"].notna()
    df = df[ok].copy()
    df["tipo"] = [tipo(a, b) for a, b in zip(df["tratamiento_n1_name"], df["tratamiento_n2_name"])]
    df["mat"] = [material(a, b) for a, b in zip(df["tratamiento_n3_name"], df["ler"])]
    for c in DEST:
        df[c] = df[c].fillna("")
    df["ler6"] = df["ler"].map(ler6)
    flows = df.groupby(["anio", "id_vu", "tipo", "mat", "ler6"] + DEST, as_index=False)["t"].sum()
    return coords, flows


def load(data_dir, pattern, cache_dir):
    files = sorted(glob.glob(os.path.join(data_dir, pattern)))
    if not files:
        raise SystemExit(f"No hay archivos {pattern} en {data_dir}")
    stamp = [CACHE_VERSION] + [(os.path.basename(f), os.path.getsize(f)) for f in files]
    cache = os.path.join(cache_dir, "sinader_red.pkl")
    if os.path.exists(cache):
        with open(cache, "rb") as f:
            saved = pickle.load(f)
        if saved["stamp"] == stamp:
            print("Usando cache", cache)
            return saved["coords"], saved["flows"]
    parts = [read_file(f) for f in files]
    coords = pd.concat([p[0] for p in parts], ignore_index=True)
    flows = pd.concat([p[1] for p in parts], ignore_index=True)
    os.makedirs(cache_dir, exist_ok=True)
    with open(cache, "wb") as f:
        pickle.dump({"stamp": stamp, "coords": coords, "flows": flows}, f)
    return coords, flows


class Locator:
    """Resuelve la ubicacion: manual > registro RETC > geocodificada > exacta > centroide de comuna."""

    def __init__(self, coords, geo_file, reg_file=REG_FILE):
        # se descartan coordenadas declaradas fuera de Chile (incluye Isla de Pascua y Juan Fernandez)
        dentro = coords["lat"].between(-56.5, -17.4) & coords["lon"].between(-110, -66)
        malas = coords.loc[~dentro & coords["lat"].notna(), "id_vu"].nunique()
        if malas:
            print(f"Coordenadas fuera de Chile descartadas: {malas} instalaciones (se usa el centro de su comuna)")
        coords = coords[dentro]
        self.pos = coords.groupby("id_vu")[["lat", "lon"]].median()
        ck = coords["comuna"].map(norm) + "|" + coords["region"].map(norm)
        self.cent = coords.assign(ck=ck).groupby("ck")[["lat", "lon"]].median()
        self.manual, self.geo, self.reg = {}, {}, {}
        if os.path.exists(geo_file):
            g = pd.read_csv(geo_file, dtype={"id_vu": str}).dropna(subset=["lat", "lon"])
            for r in g.itertuples():
                (self.manual if str(getattr(r, "fuente", "")) == "manual" else self.geo)[r.id_vu] = (r.lat, r.lon)
            print(f"Coordenadas manuales: {len(self.manual)}; geocodificadas: {len(self.geo)}")
        if os.path.exists(reg_file):
            g = pd.read_csv(reg_file, dtype={"id_vu": str}).dropna(subset=["lat", "lon"])
            self.reg = {r.id_vu: (r.lat, r.lon) for r in g.itertuples()}
            print(f"Registro de instalaciones RETC: {len(self.reg)} con coordenadas")
        else:
            print(f"Aviso: no existe {reg_file}; ejecuta python/registro_instalaciones.py")
        self.pending = {}

    def punto(self, k):
        """Coordenada conocida de un id_vu (sin centroide), o None."""
        for src in (self.manual, self.reg, self.geo):
            if k in src:
                return src[k]
        if k in self.pos.index:
            return tuple(self.pos.loc[k])
        return None

    def centroide(self, comuna, region):
        c = norm(comuna) + "|" + norm(region)
        return tuple(self.cent.loc[c]) if c in self.cent.index else None

    def __call__(self, k, nombre, razon, comuna, region):
        if k in self.manual:
            return (*self.manual[k], "manual")
        if k in self.reg:
            return (*self.reg[k], "registro RETC")
        if k in self.geo:
            return (*self.geo[k], "geocodificada")
        if k in self.pos.index:
            return (*self.pos.loc[k], "exacta")
        self.pending[k] = dict(id_vu=k, nombre=nombre, razon_social=razon, comuna=comuna, region=region)
        c = norm(comuna) + "|" + norm(region)
        if c in self.cent.index:
            return (*self.cent.loc[c], "centroide comuna")
        return (None, None, "sin ubicacion")


def build(coords, flows):
    loc = Locator(coords, GEO_FILE)
    meta = coords.drop_duplicates("id_vu").set_index("id_vu")
    flows = flows.copy()
    flows["anio"] = flows["anio"].astype(int)

    key = ["anio", "id_vu", "tipo", "mat"] + DEST
    flows = flows.groupby(key, as_index=False)["t"].sum()  # el codigo LER ya no se necesita
    t1 = flows[flows["tipo"] == 0]                         # generador -> IRAR
    irar_ids = set(t1["trazabilidad__id_vu"])
    # IRAR -> destino (solo IRAR que declaran). Una instalacion que recibe como IRAR puede ser
    # tambien una industria que declara los residuos de su propia produccion; para no mezclarlos,
    # el tramo 2 solo cuenta materiales reciclables identificables y el rechazo de clasificacion
    # (LER 19 12), y excluye los residuos "Otros" (p. ej. escorias, lodos o mezclas industriales).
    t2_all = flows[flows["id_vu"].isin(irar_ids)]
    t2 = t2_all[t2_all["mat"] != len(MATS) - 1].copy()

    # --- nodos: IRAR y destinos del tramo 2 (plantas, disposicion, otras IRAR)
    nodes, idx = [], {}

    def add_node(k, row, kind):
        if k in idx:
            return
        nombre = row["trazabilidad__nombre_establecimiento"]
        if k in meta.index and not nombre:
            nombre = meta.loc[k, "nombre_establecimiento"]
        lat, lon, ub = loc(k, nombre, row["trazabilidad__razon_social"],
                           row["trazabilidad__comuna"], row["trazabilidad__region"])
        idx[k] = len(nodes)
        nodes.append(dict(id_vu=k, tipo=kind, nombre=nombre, razon_social=row["trazabilidad__razon_social"],
                          comuna=row["trazabilidad__comuna"], region=row["trazabilidad__region"],
                          lat=lat, lon=lon, ubicacion=ub))

    for _, r in t1.drop_duplicates("trazabilidad__id_vu").iterrows():
        add_node(r["trazabilidad__id_vu"], r, 0)
    for _, r in t2.sort_values("tipo").drop_duplicates("trazabilidad__id_vu").iterrows():
        add_node(r["trazabilidad__id_vu"], r, int(r["tipo"]))
    nodes = pd.DataFrame(nodes)

    # --- tabla de IRAR
    rec = t1.groupby(["trazabilidad__id_vu", "anio"])["t"].sum().unstack(fill_value=0).round(1)
    rec.columns = [f"t_{a}" for a in rec.columns]
    tab = nodes[nodes["tipo"] == 0].drop(columns="tipo").set_index("id_vu").join(rec).reset_index()
    tab["declara_salida"] = tab["id_vu"].isin(set(t2["id_vu"]))
    tab["material_principal"] = tab["id_vu"].map(
        t1.groupby(["trazabilidad__id_vu", "mat"])["t"].sum().reset_index()
          .sort_values("t").drop_duplicates("trazabilidad__id_vu", keep="last")
          .set_index("trazabilidad__id_vu")["mat"].map(lambda i: MATS[int(i)]))

    # --- resumen por anio del tramo 2
    recibido = t1.groupby("anio")["t"].sum()
    rec_decl = t1[t1["trazabilidad__id_vu"].isin(set(t2["id_vu"]))].groupby("anio")["t"].sum()
    sal = t2.groupby(["anio", "tipo"])["t"].sum().unstack(fill_value=0)
    res = pd.DataFrame({"recibido_irar_t": recibido, "recibido_por_irar_que_declaran_t": rec_decl}).fillna(0)
    for k, name in ((1, "salida_planta_t"), (2, "salida_disposicion_t"), (0, "salida_otra_irar_t"), (3, "salida_otro_t")):
        res[name] = sal[k] if k in sal else 0
    res = res.fillna(0).round(0)
    res["pct_recibido_con_destino_declarado"] = (100 * res["recibido_por_irar_que_declaran_t"] /
                                                  res["recibido_irar_t"]).round(1)
    salida = res[["salida_planta_t", "salida_disposicion_t", "salida_otra_irar_t", "salida_otro_t"]].sum(axis=1)
    res["pct_salida_a_planta"] = (100 * res["salida_planta_t"] / salida).round(1)
    res["pct_salida_a_disposicion"] = (100 * res["salida_disposicion_t"] / salida).round(1)
    res.index.name = "anio"

    # --- generadores (origen del tramo 1)
    res["excluido_otros_t"] = (t2_all[t2_all["mat"] == len(MATS) - 1].groupby("anio")["t"].sum()
                               .reindex(res.index).fillna(0).round(0))
    def gen_punto(k):  # coordenada propia del generador o, si no tiene, el centro de su comuna
        p = loc.punto(k)
        if p is None and k in meta.index:
            p = loc.centroide(meta.loc[k, "comuna"], meta.loc[k, "region"])
        return p
    loc.gen_punto = gen_punto
    gens = sorted(k for k in set(t1["id_vu"]) if gen_punto(k) is not None)
    return dict(loc=loc, meta=meta, t1=t1, t2=t2, nodes=nodes, idx=idx, tab=tab, res=res, gens=gens,
                sin_coord_gen=t1["id_vu"].nunique() - len(gens))


HTML = r"""<!DOCTYPE html><html lang="es"><head><meta charset="utf-8"><title>Red de logística inversa (SINADER)</title>
<meta name="viewport" content="width=device-width,initial-scale=1,viewport-fit=cover">
<link rel="stylesheet" href="https://cdnjs.cloudflare.com/ajax/libs/leaflet/1.9.4/leaflet.min.css">
<style>
html,body,#map{height:100%;margin:0}html,body{height:100dvh;overflow:hidden}body{font-family:system-ui,sans-serif}
#panel{position:absolute;z-index:1000;top:10px;right:10px;width:262px;max-height:calc(100% - 20px);overflow:auto;background:#fff;padding:10px 12px;border-radius:6px;box-shadow:0 1px 5px rgba(0,0,0,.35);font-size:12px;line-height:1.5}
#panel h4{margin:9px 0 3px;font-size:12px}
#panel label{display:block;cursor:pointer}
.sw{display:inline-block;width:11px;height:11px;border-radius:50%;margin-right:5px;vertical-align:middle;box-sizing:border-box}
.ln{display:inline-block;width:18px;height:0;border-top:2px solid #2b7bba;margin-right:5px;vertical-align:middle}
.ld{display:inline-block;width:18px;height:0;border-top:2px dashed #374151;margin-right:5px;vertical-align:middle}
#panel select{width:100%}
#sizes{display:flex;align-items:flex-end;gap:10px;margin:4px 0}
#sizes div{text-align:center;font-size:11px;color:#555}
#sizes i{display:block;margin:0 auto 2px;border:2px solid #15803d;background:rgba(21,128,61,.35);border-radius:50%}
.small{color:#666;font-size:11px}
.bar{display:flex;height:10px;border-radius:3px;overflow:hidden;margin:3px 0}
table.r{border-collapse:collapse;width:100%;font-size:11px}table.r td{padding:1px 0}table.r td:last-child{text-align:right}
.clu{background:none;border:none}
.clu div{box-sizing:border-box;border:2px solid;border-radius:50%;text-align:center;font:600 10px/1 system-ui,sans-serif;color:#111;display:flex;align-items:center;justify-content:center}
.plist{max-height:220px;overflow:auto;font-size:12px}.plist td{padding:1px 4px}.plist td:last-child{text-align:right;white-space:nowrap}
#tabs{position:absolute;z-index:1300;top:10px;left:54px;display:flex;box-shadow:0 1px 5px rgba(0,0,0,.35);border-radius:6px;overflow:hidden}
#tabs button{border:0;background:#fff;padding:7px 16px;font:600 13px system-ui,sans-serif;cursor:pointer;color:#374151}
#tabs button.on{background:#15803d;color:#fff}
#dv{position:absolute;inset:0;z-index:1200;background:#f8fafc;display:flex;flex-direction:column;padding:52px 14px 10px;box-sizing:border-box;font-size:13px}
#dv[hidden],#dfil [hidden]{display:none}
#dfil{display:flex;flex-wrap:wrap;gap:8px 14px;align-items:flex-end;background:#fff;padding:10px 12px;border-radius:6px;box-shadow:0 1px 3px rgba(0,0,0,.2)}
#dfil .f{display:flex;flex-direction:column;gap:2px}#dfil .f>span{font-size:11px;color:#555;font-weight:600}
#dfil select,#dfil input[type=text]{font-size:13px;padding:3px 4px;min-width:140px}
#dfil .chk{display:flex;flex-wrap:wrap;gap:2px 10px;max-width:560px}#dfil .chk label{white-space:nowrap;cursor:pointer;font-size:12px}
#dfil button{font-size:12px;padding:4px 10px;cursor:pointer}
#dTot{margin:10px 2px 6px;font-size:13px}#dTot b{font-size:15px}
#dTab{flex:1;overflow:auto;background:#fff;border-radius:6px;box-shadow:0 1px 3px rgba(0,0,0,.2)}
#dTab table{border-collapse:collapse;width:100%;font-size:12px}
#dTab th{position:sticky;top:0;background:#e5e7eb;text-align:left;padding:5px 6px;cursor:pointer;white-space:nowrap;user-select:none}
#dTab td{padding:3px 6px;border-top:1px solid #eef0f3;vertical-align:top}
#dTab td.n,#dTab th.n{text-align:right;white-space:nowrap}
#dTab tr:hover td{background:#f0fdf4}
#dTab a{color:#15803d;cursor:pointer;text-decoration:underline;white-space:nowrap}
#dMore{font-size:12px;color:#666;padding:6px}
#pClose{position:absolute;top:6px;right:8px;border:0;background:none;font-size:20px;line-height:1;cursor:pointer;color:#555;padding:2px 4px}
#pOpen{position:absolute;z-index:1000;top:10px;right:10px;border:0;background:#fff;border-radius:6px;box-shadow:0 1px 5px rgba(0,0,0,.35);padding:7px 12px;font:600 13px system-ui,sans-serif;cursor:pointer;color:#15803d}
#pOpen[hidden],#panel[hidden]{display:none}
#dTab table{min-width:1100px}
#dTab{-webkit-overflow-scrolling:touch;overscroll-behavior:contain}
#dFT{display:none}
@media (max-width:700px){
 #tabs{left:50%;transform:translateX(-50%);top:8px}
 #tabs button{padding:8px 18px}
 #panel{top:auto;bottom:0;right:0;left:0;width:auto;max-height:62dvh;border-radius:12px 12px 0 0;padding:12px 14px calc(12px + env(safe-area-inset-bottom));font-size:13px}
 #panel label{padding:2px 0}
 #pOpen{top:auto;bottom:calc(16px + env(safe-area-inset-bottom));right:12px;padding:10px 16px;font-size:14px}
 .leaflet-top.leaflet-left{top:48px}
 #dv{padding:52px 8px calc(8px + env(safe-area-inset-bottom));font-size:12px}
 #dFT{display:block;width:100%;text-align:left;border:0;background:#fff;border-radius:6px;padding:9px 12px;font:600 13px system-ui,sans-serif;box-shadow:0 1px 3px rgba(0,0,0,.2);cursor:pointer}
 #dfil{margin-top:6px;max-height:55dvh;overflow:auto;gap:8px}
 #dfil.cerrado{display:none}
 #dfil .f{width:100%}#dfil select,#dfil input[type=text]{width:100%;min-width:0;font-size:16px}
 #dTot{margin:8px 2px 6px}
 #dTab table{min-width:900px;font-size:11px}
 #dTab th,#dTab td{padding:4px 5px}
}
</style></head><body>
<div id="map"></div>
<div id="tabs"><button id="tMap" class="on">Mapa</button><button id="tData">Datos</button></div>
<button id="pOpen" hidden>&#9776; Red y filtros</button>
<div id="panel">
<button id="pClose" title="Ocultar panel">&times;</button>
<b>Red de logística inversa (SINADER)</b>
<h4>Año</h4><select id="yr"></select>
<h4>Material</h4><div id="mats"></div>
<h4>Nodos</h4>
<label><input type="checkbox" id="lg" checked><span class="sw" style="background:#1d4ed8;width:7px;height:7px"></span>Generadores</label>
<label><input type="checkbox" id="li" checked><span class="sw" style="background:#15803d"></span>IRAR <span class="small">(hueca: ubicación aproximada)</span></label>
<label><input type="checkbox" id="lp" checked><span class="sw" style="background:#7c3aed"></span>Plantas de valorización</label>
<label><input type="checkbox" id="ld" checked><span class="sw" style="background:#b91c1c"></span>Disposición final</label>
<label style="margin-top:4px"><input type="checkbox" id="cl" checked>Agrupar nodos cercanos <span class="small">(el número indica cuántos son)</span></label>
<h4>Flujos <span class="small">(líneas rectas, no rutas viales)</span></h4>
<label><input type="checkbox" id="lr1" checked><span class="ln"></span>Generador &rarr; IRAR</label>
<label><input type="checkbox" id="lr2" checked><span class="ld"></span>IRAR &rarr; planta / disposición</label>
<div class="small">Flujo mínimo por línea</div>
<select id="mt"><option value="0">Todos</option><option value="1">&ge; 1 t</option><option value="10" selected>&ge; 10 t</option>
<option value="50">&ge; 50 t</option><option value="100">&ge; 100 t</option><option value="500">&ge; 500 t</option></select>
<h4>Tamaño de los nodos</h4>
<div class="small">Toneladas recibidas con los filtros actuales.</div>
<div id="sizes"></div>
<h4>Resumen del año</h4>
<div id="res"></div>
<div id="cnt" class="small" style="margin-top:4px"></div>
<div class="small" style="margin-top:6px">Clic en una IRAR: muestra solo lo que entra y sale de ella. Clic en un grupo: acerca el mapa. Clic en el mapa: vuelve a todo.</div>
</div>
<div id="dv" hidden>
 <button id="dFT">Filtros &#9662;</button>
 <div id="dfil">
  <div class="f"><span>Ver</span><select id="dVista"><option value="i">Instalaciones</option><option value="f">Flujos</option></select></div>
  <div class="f"><span>Año</span><select id="dYr"></select></div>
  <div class="f"><span>Región</span><select id="dReg"></select></div>
  <div class="f"><span>Comuna</span><select id="dCom"></select></div>
  <div class="f" id="dLadoW" hidden><span>Región/comuna de</span><select id="dLado"><option value="a">Origen</option><option value="b">Destino</option><option value="x">Origen o destino</option></select></div>
  <div class="f"><span>Buscar</span><input type="text" id="dQ" placeholder="nombre, razón social o ID VU"></div>
  <div class="f"><span id="dTiposT">Tipo de instalación</span><div class="chk" id="dTipos"></div></div>
  <div class="f"><span>Material <a id="dMAll" style="font-weight:400;color:#15803d;cursor:pointer">(todos/ninguno)</a></span><div class="chk" id="dMats"></div></div>
  <div class="f"><button id="dCsv">Descargar CSV</button></div>
 </div>
 <div id="dTot"></div>
 <div id="dTab"><table><thead id="dHead"></thead><tbody id="dBody"></tbody></table><div id="dMore"></div></div>
</div>
<script src="https://cdnjs.cloudflare.com/ajax/libs/leaflet/1.9.4/leaflet.min.js"></script>
<script>
var YEARS=@YEARS@, MATS=@MATS@, COL=@COLORS@, REGS=@REGS@;
// N:[lat,lon,nombre,razon,comuna,region,tipo(0 IRAR,1 planta,2 disposicion,3 otro),ubicacion(0 aprox,1 exacta/geo),declara_salida,id_vu]
// GE:[lat,lon,nombre,comuna,region,rubro,id_vu,razon]   F1:[anio,gen,nodo,mat,t]   F2:[anio,nodoIRAR,nodoDestino,mat,t]
var N=@N@, GE=@GE@, F1=@F1@, F2=@F2@;
var NCOL=['#15803d','#7c3aed','#b91c1c','#6b7280'], NNAME=['IRAR','Planta de valorización','Disposición final','Otro destino'];
var GCOL='#1d4ed8', PLUR={g:'generadores',0:'IRAR',1:'plantas de valorización',2:'sitios de disposición final',3:'otros destinos'};
var map=L.map('map',{preferCanvas:true}).setView([-33.45,-70.66],5);
L.tileLayer('https://tile.openstreetmap.org/{z}/{x}/{y}.png',{maxZoom:18,attribution:'&copy; OpenStreetMap contributors'}).addTo(map);
var cv=L.canvas({padding:.5});
var gR=L.layerGroup().addTo(map), gG=L.layerGroup().addTo(map), gN=L.layerGroup().addTo(map), gC=L.layerGroup().addTo(map);
var sel=null, mk=[], inT=[], outT=[], maxT=1, nG=0, nN=0, nR=0, nC=0, S=null, hi=null;
function esc(s){return String(s==null?'':s).replace(/[&<>"]/g,function(c){return {'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]})}
function fmt(x){return Math.round(x).toLocaleString('es-CL')}
function on(id){return document.getElementById(id).checked}
function rgba(h,a){var n=parseInt(h.slice(1),16);return 'rgba('+(n>>16)+','+(n>>8&255)+','+(n&255)+','+a+')'}
var ySel=document.getElementById('yr');
['Todos'].concat(YEARS).forEach(function(y){var o=document.createElement('option');o.text=y;ySel.add(o)});
ySel.value=YEARS[YEARS.length-1];
var mDiv=document.getElementById('mats');
MATS.forEach(function(m,i){var l=document.createElement('label');
 l.innerHTML='<input type="checkbox" data-m="'+i+'" '+(i<3||i==7?'checked':'')+'><span class="sw" style="background:'+COL[i]+'"></span>'+m;mDiv.appendChild(l)});
function matsOf(div){var s={};div.querySelectorAll('input').forEach(function(c){if(c.checked)s[c.dataset.m]=1});return s}
function matsOn(){return matsOf(mDiv)}
function zf(){return Math.min(1.2,Math.max(.55,.55+.1*(map.getZoom()-4)))}
function rad(t){return (3+11*Math.sqrt(t/maxT))*zf()}
function recompute(){
 var yv=ySel.value,ms=matsOn(),yi=(yv=='Todos')?-1:YEARS.indexOf(yv);
 inT=N.map(function(){return 0});outT=N.map(function(){return 0});
 var gT={},p1={},p2={},recIR=0,recDecl=0,out=[0,0,0,0];
 F1.forEach(function(f){if(yi>=0&&f[0]!=yi)return;if(!ms[f[3]])return;
  inT[f[2]]+=f[4];gT[f[1]]=(gT[f[1]]||0)+f[4];recIR+=f[4];if(N[f[2]][8])recDecl+=f[4];
  var k=f[1]+'_'+f[2],p=p1[k];if(!p)p=p1[k]={a:f[1],b:f[2],t:0,m:f[3],bt:0};p.t+=f[4];if(f[4]>p.bt){p.bt=f[4];p.m=f[3]}});
 F2.forEach(function(f){if(yi>=0&&f[0]!=yi)return;if(!ms[f[3]])return;
  outT[f[1]]+=f[4];inT[f[2]]+=f[4];out[N[f[2]][6]]+=f[4];
  var k=f[1]+'_'+f[2],p=p2[k];if(!p)p=p2[k]={a:f[1],b:f[2],t:0,m:f[3],bt:0};p.t+=f[4];if(f[4]>p.bt){p.bt=f[4];p.m=f[3]}});
 maxT=Math.max.apply(null,inT.concat([1]));
 return {gT:gT,p1:p1,p2:p2,recIR:recIR,recDecl:recDecl,out:out};
}
function nodeOn(t){return [on('li'),on('lp'),on('ld'),on('ld')][t]}

// ---------- agrupamiento de nodos cercanos (por tipo de nodo, en pixeles de pantalla)
var CR=34;
function zona(it){var p=it.k=='g'?GE[it.i]:N[it.i],reg=it.k=='g'?p[4]:p[5],com=it.k=='g'?p[3]:p[4];
 return map.getZoom()<9?reg:reg+'|'+com}
// agrupa solo instalaciones de la misma region (zoom < 9) o de la misma comuna (zoom >= 9)
function cluster(items){
 var cells={},cl=[];
 items.sort(function(a,b){return b.t-a.t});
 items.forEach(function(it){var p=map.latLngToLayerPoint(it.ll),cx=Math.floor(p.x/CR),cy=Math.floor(p.y/CR),best=-1,bd=CR*CR,z=zona(it);
  for(var dx=-1;dx<=1;dx++)for(var dy=-1;dy<=1;dy++){var c=cells[z+'#'+(cx+dx)+','+(cy+dy)];
   if(c)for(var j=0;j<c.length;j++){var q=cl[c[j]],d=(q.p.x-p.x)*(q.p.x-p.x)+(q.p.y-p.y)*(q.p.y-p.y);if(d<bd){bd=d;best=c[j]}}}
  if(best<0){cl.push({p:p,m:[it],t:it.t});var key=z+'#'+cx+','+cy;(cells[key]=cells[key]||[]).push(cl.length-1)}
  else{cl[best].m.push(it);cl[best].t+=it.t}});
 return cl;
}
function itemName(it){var p=it.k=='g'?GE[it.i]:N[it.i];return p[2]||(it.k=='g'?p[7]:p[3])||'(sin nombre)'}
function drawSingle(it){
 if(it.k=='g'){var p=GE[it.i];
  L.circleMarker(it.ll,{renderer:cv,radius:2.6,stroke:false,fillColor:GCOL,fillOpacity:.75})
   .bindPopup('<b>'+esc(p[2])+'</b><br>Generador<br>'+esc(p[3])+', '+esc(p[4])+'<br>'+esc(p[5])+'<br>Envía a IRAR: '+fmt(S.gT[it.i])+' t').addTo(gG);return}
 var i=it.i,p=N[i],c=NCOL[p[6]],ex=p[7]==1;
 var m=L.circleMarker(it.ll,{renderer:cv,radius:rad(inT[i]),color:c,weight:2,fillColor:ex?c:'#fff',fillOpacity:ex?.4:.15});
 var txt='<b>'+esc(p[2]||p[3])+'</b><br>'+NNAME[p[6]]+'<br>'+esc(p[4])+', '+esc(p[5])+'<br>Recibe: '+fmt(inT[i])+' t';
 if(p[6]==0)txt+='<br>Envía (declarado): '+(p[8]?fmt(outT[i])+' t':'<i>no declara salidas</i>');
 txt+='<br><i>Ubicación '+(ex?'registrada (RETC, geocodificada o manual)':'aproximada (centro de comuna)')+'</i>';
 m.bindPopup(txt);
 if(p[6]==0)m.on('click',function(e){L.DomEvent.stopPropagation(e);sel=i;drawRoutes()});
 m.addTo(gN);mk.push([m,i]);
}
function drawCluster(c,kind,placed){
 var n=c.m.length,col=kind=='g'?GCOL:NCOL[kind],ll=c.m[0].ll,g=kind=='g';
 var d=g?Math.min(30,Math.round(14+2.5*Math.log(n)/Math.LN2)):Math.round(Math.min(48,Math.max(22,2*rad(c.t))));
 // el icono se ubica siempre sobre una instalacion real del grupo (asi nunca cae fuera del territorio):
 // la mas cercana al centro del grupo que no tape a otro icono ya dibujado; si todas tapan, la que menos
 var r=d/2,cx=0,cy=0,P=c.m.map(function(x){var q=map.latLngToLayerPoint(x.ll);cx+=q.x;cy+=q.y;return [q,x.ll]});
 cx/=P.length;cy/=P.length;P.sort(function(a,b){return (a[0].x-cx)*(a[0].x-cx)+(a[0].y-cy)*(a[0].y-cy)-(b[0].x-cx)*(b[0].x-cx)-(b[0].y-cy)*(b[0].y-cy)});
 function solape(q){var s=0;for(var j=0;j<placed.length;j++){var o=placed[j],dd=Math.sqrt((q.x-o.p.x)*(q.x-o.p.x)+(q.y-o.p.y)*(q.y-o.p.y)),v=r+o.r+1-dd;if(v>0)s+=v}return s}
 var best=P[0],bs=Infinity;for(var j=0;j<Math.min(P.length,60);j++){var v=solape(P[j][0]);if(v<bs){bs=v;best=P[j]}if(v==0)break}
 placed.push({p:best[0],r:r});var pos=best[1];ll=pos;
 var icon=L.divIcon({className:'clu',iconSize:[d,d],html:'<div style="width:'+d+'px;height:'+d+'px;border-color:'+col+';border-width:'+(g?1:2)+'px;background:'+(g?rgba(col,.22):'rgba(255,255,255,.88)')+';color:'+(g?'#1e3a8a':col)+'">'+n.toLocaleString('es-CL')+'</div>'});
 var m=L.marker(pos,{icon:icon,riseOnHover:true,zIndexOffset:g?-1000:1000-100*kind}).addTo(gC);nC++;
 m.bindTooltip('<b>'+n+' '+PLUR[kind]+'</b><br>'+fmt(c.t)+' t '+(g?'enviadas':'recibidas')+'<br><span class="small">Clic para acercar o listar</span>',{direction:'top',offset:[0,-d/2]});
 m.on('click',function(e){L.DomEvent.stopPropagation(e);
  var b=L.latLngBounds(c.m.map(function(x){return x.ll})),same=b.getNorthEast().distanceTo(b.getSouthWest())<30;
  if(map.getZoom()<15&&!same){map.fitBounds(b.pad(.25),{maxZoom:16});return}
  var rows=c.m.slice().sort(function(a,b){return b.t-a.t}).slice(0,40).map(function(x){return '<tr><td>'+esc(itemName(x))+'</td><td>'+fmt(x.t)+' t</td></tr>'}).join('');
  L.popup({maxWidth:340}).setLatLng(ll).setContent('<b>'+n+' '+PLUR[kind]+'</b> en este punto'+(n>40?' (40 mayores)':'')+'<div class="plist"><table>'+rows+'</table></div>').openOn(map)});
}
function drawNodes(){
 gG.clearLayers();gN.clearLayers();gC.clearLayers();mk=[];nG=0;nN=0;nC=0;var groups={};
 function push(k,it){(groups[k]=groups[k]||[]).push(it)}
 if(on('lg'))Object.keys(S.gT).forEach(function(g){var p=GE[g];nG++;push('g',{ll:L.latLng(p[0],p[1]),t:S.gT[g],k:'g',i:+g})});
 N.forEach(function(p,i){if(inT[i]<=0&&outT[i]<=0)return;if(!nodeOn(p[6]))return;nN++;push(p[6],{ll:L.latLng(p[0],p[1]),t:inT[i]||outT[i],k:p[6],i:i})});
 var cl=on('cl'),C={},placed=[];
 // 1) nodos sueltos (generadores debajo); 2) grupos, con prioridad IRAR > plantas > disposicion > otros > generadores
 ['g',3,2,1,0].forEach(function(k){var it=groups[k];if(!it)return;
  C[k]=cl?cluster(it):it.map(function(x){return {m:[x],t:x.t}});
  C[k].forEach(function(c){if(c.m.length>1)return;drawSingle(c.m[0]);
   if(k!=='g')placed.push({p:map.latLngToLayerPoint(c.m[0].ll),r:rad(inT[c.m[0].i])})})});
 [0,1,2,3,'g'].forEach(function(k){(C[k]||[]).forEach(function(c){if(c.m.length>1)drawCluster(c,k,placed)})});
 legend();
}
function legend(){
 document.getElementById('sizes').innerHTML=[maxT,maxT/4,maxT/16].map(function(t){var r=rad(t);
  return '<div><i style="width:'+2*r+'px;height:'+2*r+'px"></i>'+fmt(t)+' t</div>'}).join('');
 var o=S.out,tot=o[0]+o[1]+o[2]+o[3]||1,pd=S.recIR?100*S.recDecl/S.recIR:0;
 var seg=[[o[1],NCOL[1]],[o[2],NCOL[2]],[o[0]+o[3],'#9ca3af']].map(function(s){return '<span style="width:'+(100*s[0]/tot)+'%;background:'+s[1]+'"></span>'}).join('');
 document.getElementById('res').innerHTML='<table class="r"><tr><td>Recibido por IRAR</td><td>'+fmt(S.recIR)+' t</td></tr>'+
  '<tr><td>con destino declarado</td><td>'+pd.toFixed(0)+'%</td></tr></table>'+
  '<div class="small">Salidas declaradas de las IRAR ('+fmt(tot)+' t):</div><div class="bar">'+seg+'</div>'+
  '<table class="r"><tr><td><span class="sw" style="background:'+NCOL[1]+'"></span>A planta</td><td>'+(100*o[1]/tot).toFixed(0)+'%</td></tr>'+
  '<tr><td><span class="sw" style="background:'+NCOL[2]+'"></span>A disposición final</td><td>'+(100*o[2]/tot).toFixed(0)+'%</td></tr>'+
  '<tr><td><span class="sw" style="background:#9ca3af"></span>Otra IRAR u otro</td><td>'+(100*(o[0]+o[3])/tot).toFixed(0)+'%</td></tr></table>';
 document.getElementById('cnt').textContent=nG+' generadores · '+nN+' instalaciones'+(nC?' ('+nC+' grupos en pantalla)':'')+' · '+nR+' flujos'+(sel!==null?' (IRAR seleccionada)':'');
}
function drawRoutes(){
 gR.clearLayers();nR=0;var mt=+document.getElementById('mt').value,list=[],mx=1;
 function take(pairs,leg){Object.keys(pairs).forEach(function(k){var p=pairs[k];
  if(sel!==null){if((leg==1?p.b:p.a)!==sel)return}else if(p.t<mt)return;
  if(leg==2&&!nodeOn(N[p.b][6]))return;list.push([p,leg]);if(p.t>mx)mx=p.t})}
 if(on('lr1'))take(S.p1,1); if(on('lr2'))take(S.p2,2);
 list.forEach(function(x){var p=x[0],leg=x[1],a=leg==1?GE[p.a]:N[p.a],b=N[p.b];
  L.polyline([[a[0],a[1]],[b[0],b[1]]],{renderer:cv,color:leg==1?COL[p.m]:NCOL[N[p.b][6]],weight:.6+2.6*Math.sqrt(p.t/mx),
   opacity:sel!==null?.85:(leg==1?.3:.55),dashArray:leg==2?'5 4':null})
   .bindPopup('<b>'+esc(a[2]||a[3])+'</b> &rarr; <b>'+esc(b[2]||b[3])+'</b><br>'+fmt(p.t)+' t').addTo(gR)});
 nR=list.length;legend();
}
function refresh(){S=recompute();drawNodes();drawRoutes()}
['yr','mt','lg','li','lp','ld','lr1','lr2','cl'].forEach(function(id){document.getElementById(id).onchange=function(){sel=null;refresh()}});
mDiv.onchange=function(){sel=null;refresh()};
map.on('click',function(){if(hi){map.removeLayer(hi);hi=null}if(sel!==null){sel=null;drawRoutes()}});
map.on('zoomend',function(){if(on('cl'))drawNodes();else{mk.forEach(function(a){a[0].setRadius(rad(inT[a[1]]))});legend()}});
refresh();
(function(){var pts=N.filter(function(p){return p[6]==0}).map(function(p){return [p[0],p[1]]});if(pts.length)map.fitBounds(pts,{padding:[20,20]})})();

// ---------- pestaña de datos
var $=function(id){return document.getElementById(id)}, dv=$('dv');
var TIPOS=[['g','Generadores'],['0','IRAR'],['1','Plantas de valorización'],['2','Disposición final'],['3','Otros destinos']];
var TRAMOS=[['1','Generador → IRAR'],['2a','IRAR → planta'],['2b','IRAR → disposición final'],['2c','IRAR → otra IRAR u otro']];
function showTab(d){dv.hidden=!d;$('panel').style.display=d?'none':'';$('pOpen').style.display=d?'none':'';$('tMap').className=d?'':'on';$('tData').className=d?'on':'';
 if(d)dRender();else map.invalidateSize()}
$('tMap').onclick=function(){showTab(false)};$('tData').onclick=function(){showTab(true)};
['Todos'].concat(YEARS).forEach(function(y){var o=document.createElement('option');o.text=y;$('dYr').add(o)});$('dYr').value=YEARS[YEARS.length-1];
MATS.forEach(function(m,i){var l=document.createElement('label');l.innerHTML='<input type="checkbox" data-m="'+i+'" checked><span class="sw" style="background:'+COL[i]+'"></span>'+m;$('dMats').appendChild(l)});
$('dMAll').onclick=function(){var b=$('dMats').querySelectorAll('input'),any=[].some.call(b,function(c){return !c.checked});b.forEach(function(c){c.checked=any});dRender()};
// universo de instalaciones: generadores y nodos de la red
var U=GE.map(function(p,i){return {k:'g',i:i,id:p[6],nom:p[2],raz:p[7],com:p[3],reg:p[4],lat:p[0],lon:p[1],ex:1}})
 .concat(N.map(function(p,i){return {k:String(p[6]),i:i,id:p[9],nom:p[2],raz:p[3],com:p[4],reg:p[5],lat:p[0],lon:p[1],ex:p[7]}}));
function rIdx(r){var i=REGS.indexOf(r);return i<0?99:i}
function fillReg(){var s={};U.forEach(function(u){if(u.reg)s[u.reg]=1});
 var l=Object.keys(s).sort(function(a,b){return rIdx(a)-rIdx(b)||a.localeCompare(b)});
 $('dReg').innerHTML='<option value="">Todas</option>'+l.map(function(r){return '<option>'+esc(r)+'</option>'}).join('')}
function fillCom(){var r=$('dReg').value,s={},cur=$('dCom').value;U.forEach(function(u){if(u.com&&(!r||u.reg==r))s[u.com]=1});
 var l=Object.keys(s).sort(function(a,b){return a.localeCompare(b,'es')});
 $('dCom').innerHTML='<option value="">Todas</option>'+l.map(function(c){return '<option>'+esc(c)+'</option>'}).join('');if(s[cur])$('dCom').value=cur}
function fillTipos(){var f=$('dVista').value=='f',L2=f?TRAMOS:TIPOS;$('dTiposT').textContent=f?'Tramo':'Tipo de instalación';$('dLadoW').hidden=!f;
 $('dTipos').innerHTML=L2.map(function(t){return '<label><input type="checkbox" data-t="'+t[0]+'" checked>'+t[1]+'</label>'}).join('')}
fillReg();fillCom();fillTipos();
var sortK=null,sortD=-1,ROWS=[],COLS=[];
function tiposOn(){var s={};$('dTipos').querySelectorAll('input').forEach(function(c){if(c.checked)s[c.dataset.t]=1});return s}
function norm(s){return String(s==null?'':s).normalize('NFD').replace(/[̀-ͯ]/g,'').toLowerCase()}
function okPlace(u,r,c){return (!r||u.reg==r)&&(!c||u.com==c)}
function okQ(u,q){return !q||norm(u.nom).indexOf(q)>=0||norm(u.raz).indexOf(q)>=0||String(u.id)==q}
function dCompute(){
 var yv=$('dYr').value,yi=yv=='Todos'?-1:YEARS.indexOf(yv),ms=matsOf($('dMats')),ts=tiposOn(),r=$('dReg').value,c=$('dCom').value,q=norm($('dQ').value.trim()),M=MATS.length;
 if($('dVista').value=='f'){
  var lado=$('dLado').value,rows=[];
  function U2(k,i){return k=='g'?U[i]:U[GE.length+i]}
  function add(f,leg){if(yi>=0&&f[0]!=yi)return;if(!ms[f[3]])return;
   var a=leg==1?U2('g',f[1]):U2('n',f[1]),b=U2('n',f[2]),tt=leg==1?'1':['2c','2a','2b','2c'][N[f[2]][6]];if(!ts[tt])return;
   var pa=okPlace(a,r,c),pb=okPlace(b,r,c);if(!(lado=='a'?pa:lado=='b'?pb:(pa||pb)))return;
   if(q&&!okQ(a,q)&&!okQ(b,q))return;
   rows.push({anio:YEARS[f[0]],tramo:leg==1?'Generador → IRAR':['IRAR → otra IRAR','IRAR → planta','IRAR → disposición final','IRAR → otro'][N[f[2]][6]],idA:a.id,a:a.nom||a.raz,comA:a.com,regA:a.reg,idB:b.id,b:b.nom||b.raz,tipoB:NNAME[N[f[2]][6]],comB:b.com,regB:b.reg,mat:MATS[f[3]],t:f[4],_u:b})}
  F1.forEach(function(f){add(f,1)});F2.forEach(function(f){add(f,2)});
  COLS=[['anio','Año'],['tramo','Tramo'],['idA','ID VU origen'],['a','Origen'],['comA','Comuna origen'],['regA','Región origen'],['idB','ID VU destino'],['b','Destino'],['tipoB','Tipo destino'],['comB','Comuna destino'],['regB','Región destino'],['mat','Material'],['t','Toneladas',1]];
  var oA={},oB={},tot=0;rows.forEach(function(x){tot+=x.t;oA[x.idA]=1;oB[x.idB]=1});
  $('dTot').innerHTML='<b>'+rows.length.toLocaleString('es-CL')+'</b> flujos · <b>'+fmt(tot)+' t</b> · '+Object.keys(oA).length+' orígenes · '+Object.keys(oB).length+' destinos';
  if(!sortK)sortK='t';return rows}
 var gS=new Float64Array(GE.length),nI=new Float64Array(N.length),nO=new Float64Array(N.length),gm=new Float64Array(GE.length*M),nm=new Float64Array(N.length*M);
 F1.forEach(function(f){if(yi>=0&&f[0]!=yi)return;if(!ms[f[3]])return;gS[f[1]]+=f[4];gm[f[1]*M+f[3]]+=f[4];nI[f[2]]+=f[4];nm[f[2]*M+f[3]]+=f[4]});
 F2.forEach(function(f){if(yi>=0&&f[0]!=yi)return;if(!ms[f[3]])return;nO[f[1]]+=f[4];nI[f[2]]+=f[4];nm[f[2]*M+f[3]]+=f[4]});
 function princ(a,i){var b=-1,bt=0;for(var j=0;j<M;j++)if(a[i*M+j]>bt){bt=a[i*M+j];b=j}return b<0?'':MATS[b]}
 var rows=[],cnt={},sR=0,sE=0;
 U.forEach(function(u){if(!ts[u.k])return;var g=u.k=='g',rec=g?null:nI[u.i],env=g?gS[u.i]:(u.k=='0'?(N[u.i][8]?nO[u.i]:null):null);
  if(!(rec>0||env>0))return;if(!okPlace(u,r,c)||!okQ(u,q))return;
  rows.push({id:u.id,nom:u.nom,raz:u.raz,tipo:g?'Generador':NNAME[+u.k],com:u.com,reg:u.reg,mat:g?princ(gm,u.i):princ(nm,u.i),rec:rec,env:env,
   ub:u.ex?'Registrada':'Aprox. (comuna)',peso:rec>0?rec:env,_u:u});
  cnt[u.k]=(cnt[u.k]||0)+1;sR+=rec||0;sE+=env||0});
 COLS=[['id','ID VU'],['nom','Nombre'],['raz','Razón social'],['tipo','Tipo'],['com','Comuna'],['reg','Región'],['mat','Material principal'],['rec','Recibido (t)',1],['env','Enviado (t)',1],['ub','Ubicación'],['_ver','']];
 var parts=TIPOS.filter(function(t){return cnt[t[0]]}).map(function(t){return cnt[t[0]]+' '+(t[0]=='g'?'generadores':t[0]=='0'?'IRAR':t[1].toLowerCase())});
 $('dTot').innerHTML='<b>'+rows.length.toLocaleString('es-CL')+'</b> instalaciones'+(parts.length?' ('+parts.join(' · ')+')':'')+
  (sR?' · Recibido: <b>'+fmt(sR)+' t</b>':'')+(sE?' · Enviado: <b>'+fmt(sE)+' t</b>':'')+
  '<div class="small">Recibido: lo que llega a la instalación (desde generadores y otras IRAR). Enviado: lo que el generador entrega a IRAR, o lo que la IRAR declara como salida.</div>';
 if(!sortK)sortK='peso';return rows
}
var MAXR=1000;
function dRender(){
 ROWS=dCompute();var k=sortK,d=sortD;
 ROWS.sort(function(a,b){var x=a[k],y=b[k];if(x==null&&y==null)return 0;if(x==null)return 1;if(y==null)return -1;
  return (typeof x=='number'&&typeof y=='number'?x-y:String(x).localeCompare(String(y),'es'))*d});
 $('dHead').innerHTML='<tr>'+COLS.map(function(c){return '<th data-k="'+c[0]+'" class="'+(c[2]?'n':'')+'">'+c[1]+(c[0]==k?(d>0?' ▲':' ▼'):'')+'</th>'}).join('')+'</tr>';
 $('dBody').innerHTML=ROWS.slice(0,MAXR).map(function(r,j){return '<tr>'+COLS.map(function(c){var v=r[c[0]];
  if(c[0]=='_ver')return '<td><a data-j="'+j+'">Ver en mapa</a></td>';
  if(c[2])return '<td class="n">'+(v==null?(c[0]=='env'&&r.tipo=='IRAR'?'<i>no declara</i>':''):v.toLocaleString('es-CL',{maximumFractionDigits:1}))+'</td>';
  return '<td>'+esc(v)+'</td>'}).join('')+'</tr>'}).join('');
 $('dMore').textContent=ROWS.length>MAXR?'Se muestran las primeras '+MAXR.toLocaleString('es-CL')+' filas de '+ROWS.length.toLocaleString('es-CL')+'. El CSV incluye todas.':'';
}
$('dHead').onclick=function(e){var k=e.target.dataset&&e.target.dataset.k;if(!k||k=='_ver')return;if(sortK==k)sortD=-sortD;else{sortK=k;sortD=(k=='rec'||k=='env'||k=='t'||k=='peso')?-1:1}dRender()};
$('dBody').onclick=function(e){var j=e.target.dataset&&e.target.dataset.j;if(j==null)return;var u=ROWS[+j]._u;
 showTab(false);if(hi)map.removeLayer(hi);map.setView([u.lat,u.lon],15);
 hi=L.circleMarker([u.lat,u.lon],{radius:20,color:'#f59e0b',weight:4,fill:false,interactive:false}).addTo(map)};
$('dVista').onchange=function(){sortK=null;sortD=-1;fillTipos();dRender()};
$('dReg').onchange=function(){fillCom();dRender()};
['dYr','dCom','dLado'].forEach(function(id){$(id).onchange=dRender});
$('dTipos').onchange=dRender;$('dMats').onchange=dRender;
var qT;$('dQ').oninput=function(){clearTimeout(qT);qT=setTimeout(dRender,250)};
$('dCsv').onclick=function(){
 var cols=COLS.filter(function(c){return c[0]!='_ver'}),sep=';';
 function cell(v){if(v==null)return '';if(typeof v=='number')return String(Math.round(v*100)/100).replace('.',',');v=String(v);return /[;"\n]/.test(v)?'"'+v.replace(/"/g,'""')+'"':v}
 var txt='﻿'+cols.map(function(c){return c[1]}).join(sep)+'\n'+ROWS.map(function(r){return cols.map(function(c){return cell(r[c[0]])}).join(sep)}).join('\n');
 var a=document.createElement('a');a.href=URL.createObjectURL(new Blob([txt],{type:'text/csv;charset=utf-8'}));
 a.download=($('dVista').value=='f'?'flujos':'instalaciones')+'_'+$('dYr').value+($('dReg').value?'_'+norm($('dReg').value).replace(/[^a-z0-9]+/g,'-'):'')+'.csv';
 document.body.appendChild(a);a.click();a.remove()};
// ---------- panel ocultable y ajustes para celular
var movil=window.matchMedia('(max-width:700px)').matches;
function panel(v){$('panel').hidden=!v;$('pOpen').hidden=v;setTimeout(function(){map.invalidateSize()},50)}
$('pClose').onclick=function(){panel(false)};$('pOpen').onclick=function(){panel(true)};
if(movil){panel(false);$('dfil').classList.add('cerrado')}
$('dFT').onclick=function(){var c=$('dfil').classList.toggle('cerrado');this.innerHTML='Filtros '+(c?'&#9662;':'&#9652;')};
window.addEventListener('resize',function(){map.invalidateSize()});
</script></body></html>"""


REG_ORDER = ["Arica y Parinacota", "Tarapacá", "Antofagasta", "Atacama", "Coquimbo", "Valparaíso",
             "Metropolitana de Santiago", "Libertador General Bernardo O'Higgins", "Maule", "Ñuble", "Biobío",
             "Araucanía", "Los Ríos", "Los Lagos", "Aysén del General Carlos Ibáñez del Campo",
             "Magallanes y de la Antártica Chilena"]


def _clave(s):
    s = unicodedata.normalize("NFKD", str(s)).encode("ascii", "ignore").decode().lower()
    return " ".join(s.replace("gral.", "general").replace("region de ", "").replace("la araucania", "araucania").split())


_REG_CANON = {_clave(r): r for r in REG_ORDER}


def region_canonica(r):
    """Unifica las variantes de nombre de region de SINADER (p. ej. 'La Araucanía' / 'Araucanía')."""
    if not isinstance(r, str) or not r.strip():
        return ""
    return _REG_CANON.get(_clave(r), r.strip())


def comunas_canonicas(nombres):
    """Para cada variante de comuna (con o sin tilde) elige la forma con tildes como canonica."""
    grupos = {}
    for c in nombres:
        if isinstance(c, str) and c.strip():
            grupos.setdefault(_clave(c), set()).add(c.strip())
    canon = {k: max(v, key=lambda x: (sum(ord(ch) > 127 for ch in x), x)) for k, v in grupos.items()}
    return lambda c: canon.get(_clave(c), "") if isinstance(c, str) and c.strip() else ""


def write_map(path, R):
    random.seed(1)  # desplazamiento minimo y reproducible para los puntos aproximados
    nodes = R["nodes"]
    ok = nodes.dropna(subset=["lat"]).reset_index(drop=True)
    nidx = {k: i for i, k in enumerate(ok["id_vu"])}
    decl = set(R["t2"]["id_vu"])
    pos, meta = R["loc"].pos, R["meta"]
    gens = R["gens"]
    com = comunas_canonicas(list(ok["comuna"]) + [meta.loc[k, "comuna"] for k in gens])
    N = []
    for _, r in ok.iterrows():
        la, lo = r["lat"], r["lon"]
        exact = int(r["ubicacion"] != "centroide comuna")
        if not exact:
            la += random.uniform(-.012, .012); lo += random.uniform(-.012, .012)
        N.append([round(la, 5), round(lo, 5), r["nombre"] or "", r["razon_social"] or "", com(r["comuna"]),
                  region_canonica(r["region"]), int(r["tipo"]), exact, int(r["id_vu"] in decl), int(r["id_vu"])])
    gidx = {k: i for i, k in enumerate(gens)}
    GE = []
    for k in gens:
        m = meta.loc[k]
        nombre = m["nombre_establecimiento"] if isinstance(m["nombre_establecimiento"], str) else m["razon_social"]
        la, lo = R["loc"].gen_punto(k)
        GE.append([round(la, 5), round(lo, 5), nombre or "", com(m["comuna"]), region_canonica(m["region"]),
                   m["rubro"] if isinstance(m["rubro"], str) else "", int(k),
                   m["razon_social"] if isinstance(m["razon_social"], str) else ""])
    years = sorted(set(R["t1"]["anio"]) | set(R["t2"]["anio"]))
    yidx = {a: i for i, a in enumerate(years)}
    F1 = [[yidx[a], gidx[g], nidx[d], int(m), round(float(t), 2)]
          for a, g, d, m, t in R["t1"][["anio", "id_vu", "trazabilidad__id_vu", "mat", "t"]].itertuples(index=False)
          if g in gidx and d in nidx]
    F2 = [[yidx[a], nidx[o], nidx[d], int(m), round(float(t), 2)]
          for a, o, d, m, t in R["t2"][["anio", "id_vu", "trazabilidad__id_vu", "mat", "t"]].itertuples(index=False)
          if o in nidx and d in nidx and o != d]
    js = lambda x: json.dumps(x, ensure_ascii=False, separators=(",", ":"))
    html = (HTML.replace("@YEARS@", js([str(a) for a in years])).replace("@MATS@", js(MATS)).replace("@REGS@", js(REG_ORDER))
                .replace("@COLORS@", js(MAT_COLORS)).replace("@N@", js(N)).replace("@GE@", js(GE))
                .replace("@F1@", js(F1)).replace("@F2@", js(F2)))
    with open(path, "w", encoding="utf-8") as fh:
        fh.write(html)
    return len(F1), len(F2)


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--data-dir", default="data/raw")
    ap.add_argument("--pattern", default="gi-sinader-*.xlsx")
    ap.add_argument("--out", default="outputs/mapas")
    ap.add_argument("--cache-dir", default=".cache")
    a = ap.parse_args()
    os.makedirs(a.out, exist_ok=True)
    R = build(*load(a.data_dir, a.pattern, a.cache_dir))
    R["tab"].to_csv(os.path.join(a.out, "irar_tabla.csv"), index=False, encoding="utf-8-sig")
    t1 = R["t1"].rename(columns={"id_vu": "id_generador", "trazabilidad__id_vu": "id_irar", "t": "toneladas"})
    t1["material"] = t1["mat"].map(lambda i: MATS[int(i)])
    (t1.groupby(["anio", "id_generador", "id_irar", "material"], as_index=False)["toneladas"].sum().round(2)
       .to_csv(os.path.join(a.out, "flujos_generador_irar.csv"), index=False, encoding="utf-8-sig"))
    t2 = R["t2"].rename(columns={"id_vu": "id_irar", "trazabilidad__id_vu": "id_destino",
                                 "trazabilidad__nombre_establecimiento": "nombre_destino", "t": "toneladas"})
    t2["tipo_destino"] = t2["tipo"].map(lambda i: TIPOS[int(i)])
    t2["material"] = t2["mat"].map(lambda i: MATS[int(i)])
    (t2.groupby(["anio", "id_irar", "id_destino", "nombre_destino", "tipo_destino", "material"], as_index=False)
       ["toneladas"].sum().round(2)
       .to_csv(os.path.join(a.out, "flujos_irar_destino.csv"), index=False, encoding="utf-8-sig"))
    R["res"].to_csv(os.path.join(a.out, "resumen_tramo2.csv"), encoding="utf-8-sig")
    os.makedirs(os.path.dirname(PEND_FILE), exist_ok=True)
    pend = pd.DataFrame(list(R["loc"].pending.values()),
                        columns=["id_vu", "nombre", "razon_social", "comuna", "region"])
    pend.sort_values("id_vu").to_csv(PEND_FILE, index=False, encoding="utf-8-sig")
    n1, n2 = write_map(os.path.join(a.out, "mapa_IRAR.html"), R)
    cnt = R["nodes"].assign(tipo=R["nodes"]["tipo"].map(lambda i: TIPOS[int(i)])).groupby(["tipo", "ubicacion"]).size()
    print(cnt.to_string())
    print(f"{len(R['gens'])} generadores; tramo 1: {n1} flujos; tramo 2: {n2} flujos")
    print(f"Instalaciones sin coordenadas propias (para geocodificar): {len(pend)} -> {PEND_FILE}")
    print(R["res"][["recibido_irar_t", "pct_recibido_con_destino_declarado", "pct_salida_a_planta",
                    "pct_salida_a_disposicion"]].to_string())
    print("Listo:", os.path.join(a.out, "mapa_IRAR.html"))


if __name__ == "__main__":
    main()
