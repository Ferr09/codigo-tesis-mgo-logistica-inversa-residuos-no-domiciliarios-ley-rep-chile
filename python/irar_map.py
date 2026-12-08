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
MAT_COLORS = ["#60a5fa", "#cbd5e1", "#fbbf24", "#d4a373", "#c084fc", "#2dd4bf", "#a3e635", "#fb7185", "#94a3b8"]  # legibles sobre mapa oscuro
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


HTML = r"""<!DOCTYPE html><html lang="es"><head><meta charset="utf-8"><title>Red de logística inversa · SINADER</title>
<meta name="viewport" content="width=device-width,initial-scale=1,viewport-fit=cover">
<meta name="theme-color" content="#0d1117">
<link rel="stylesheet" href="https://cdnjs.cloudflare.com/ajax/libs/leaflet/1.9.4/leaflet.min.css">
<style>
:root{--bg:rgba(24,29,37,.58);--bg2:#0d1117;--card:#161b22;--card2:#1c2330;--pop:#161b22;--line:rgba(255,255,255,.09);--bd:#30363d;--hv:rgba(255,255,255,.08);--hv2:rgba(255,255,255,.16);--track:rgba(255,255,255,.08);--tx:#e6edf3;--mu:#8b949e;--ac:#22c55e;--onac:#04130a;--r:18px;--sh:0 10px 34px rgba(0,0,0,.42);--gb:rgba(255,255,255,.13);--hi:inset 0 1px 0 rgba(255,255,255,.10);--blur:blur(26px) saturate(180%)}
body.claro{--bg:rgba(255,255,255,.6);--bg2:#f4f6f9;--card:#ffffff;--card2:#f1f5f9;--pop:#ffffff;--line:rgba(15,23,42,.1);--bd:#cbd5e1;--hv:rgba(15,23,42,.06);--hv2:rgba(15,23,42,.11);--track:rgba(15,23,42,.08);--tx:#0f172a;--mu:#64748b;--ac:#16a34a;--onac:#ffffff;--sh:0 10px 30px rgba(15,23,42,.16);--gb:rgba(255,255,255,.75);--hi:inset 0 1px 0 rgba(255,255,255,.9),0 0 0 .5px rgba(15,23,42,.10)}
*{box-sizing:border-box}[hidden]{display:none!important}
html,body{height:100%;height:100dvh;margin:0;overflow:hidden;background:var(--bg2)}
body{font:13px/1.45 Inter,system-ui,-apple-system,"Segoe UI",Roboto,sans-serif;color:var(--tx);-webkit-font-smoothing:antialiased}
#map{position:absolute;inset:0;background:var(--bg2)}
button{font:inherit;color:inherit}
.glass{background:var(--bg);-webkit-backdrop-filter:var(--blur);backdrop-filter:var(--blur);border:1px solid var(--gb);border-radius:var(--r);box-shadow:var(--hi),var(--sh);color:var(--tx)}
@supports not ((backdrop-filter:blur(1px)) or (-webkit-backdrop-filter:blur(1px))){:root{--bg:rgba(24,29,37,.95)}body.claro{--bg:rgba(255,255,255,.96)}}
@media (prefers-reduced-transparency:reduce){:root{--bg:rgba(24,29,37,.95)}body.claro{--bg:rgba(255,255,255,.96)}}
.ib{border:0;background:var(--hv);width:32px;height:32px;border-radius:9px;display:inline-flex;align-items:center;justify-content:center;cursor:pointer;flex:none;transition:background .15s}
.ib:hover{background:var(--hv2)}
.ib svg{width:17px;height:17px;stroke:currentColor;fill:none;stroke-width:2;stroke-linecap:round;stroke-linejoin:round}
.mu{color:var(--mu)}.ey{font-size:11px;font-weight:600;letter-spacing:.06em;text-transform:uppercase;color:var(--mu)}
.num{font-variant-numeric:tabular-nums}
/* barra superior */
#top{position:absolute;z-index:1400;top:10px;left:10px;right:10px;height:50px;display:flex;align-items:center;gap:12px;padding:0 8px 0 12px}
.brand{display:flex;align-items:center;gap:10px;min-width:0;flex:1}
.logo{width:30px;height:30px;border-radius:9px;background:linear-gradient(135deg,#22c55e,#0ea5e9);display:flex;align-items:center;justify-content:center;flex:none}
.logo svg{width:18px;height:18px;stroke:#04130a;fill:none;stroke-width:2.4;stroke-linecap:round;stroke-linejoin:round}
.brand .t1{font-weight:700;font-size:14px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}.brand .t2{font-size:11px;color:var(--mu);white-space:nowrap}
.brand .short{display:none}
.seg{display:inline-flex;background:var(--hv);border-radius:10px;padding:3px;gap:2px}
.seg button{border:0;background:none;color:var(--mu);padding:6px 14px;border-radius:8px;font-weight:600;font-size:13px;cursor:pointer;transition:.15s;white-space:nowrap}
.seg button:hover{color:var(--tx)}.seg button.on{background:var(--ac);color:var(--onac)}
.tr{flex:1;display:flex;justify-content:flex-end}
#bm{width:auto;padding:0 10px;gap:6px;font-size:12px;font-weight:600}
/* chips */
#chips{position:absolute;z-index:1300;top:70px;left:10px;right:300px;display:flex;gap:6px;overflow-x:auto;scrollbar-width:none;padding:2px 0 6px}
#chips::-webkit-scrollbar{display:none}
.chip{position:relative;flex:none;cursor:pointer;--c:#8b949e;user-select:none}
.chip input{position:absolute;opacity:0;pointer-events:none}
.chip span{display:inline-flex;align-items:center;gap:7px;padding:6px 12px;border-radius:999px;border:1px solid var(--gb);background:var(--bg);-webkit-backdrop-filter:var(--blur);backdrop-filter:var(--blur);box-shadow:var(--hi),0 4px 14px rgba(0,0,0,.18);color:var(--mu);font-size:12.5px;font-weight:500;white-space:nowrap;transition:.15s}
.chip span i{width:9px;height:9px;border-radius:50%;background:var(--c);opacity:.45;flex:none}
.chip:hover span{color:var(--tx)}
.chip input:checked+span{color:var(--tx);border-color:color-mix(in srgb,var(--c) 70%,transparent);background:color-mix(in srgb,var(--c) 26%,var(--bg))}
.chip input:checked+span i{opacity:1;box-shadow:0 0 0 3px color-mix(in srgb,var(--c) 30%,transparent)}
.cb{flex:none;border:1px solid var(--gb);background:var(--bg);-webkit-backdrop-filter:var(--blur);backdrop-filter:var(--blur);box-shadow:var(--hi);color:var(--mu);border-radius:999px;padding:6px 11px;font-size:12px;cursor:pointer}
.cb:hover{color:var(--tx)}
/* panel de capas */
#panel{position:absolute;z-index:1300;top:70px;right:10px;width:280px;max-height:calc(100% - 150px);overflow:auto;padding:12px}
.ph{display:flex;align-items:center;justify-content:space-between;margin-bottom:6px}
.ph b{font-size:14px}
.sec{margin-top:12px}.sec>.ey{margin:0 0 4px 4px}
.lay{display:flex;align-items:center;gap:10px;padding:8px 10px;border-radius:10px;cursor:pointer;transition:background .15s}
.lay:hover{background:var(--hv)}
.lay input{display:none}
.lay .dot{width:12px;height:12px;border-radius:50%;flex:none}
.lay .nm{flex:1}.lay .nm small{display:block;color:var(--mu);font-size:11px}
.lay .ct{color:var(--mu);font-size:12px;font-variant-numeric:tabular-nums}
.lay input:not(:checked)~*{opacity:.32}
.swr{display:flex;align-items:center;gap:10px;padding:7px 10px;cursor:pointer;border-radius:10px}
.swr:hover{background:var(--hv)}.swr>span{flex:1}
.lk{width:20px;height:0;border-top:2px solid var(--ng);flex:none}.lk.d{border-top:2px dashed var(--n1)}
input.tg{appearance:none;-webkit-appearance:none;width:34px;height:20px;border-radius:999px;background:var(--bd);position:relative;cursor:pointer;flex:none;transition:.15s;margin:0}
input.tg::after{content:"";position:absolute;top:3px;left:3px;width:14px;height:14px;border-radius:50%;background:#fff;transition:.15s}
input.tg:checked{background:var(--ac)}input.tg:checked::after{left:17px}
#mtSeg{display:flex;width:100%;margin:4px 0 2px}#mtSeg button{flex:1;padding:5px 0;font-size:12px}
.hint{font-size:11.5px;color:var(--mu);margin:12px 4px 0;line-height:1.5}
#pOpen{position:absolute;z-index:1300;top:70px;right:10px;width:auto;height:38px;padding:0 14px;gap:8px;border-radius:12px;font-weight:600;font-size:13px}
/* tarjeta de resumen */
#kpi{position:absolute;z-index:1300;top:118px;left:10px;width:300px;max-height:calc(100% - 200px);overflow:auto;padding:14px}
#kHead{display:flex;align-items:flex-start;justify-content:space-between;gap:8px;cursor:pointer}
#kMini{display:none;font-weight:700;font-size:15px}
#kpi.min #kBody{display:none}#kpi.min #kMini{display:block}#kpi.min #kTg svg{transform:rotate(180deg)}
.big{font-size:30px;font-weight:750;letter-spacing:-.02em;line-height:1.1;margin-top:8px}
.row{display:flex;justify-content:space-between;margin-top:12px;font-size:12.5px}
.prog{height:6px;border-radius:9px;background:var(--track);overflow:hidden;margin-top:5px}.prog i{display:block;height:100%;background:linear-gradient(90deg,#22c55e,#0ea5e9);border-radius:9px;transition:width .3s}
.sub{margin-top:14px;font-size:12px;color:var(--mu)}
.bar{display:flex;height:9px;border-radius:9px;overflow:hidden;margin:6px 0 4px;background:var(--track)}.bar span{transition:width .3s}
.lg{display:flex;align-items:center;gap:7px;font-size:12.5px;padding:2px 0}.lg i{width:9px;height:9px;border-radius:50%;flex:none}.lg span{flex:1}.lg b{font-weight:600;font-variant-numeric:tabular-nums}
#sizes{display:flex;align-items:flex-end;gap:14px;margin-top:6px}
#sizes div{text-align:center;font-size:11px;color:var(--mu)}
#sizes i{display:block;margin:0 auto 3px;border:2px solid var(--ac);background:rgba(34,197,94,.28);border-radius:50%}
#cnt{display:flex;flex-wrap:wrap;gap:6px;margin-top:14px}
#cnt span{background:var(--hv);border-radius:999px;padding:3px 9px;font-size:11.5px;color:var(--mu)}#cnt b{color:var(--tx);font-weight:600}
/* linea de tiempo */
#timeline{position:absolute;z-index:1300;bottom:16px;left:50%;transform:translateX(-50%);display:flex;align-items:center;gap:8px;padding:6px;max-width:calc(100% - 140px)}
#years{display:flex;gap:2px;overflow-x:auto;scrollbar-width:none}#years::-webkit-scrollbar{display:none}
.yb{border:0;background:none;color:var(--mu);padding:7px 10px;border-radius:9px;cursor:pointer;font-weight:600;font-size:12.5px;font-variant-numeric:tabular-nums;flex:none;transition:.15s}
.yb:hover{color:var(--tx);background:var(--hv)}.yb.on{background:var(--ac);color:var(--onac)}
#play.on{background:var(--ac);color:var(--onac)}
/* leaflet */
.leaflet-tile-pane{filter:invert(1) hue-rotate(180deg) brightness(.82) contrast(.9) saturate(.35);transition:filter .25s}
body.claro .leaflet-tile-pane{filter:saturate(.55) brightness(1.03) contrast(.95)}
.leaflet-control-zoom{border:1px solid var(--gb)!important;box-shadow:var(--hi),var(--sh)!important;border-radius:14px!important;overflow:hidden;background:var(--bg);-webkit-backdrop-filter:var(--blur);backdrop-filter:var(--blur)}
.leaflet-control-zoom a{background:transparent!important;color:var(--tx)!important;border-bottom:1px solid var(--line)!important;width:36px!important;height:36px!important;line-height:36px!important}
.leaflet-bottom.leaflet-right{bottom:6px}
.leaflet-control-attribution{background:var(--bg)!important;-webkit-backdrop-filter:var(--blur);backdrop-filter:var(--blur);color:var(--mu)!important;font-size:10px!important;border-radius:6px 0 0 0}
.leaflet-control-attribution a{color:var(--mu)!important}
.leaflet-popup-content-wrapper,.leaflet-popup-tip{background:var(--bg);-webkit-backdrop-filter:var(--blur);backdrop-filter:var(--blur);color:var(--tx);box-shadow:var(--hi),var(--sh);border:1px solid var(--gb)}
.leaflet-popup-content-wrapper{border-radius:16px}
.leaflet-popup-content{margin:12px 14px;font:13px/1.45 Inter,system-ui,sans-serif;min-width:200px}
.leaflet-container a.leaflet-popup-close-button{color:var(--mu);top:6px;right:6px}
.leaflet-tooltip{background:var(--bg);-webkit-backdrop-filter:var(--blur);backdrop-filter:var(--blur);color:var(--tx);border:1px solid var(--gb);border-radius:12px;box-shadow:var(--sh);font:12px/1.45 Inter,system-ui,sans-serif;padding:7px 10px}
.leaflet-tooltip-top:before{display:none}
.pt{font-weight:700;font-size:14px;margin-right:14px;line-height:1.3}
.pp table{width:100%;border-collapse:collapse;margin-top:8px}.pp td{padding:3px 0;font-size:12.5px}.pp td:first-child{color:var(--mu);padding-right:12px}.pp td:last-child{text-align:right;font-variant-numeric:tabular-nums}
.pf{margin-top:8px;font-size:11.5px;color:var(--mu)}
.bd{display:inline-block;margin-top:6px;padding:2px 9px;border-radius:999px;font-size:11px;font-weight:600;color:var(--c);background:color-mix(in srgb,var(--c) 16%,transparent);border:1px solid color-mix(in srgb,var(--c) 38%,transparent);white-space:nowrap}
.clu{background:none;border:none}
.clu div{border:2px solid;border-radius:50%;display:flex;align-items:center;justify-content:center;font:700 11px/1 Inter,system-ui,sans-serif;box-shadow:0 2px 8px rgba(0,0,0,.4)}
.plist{max-height:220px;overflow:auto;margin-top:6px}.plist td{padding:2px 4px;font-size:12px}.plist td:last-child{text-align:right;white-space:nowrap;font-variant-numeric:tabular-nums}
body.datos .mapui{display:none!important}
/* pestaña de datos */
#dv{position:absolute;inset:0;z-index:1200;background:var(--bg2);padding:72px 12px 12px;display:grid;grid-template-columns:300px minmax(0,1fr);gap:12px}
#dSide{min-height:0;overflow:auto}
#dFT{display:none}
.card{background:var(--card);border:1px solid var(--line);border-radius:var(--r)}
#dfil{padding:14px;display:flex;flex-direction:column;gap:14px}
#dfil .f{display:flex;flex-direction:column;gap:6px}
#dfil .f>span{font-size:11px;font-weight:600;letter-spacing:.06em;text-transform:uppercase;color:var(--mu);display:flex;justify-content:space-between}
#dfil .f>span a{text-transform:none;letter-spacing:0;font-weight:500;color:var(--ac);cursor:pointer}
#dfil .seg{width:100%}#dfil .seg button{flex:1}
select,input[type=search]{width:100%;background:var(--bg2);color:var(--tx);border:1px solid var(--bd);border-radius:9px;padding:8px 10px;font:inherit;font-size:13px;outline:none;transition:border-color .15s}
select:focus,input[type=search]:focus{border-color:var(--ac)}
.chips{display:flex;flex-wrap:wrap;gap:6px}
.chips .chip span{background:var(--hv);-webkit-backdrop-filter:none;backdrop-filter:none;padding:5px 10px;font-size:12px}
.btn{border:0;background:var(--ac);color:var(--onac);border-radius:9px;padding:8px 14px;font-weight:600;cursor:pointer;display:inline-flex;align-items:center;gap:7px;white-space:nowrap}
.btn:hover{filter:brightness(1.1)}.btn svg{width:15px;height:15px;stroke:currentColor;fill:none;stroke-width:2.2;stroke-linecap:round;stroke-linejoin:round}
.btn2{border:1px solid var(--bd);background:none;color:var(--mu);border-radius:9px;padding:8px 12px;cursor:pointer}.btn2:hover{color:var(--tx);border-color:var(--mu)}
#dMain{display:flex;flex-direction:column;min-width:0;min-height:0;gap:10px}
#dTot{display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:10px}
.kc{background:var(--card);border:1px solid var(--line);border-radius:12px;padding:12px 14px;min-width:0;position:relative;overflow:hidden}
.kc:before{content:"";position:absolute;left:0;top:0;bottom:0;width:3px;background:var(--c,var(--ac))}
.kc .l{color:var(--mu);font-size:12px}.kc .v{font-size:22px;font-weight:750;letter-spacing:-.01em;margin-top:2px;font-variant-numeric:tabular-nums;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.kc .s{font-size:11.5px;color:var(--mu);margin-top:2px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
#dNote{font-size:11.5px;color:var(--mu)}
#dBar{display:flex;align-items:center;justify-content:space-between;gap:10px}#dCount{color:var(--mu);font-size:12.5px}
#dTab{flex:1;min-height:0;overflow:auto;-webkit-overflow-scrolling:touch;overscroll-behavior:contain}
#dTab table{border-collapse:separate;border-spacing:0;width:100%;min-width:1100px;font-size:12.5px}
#dTab th{position:sticky;top:0;z-index:1;background:var(--card2);color:var(--mu);font-size:11px;font-weight:600;letter-spacing:.04em;text-transform:uppercase;text-align:left;padding:10px;cursor:pointer;white-space:nowrap;user-select:none;border-bottom:1px solid var(--line)}
#dTab th:hover{color:var(--tx)}#dTab th.s{color:var(--ac)}
#dTab td{padding:8px 10px;border-bottom:1px solid var(--line);vertical-align:middle}
#dTab tbody tr:hover td{background:rgba(34,197,94,.06)}
#dTab .n{text-align:right;white-space:nowrap;font-variant-numeric:tabular-nums}
#dTab .id{color:var(--mu);font-variant-numeric:tabular-nums}
#dTab .nm{font-weight:600}
.md{display:inline-block;width:8px;height:8px;border-radius:50%;margin-right:6px}
.vb{border:1px solid var(--bd);background:none;color:var(--tx);border-radius:8px;padding:4px 9px;font-size:12px;cursor:pointer;white-space:nowrap}.vb:hover{border-color:var(--ac);color:var(--ac)}
#dMore{font-size:12px;color:var(--mu);padding:10px}
.empty{padding:40px;text-align:center;color:var(--mu)}
/* celular */
@media (max-width:760px){
 #top{top:8px;left:8px;right:8px;height:46px;gap:8px;padding:0 6px 0 8px}
 .brand .full,.brand .t2{display:none}.brand .short{display:inline}
 .seg button{padding:6px 12px}
 #bm .lbl{display:none}#bm{width:32px;padding:0}
 #chips{top:62px;left:8px;right:8px}
 #pOpen{top:108px;right:8px;height:36px;padding:0 12px}
 #panel{top:auto;bottom:0;left:0;right:0;width:auto;max-height:72dvh;border-radius:18px 18px 0 0;z-index:1500;padding:14px 14px calc(14px + env(safe-area-inset-bottom))}
 #panel:before{content:"";display:block;width:38px;height:4px;border-radius:9px;background:var(--bd);margin:-4px auto 8px}
 #kpi{top:auto;left:8px;right:8px;width:auto;bottom:calc(66px + env(safe-area-inset-bottom));max-height:50dvh;padding:12px 14px}
 #timeline{left:8px;right:8px;transform:none;max-width:none;bottom:calc(8px + env(safe-area-inset-bottom))}
 .leaflet-control-zoom{display:none}
 .leaflet-bottom.leaflet-right{bottom:calc(60px + env(safe-area-inset-bottom))}
 #dv{display:flex;flex-direction:column;padding:62px 8px calc(8px + env(safe-area-inset-bottom));gap:8px}
 #dSide{flex:none;max-height:58dvh}
 #dFT{display:flex;width:100%;align-items:center;justify-content:space-between;padding:11px 14px;border-radius:12px;border:1px solid var(--line);background:var(--card);font-weight:600;cursor:pointer}
 #dfil{margin-top:8px}#dfil.cerrado{display:none}
 select,input[type=search]{font-size:16px}
 #dMain{flex:1}
 #dTot{grid-template-columns:repeat(2,minmax(0,1fr));gap:8px}
 .kc{padding:9px 11px}.kc .v{font-size:17px}
 #dNote{display:none}
 #dTab table{min-width:900px;font-size:12px}
 #dTab th,#dTab td{padding:7px 8px}
}
</style></head><body>
<div id="map"></div>

<header id="top" class="glass">
 <div class="brand"><div class="logo"><svg viewBox="0 0 24 24"><path d="M7 19H4.8a1.8 1.8 0 0 1-1.6-2.7L7.5 9"/><path d="m11 19 3 3v-6l-3 3h6.2a1.8 1.8 0 0 0 1.6-2.7l-1.1-1.9"/><path d="m14 7.5-2.4-4.2a1.8 1.8 0 0 0-3.1 0l-1 1.7"/><path d="m3 9 4.5 0L9 4.8"/><path d="m20 13-3.1-5.4L12.5 9"/></svg></div>
  <div style="min-width:0"><div class="t1"><span class="full">Red de logística inversa</span><span class="short">Red REP</span></div><div class="t2">Residuos industriales no domiciliarios · SINADER</div></div></div>
 <div class="seg" id="tabs"><button id="tMap" class="on">Mapa</button><button id="tData">Datos</button></div>
 <div class="tr"><button class="ib" id="bm" title="Cambiar tema"><svg viewBox="0 0 24 24" id="bmI"></svg><span class="lbl" id="bmL"></span></button></div>
</header>

<div id="chips" class="mapui"></div>

<button id="pOpen" class="glass ib mapui" hidden><svg viewBox="0 0 24 24"><path d="m12 2 9 5-9 5-9-5 9-5z"/><path d="m3 12 9 5 9-5"/><path d="m3 17 9 5 9-5"/></svg>Capas</button>
<aside id="panel" class="glass mapui">
 <div class="ph"><b>Capas</b><button class="ib" id="pClose" title="Ocultar"><svg viewBox="0 0 24 24"><path d="M18 6 6 18M6 6l12 12"/></svg></button></div>
 <div class="sec"><div class="ey">Nodos</div>
  <label class="lay"><input type="checkbox" id="lg" checked><span class="dot" style="background:var(--ng);transform:scale(.6)"></span><span class="nm">Generadores</span><span class="ct" id="ng"></span></label>
  <label class="lay"><input type="checkbox" id="li" checked><span class="dot" style="background:var(--n0)"></span><span class="nm">IRAR<small>anillo hueco: ubicación aproximada</small></span><span class="ct" id="ni"></span></label>
  <label class="lay"><input type="checkbox" id="lp" checked><span class="dot" style="background:var(--n1)"></span><span class="nm">Plantas de valorización</span><span class="ct" id="np"></span></label>
  <label class="lay"><input type="checkbox" id="ld" checked><span class="dot" style="background:var(--n2)"></span><span class="nm">Disposición final</span><span class="ct" id="nd"></span></label>
 </div>
 <div class="sec"><div class="ey">Flujos <span style="text-transform:none;letter-spacing:0;font-weight:400">· líneas rectas</span></div>
  <label class="swr"><i class="lk"></i><span>Generador → IRAR</span><input type="checkbox" class="tg" id="lr1" checked></label>
  <label class="swr"><i class="lk d"></i><span>IRAR → planta / disposición</span><input type="checkbox" class="tg" id="lr2" checked></label>
  <div class="ey" style="margin:10px 0 0 4px">Flujo mínimo por línea</div>
  <div class="seg" id="mtSeg"><button data-v="0">Todos</button><button data-v="1">1 t</button><button data-v="10" class="on">10 t</button><button data-v="50">50 t</button><button data-v="100">100 t</button><button data-v="500">500 t</button></div>
 </div>
 <div class="sec"><div class="ey">Vista</div>
  <label class="swr"><span>Agrupar nodos cercanos</span><input type="checkbox" class="tg" id="cl" checked></label>
 </div>
 <div class="hint">Clic en una IRAR: muestra solo lo que entra y sale de ella. Clic en un grupo: acerca el mapa. Clic en el fondo: vuelve a todo.</div>
</aside>

<section id="kpi" class="glass mapui">
 <div id="kHead"><div><div class="ey" id="kTitle"></div><div id="kMini"></div></div><button class="ib" id="kTg" title="Minimizar"><svg viewBox="0 0 24 24"><path d="m18 15-6-6-6 6"/></svg></button></div>
 <div id="kBody">
  <div class="big num" id="kBig"></div><div class="mu">toneladas recibidas por IRAR</div>
  <div class="row"><span>Con destino declarado</span><b class="num" id="kDeclV"></b></div><div class="prog"><i id="kDecl"></i></div>
  <div class="sub">Destino de las salidas declaradas <span id="kOutT" class="num"></span></div>
  <div class="bar" id="kBar"></div><div id="kOut"></div>
  <div class="sub">Tamaño de los nodos (t recibidas)</div><div id="sizes"></div>
  <div id="cnt"></div>
 </div>
</section>

<div id="timeline" class="glass mapui"><button class="ib" id="play" title="Recorrer los años"><svg viewBox="0 0 24 24"><path d="m7 4 13 8-13 8z"/></svg></button><div id="years"></div></div>

<div id="dv" hidden>
 <aside id="dSide">
  <button id="dFT"><span>Filtros</span><span id="dFTi">▾</span></button>
  <div id="dfil" class="card">
   <div class="f"><span>Ver</span><div class="seg" id="dSeg"><button data-v="i" class="on">Instalaciones</button><button data-v="f">Flujos</button></div>
    <select id="dVista" hidden><option value="i">Instalaciones</option><option value="f">Flujos</option></select></div>
   <div class="f"><span>Buscar</span><input type="search" id="dQ" placeholder="Nombre, razón social o ID VU"></div>
   <div class="f"><span>Año</span><select id="dYr"></select></div>
   <div class="f"><span>Región</span><select id="dReg"></select></div>
   <div class="f"><span>Comuna</span><select id="dCom"></select></div>
   <div class="f" id="dLadoW" hidden><span>Región / comuna de</span><select id="dLado"><option value="a">Origen</option><option value="b">Destino</option><option value="x">Origen o destino</option></select></div>
   <div class="f"><span id="dTiposT">Tipo de instalación</span><div class="chips" id="dTipos"></div></div>
   <div class="f"><span>Material <a id="dMAll">todos / ninguno</a></span><div class="chips" id="dMats"></div></div>
   <button class="btn2" id="dReset">Limpiar filtros</button>
  </div>
 </aside>
 <main id="dMain">
  <div id="dTot"></div>
  <div id="dNote"></div>
  <div id="dBar"><span id="dCount"></span><button class="btn" id="dCsv"><svg viewBox="0 0 24 24"><path d="M12 3v12m0 0-4-4m4 4 4-4M4 17v2a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2v-2"/></svg>CSV</button></div>
  <div id="dTab" class="card"><table><thead id="dHead"></thead><tbody id="dBody"></tbody></table><div id="dMore"></div></div>
 </main>
</div>

<script src="https://cdnjs.cloudflare.com/ajax/libs/leaflet/1.9.4/leaflet.min.js"></script>
<script>
var YEARS=@YEARS@, MATS=@MATS@, COL=@COLORS@, REGS=@REGS@;
// N:[lat,lon,nombre,razon,comuna,region,tipo(0 IRAR,1 planta,2 disposicion,3 otro),ubicacion(0 aprox,1 exacta/geo),declara_salida,id_vu]
// GE:[lat,lon,nombre,comuna,region,rubro,id_vu,razon]   F1:[anio,gen,nodo,mat,t]   F2:[anio,nodoIRAR,nodoDestino,mat,t]
var N=@N@, GE=@GE@, F1=@F1@, F2=@F2@;
var NNAME=['IRAR','Planta de valorización','Disposición final','Otro destino'];
// paletas por tema: tonos claros sobre fondo oscuro y tonos mas saturados/oscuros sobre fondo claro
var PAL={oscuro:{m:COL.slice(),n:['#22c55e','#a78bfa','#f87171','#9ca3af'],g:'#60a5fa',hueco:'#0d1117',cluBg:'rgba(13,17,23,.88)',gTx:'#dbeafe',meta:'#0d1117'},
 claro:{m:['#2563eb','#475569','#d97706','#92400e','#9333ea','#0d9488','#4d7c0f','#e11d48','#64748b'],n:['#16a34a','#7c3aed','#dc2626','#6b7280'],g:'#1d4ed8',hueco:'#ffffff',cluBg:'rgba(255,255,255,.94)',gTx:'#1e3a8a',meta:'#f4f6f9'}};
var TEMA='oscuro',P=PAL.oscuro,NCOL=P.n.slice(),GCOL=P.g;
var PLUR={g:'generadores',0:'IRAR',1:'plantas de valorización',2:'sitios de disposición final',3:'otros destinos'};
var TCOL={'Generador':'var(--ng)','IRAR':'var(--n0)','Planta de valorización':'var(--n1)','Disposición final':'var(--n2)','Otro destino':'var(--n3)'};
var $=function(id){return document.getElementById(id)};
var movil=window.matchMedia('(max-width:760px)').matches;
var map=L.map('map',{preferCanvas:true,zoomControl:false}).setView([-33.45,-70.66],5);
L.control.zoom({position:'bottomright'}).addTo(map);
// mapa base: OpenStreetMap (sin clave de API). El tema oscuro se obtiene con un filtro CSS sobre las teselas.
var OSM=L.tileLayer('https://tile.openstreetmap.org/{z}/{x}/{y}.png',{maxZoom:19,
 attribution:'&copy; <a href="https://www.openstreetmap.org/copyright">OpenStreetMap</a> · Datos: MMA SINADER-RETC'}).addTo(map);
var ICO={luna:'<path d="M12 3a9 9 0 1 0 9 9 7 7 0 0 1-9-9z"/>',sol:'<circle cx="12" cy="12" r="4"/><path d="M12 2v2M12 20v2M4.9 4.9l1.4 1.4M17.7 17.7l1.4 1.4M2 12h2M20 12h2M4.9 19.1l1.4-1.4M17.7 6.3l1.4-1.4"/>'};
function setTema(t,redraw){TEMA=t;P=PAL[t];
 COL=P.m.slice();NCOL=P.n.slice();GCOL=P.g;document.body.classList.toggle('claro',t=='claro');
 var st=document.documentElement.style;COL.forEach(function(c,i){st.setProperty('--m'+i,c)});NCOL.forEach(function(c,i){st.setProperty('--n'+i,c)});st.setProperty('--ng',GCOL);
 document.querySelector('meta[name=theme-color]').content=P.meta;
 $('bmI').innerHTML=t=='oscuro'?ICO.sol:ICO.luna;$('bmL').textContent=t=='oscuro'?'Tema claro':'Tema oscuro';
 try{localStorage.setItem('tema',t)}catch(e){}
 if(redraw){refresh();if(!$('dv').hidden)dRender()}}
(function(){var t=null;try{t=localStorage.getItem('tema')}catch(e){}
 if(t!='claro'&&t!='oscuro')t=window.matchMedia&&window.matchMedia('(prefers-color-scheme: light)').matches?'claro':'oscuro';setTema(t,false)})();
$('bm').onclick=function(){setTema(TEMA=='oscuro'?'claro':'oscuro',true)};
var cv=L.canvas({padding:.5});
var gR=L.layerGroup().addTo(map), gG=L.layerGroup().addTo(map), gN=L.layerGroup().addTo(map), gC=L.layerGroup().addTo(map);
var sel=null, mk=[], inT=[], outT=[], maxT=1, nG=0, nN=0, nR=0, nC=0, S=null, hi=null, YV=YEARS[YEARS.length-1], MT=10;
function esc(s){return String(s==null?'':s).replace(/[&<>"]/g,function(c){return {'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]})}
function fmt(x){return Math.round(x).toLocaleString('es-CL')}
function on(id){return $(id).checked}
function rgba(h,a){var n=parseInt(h.slice(1),16);return 'rgba('+(n>>16)+','+(n>>8&255)+','+(n&255)+','+a+')'}
function chip(attr,col,txt,chk){return '<label class="chip" style="--c:'+col+'"><input type="checkbox" '+attr+(chk?' checked':'')+'><span><i></i>'+txt+'</span></label>'}
function pop(t,badge,col,rows,foot){return '<div class="pp"><div class="pt">'+esc(t)+'</div>'+(badge?'<span class="bd" style="--c:'+col+'">'+badge+'</span>':'')+
 '<table>'+rows.filter(function(r){return r[1]!==''&&r[1]!=null}).map(function(r){return '<tr><td>'+r[0]+'</td><td>'+r[1]+'</td></tr>'}).join('')+'</table>'+(foot?'<div class="pf">'+foot+'</div>':'')+'</div>'}

// ---------- chips de material
var mDiv=$('chips');
mDiv.innerHTML=MATS.map(function(m,i){return chip('data-m="'+i+'"','var(--m'+i+')',m,i<3||i==7)}).join('')+'<button class="cb" id="mAll">Todos</button><button class="cb" id="mNone">Ninguno</button>';
function matsOf(div){var s={};div.querySelectorAll('input').forEach(function(c){if(c.checked)s[c.dataset.m]=1});return s}
function matsOn(){return matsOf(mDiv)}
$('mAll').onclick=function(){mDiv.querySelectorAll('input').forEach(function(c){c.checked=true});sel=null;refresh()};
$('mNone').onclick=function(){mDiv.querySelectorAll('input').forEach(function(c){c.checked=false});sel=null;refresh()};

// ---------- linea de tiempo
var yDiv=$('years');
yDiv.innerHTML=['Todos'].concat(YEARS).map(function(y){return '<button class="yb" data-y="'+y+'">'+y+'</button>'}).join('');
function setYear(y){YV=y;yDiv.querySelectorAll('.yb').forEach(function(b){b.classList.toggle('on',b.dataset.y==y);if(b.dataset.y==y&&b.scrollIntoView)b.scrollIntoView({block:'nearest',inline:'center'})});sel=null;refresh()}
yDiv.onclick=function(e){var y=e.target.dataset&&e.target.dataset.y;if(!y)return;stopPlay();setYear(y)};
var playT=null;
function stopPlay(){if(playT){clearInterval(playT);playT=null;$('play').classList.remove('on')}}
$('play').onclick=function(){if(playT){stopPlay();return}$('play').classList.add('on');
 var i=YEARS.indexOf(YV);setYear(YEARS[(i+1)%YEARS.length]);
 playT=setInterval(function(){var i=YEARS.indexOf(YV);if(i>=YEARS.length-1){stopPlay();return}setYear(YEARS[i+1])},1600)};

function zf(){return Math.min(1.2,Math.max(.55,.55+.1*(map.getZoom()-4)))}
function rad(t){return (3+11*Math.sqrt(t/maxT))*zf()}
function recompute(){
 var ms=matsOn(),yi=(YV=='Todos')?-1:YEARS.indexOf(YV);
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
  L.circleMarker(it.ll,{renderer:cv,radius:2.6,stroke:false,fillColor:GCOL,fillOpacity:.8})
   .bindPopup(pop(p[2]||p[7],'Generador',GCOL,[['Ubicación',esc(p[3])+', '+esc(p[4])],['Rubro',esc(p[5])],['Envía a IRAR','<b>'+fmt(S.gT[it.i])+' t</b>'],['ID VU',p[6]]])).addTo(gG);return}
 var i=it.i,p=N[i],c=NCOL[p[6]],ex=p[7]==1;
 var m=L.circleMarker(it.ll,{renderer:cv,radius:rad(inT[i]),color:c,weight:2,fillColor:ex?c:P.hueco,fillOpacity:ex?.42:.6});
 var rows=[['Ubicación',esc(p[4])+', '+esc(p[5])],['Recibe','<b>'+fmt(inT[i])+' t</b>']];
 if(p[6]==0)rows.push(['Envía (declarado)',p[8]?'<b>'+fmt(outT[i])+' t</b>':'<i>no declara</i>']);
 rows.push(['ID VU',p[9]]);
 m.bindPopup(pop(p[2]||p[3],NNAME[p[6]],c,rows,(ex?'Ubicación registrada (RETC, geocodificada o manual)':'Ubicación aproximada (centro de comuna)')+(p[6]==0?'<br>Mostrando solo los flujos de esta IRAR':'')));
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
 var icon=L.divIcon({className:'clu',iconSize:[d,d],html:'<div style="width:'+d+'px;height:'+d+'px;border-color:'+col+';border-width:'+(g?1.5:2)+'px;background:'+(g?rgba(col,.22):P.cluBg)+';color:'+(g?P.gTx:col)+'">'+n.toLocaleString('es-CL')+'</div>'});
 var m=L.marker(pos,{icon:icon,riseOnHover:true,zIndexOffset:g?-1000:1000-100*kind}).addTo(gC);nC++;
 m.bindTooltip('<b>'+n+' '+PLUR[kind]+'</b><br>'+fmt(c.t)+' t '+(g?'enviadas':'recibidas')+'<br><span class="mu">Clic para acercar</span>',{direction:'top',offset:[0,-d/2]});
 m.on('click',function(e){L.DomEvent.stopPropagation(e);
  var b=L.latLngBounds(c.m.map(function(x){return x.ll})),same=b.getNorthEast().distanceTo(b.getSouthWest())<30;
  if(map.getZoom()<15&&!same){map.fitBounds(b.pad(.25),{maxZoom:16});return}
  var rows=c.m.slice().sort(function(a,b){return b.t-a.t}).slice(0,40).map(function(x){return '<tr><td>'+esc(itemName(x))+'</td><td>'+fmt(x.t)+' t</td></tr>'}).join('');
  L.popup({maxWidth:340}).setLatLng(ll).setContent('<div class="pt">'+n+' '+PLUR[kind]+'</div><div class="mu">en este punto'+(n>40?' (40 mayores)':'')+'</div><div class="plist"><table>'+rows+'</table></div>').openOn(map)});
}
function drawNodes(){
 gG.clearLayers();gN.clearLayers();gC.clearLayers();mk=[];nG=0;nN=0;nC=0;var groups={},CT=[0,0,0,0],cg=0;
 function push(k,it){(groups[k]=groups[k]||[]).push(it)}
 Object.keys(S.gT).forEach(function(g){var p=GE[g];cg++;if(!on('lg'))return;nG++;push('g',{ll:L.latLng(p[0],p[1]),t:S.gT[g],k:'g',i:+g})});
 N.forEach(function(p,i){if(inT[i]<=0&&outT[i]<=0)return;CT[p[6]]++;if(!nodeOn(p[6]))return;nN++;push(p[6],{ll:L.latLng(p[0],p[1]),t:inT[i]||outT[i],k:p[6],i:i})});
 $('ng').textContent=cg.toLocaleString('es-CL');$('ni').textContent=CT[0];$('np').textContent=CT[1];$('nd').textContent=CT[2]+CT[3];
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
 $('sizes').innerHTML=[maxT,maxT/4,maxT/16].map(function(t){var r=rad(t);
  return '<div><i style="width:'+2*r+'px;height:'+2*r+'px"></i>'+fmt(t)+' t</div>'}).join('');
 var o=S.out,tot=o[0]+o[1]+o[2]+o[3],T=tot||1,pd=S.recIR?100*S.recDecl/S.recIR:0;
 $('kTitle').textContent='Resumen '+(YV=='Todos'?YEARS[0]+'–'+YEARS[YEARS.length-1]:YV);
 $('kBig').textContent=fmt(S.recIR);$('kMini').textContent=fmt(S.recIR)+' t recibidas por IRAR';
 $('kDeclV').textContent=pd.toFixed(0)+'%';$('kDecl').style.width=pd+'%';
 $('kOutT').textContent='· '+fmt(tot)+' t';
 var seg=[[o[1],NCOL[1],'A planta de valorización'],[o[2],NCOL[2],'A disposición final'],[o[0]+o[3],'#64748b','A otra IRAR u otro']];
 $('kBar').innerHTML=seg.map(function(s){return '<span style="width:'+(100*s[0]/T)+'%;background:'+s[1]+'"></span>'}).join('');
 $('kOut').innerHTML=seg.map(function(s){return '<div class="lg"><i style="background:'+s[1]+'"></i><span>'+s[2]+'</span><b>'+(100*s[0]/T).toFixed(0)+'%</b></div>'}).join('');
 $('cnt').innerHTML='<span><b>'+nG.toLocaleString('es-CL')+'</b> generadores</span><span><b>'+nN+'</b> instalaciones</span><span><b>'+nR.toLocaleString('es-CL')+'</b> flujos</span>'+(sel!==null?'<span style="color:#fbbf24">IRAR seleccionada</span>':'');
}
function drawRoutes(){
 gR.clearLayers();nR=0;var list=[],mx=1;
 function take(pairs,leg){Object.keys(pairs).forEach(function(k){var p=pairs[k];
  if(sel!==null){if((leg==1?p.b:p.a)!==sel)return}else if(p.t<MT)return;
  if(leg==2&&!nodeOn(N[p.b][6]))return;list.push([p,leg]);if(p.t>mx)mx=p.t})}
 if(on('lr1'))take(S.p1,1); if(on('lr2'))take(S.p2,2);
 list.forEach(function(x){var p=x[0],leg=x[1],a=leg==1?GE[p.a]:N[p.a],b=N[p.b];
  L.polyline([[a[0],a[1]],[b[0],b[1]]],{renderer:cv,color:leg==1?COL[p.m]:NCOL[N[p.b][6]],weight:.6+2.6*Math.sqrt(p.t/mx),
   opacity:sel!==null?.9:(leg==1?.35:.6),dashArray:leg==2?'5 4':null})
   .bindPopup(pop((leg==1?(a[2]||a[7]):(a[2]||a[3]))+' → '+(b[2]||b[3]),leg==1?'Generador → IRAR':'IRAR → '+NNAME[N[p.b][6]].toLowerCase(),leg==1?GCOL:NCOL[N[p.b][6]],
    [['Toneladas','<b>'+fmt(p.t)+' t</b>'],['Material principal','<span class="md" style="background:'+COL[p.m]+'"></span>'+MATS[p.m]]])).addTo(gR)});
 nR=list.length;legend();
}
function refresh(){S=recompute();drawNodes();drawRoutes()}
['lg','li','lp','ld','lr1','lr2','cl'].forEach(function(id){$(id).onchange=function(){sel=null;refresh()}});
mDiv.onchange=function(){sel=null;refresh()};
$('mtSeg').onclick=function(e){var v=e.target.dataset&&e.target.dataset.v;if(v==null)return;MT=+v;
 $('mtSeg').querySelectorAll('button').forEach(function(b){b.classList.toggle('on',b===e.target)});sel=null;drawRoutes()};
map.on('click',function(){if(hi){map.removeLayer(hi);hi=null}if(sel!==null){sel=null;drawRoutes()}});
map.on('zoomend',function(){if(on('cl'))drawNodes();else{mk.forEach(function(a){a[0].setRadius(rad(inT[a[1]]))});legend()}});
setYear(YV);
(function(){var pts=N.filter(function(p){return p[6]==0}).map(function(p){return [p[0],p[1]]});
 if(pts.length)map.fitBounds(pts,movil?{paddingTopLeft:[10,110],paddingBottomRight:[10,130]}:{paddingTopLeft:[320,110],paddingBottomRight:[300,70]})})();

// ---------- panel ocultable, tarjeta minimizable
function panel(v){$('panel').hidden=!v;$('pOpen').hidden=v}
$('pClose').onclick=function(){panel(false)};$('pOpen').onclick=function(){panel(true)};
$('kHead').onclick=function(){$('kpi').classList.toggle('min')};
if(movil){panel(false);$('kpi').classList.add('min')}
window.addEventListener('resize',function(){map.invalidateSize()});

// ---------- pestaña de datos
var dv=$('dv');
var TIPOS=[['g','Generadores','var(--ng)'],['0','IRAR','var(--n0)'],['1','Plantas de valorización','var(--n1)'],['2','Disposición final','var(--n2)'],['3','Otros destinos','var(--n3)']];
var TRAMOS=[['1','Generador → IRAR','var(--ng)'],['2a','IRAR → planta','var(--n1)'],['2b','IRAR → disposición final','var(--n2)'],['2c','IRAR → otra IRAR u otro','var(--n3)']];
function showTab(d){document.body.classList.toggle('datos',d);dv.hidden=!d;$('tMap').className=d?'':'on';$('tData').className=d?'on':'';
 if(d){stopPlay();dRender()}else setTimeout(function(){map.invalidateSize()},30)}
$('tMap').onclick=function(){showTab(false)};$('tData').onclick=function(){showTab(true)};
['Todos'].concat(YEARS).forEach(function(y){var o=document.createElement('option');o.text=y;$('dYr').add(o)});$('dYr').value=YEARS[YEARS.length-1];
$('dMats').innerHTML=MATS.map(function(m,i){return chip('data-m="'+i+'"','var(--m'+i+')',m,true)}).join('');
$('dMAll').onclick=function(){var b=$('dMats').querySelectorAll('input'),any=[].some.call(b,function(c){return !c.checked});b.forEach(function(c){c.checked=any});dRender()};
// universo de instalaciones: generadores y nodos de la red
var U=GE.map(function(p,i){return {k:'g',i:i,id:p[6],nom:p[2],raz:p[7],com:p[3],reg:p[4],lat:p[0],lon:p[1],ex:1}})
 .concat(N.map(function(p,i){return {k:String(p[6]),i:i,id:p[9],nom:p[2],raz:p[3],com:p[4],reg:p[5],lat:p[0],lon:p[1],ex:p[7]}}));
function rIdx(r){var i=REGS.indexOf(r);return i<0?99:i}
function fillReg(){var s={};U.forEach(function(u){if(u.reg)s[u.reg]=1});
 var l=Object.keys(s).sort(function(a,b){return rIdx(a)-rIdx(b)||a.localeCompare(b)});
 $('dReg').innerHTML='<option value="">Todas las regiones</option>'+l.map(function(r){return '<option>'+esc(r)+'</option>'}).join('')}
function fillCom(){var r=$('dReg').value,s={},cur=$('dCom').value;U.forEach(function(u){if(u.com&&(!r||u.reg==r))s[u.com]=1});
 var l=Object.keys(s).sort(function(a,b){return a.localeCompare(b,'es')});
 $('dCom').innerHTML='<option value="">Todas las comunas</option>'+l.map(function(c){return '<option>'+esc(c)+'</option>'}).join('');if(s[cur])$('dCom').value=cur}
function fillTipos(){var f=$('dVista').value=='f',L2=f?TRAMOS:TIPOS;$('dTiposT').textContent=f?'Tramo':'Tipo de instalación';$('dLadoW').hidden=!f;
 $('dTipos').innerHTML=L2.map(function(t){return chip('data-t="'+t[0]+'"',t[2],t[1],true)}).join('')}
fillReg();fillCom();fillTipos();
var sortK=null,sortD=-1,ROWS=[],COLS=[];
function tiposOn(){var s={};$('dTipos').querySelectorAll('input').forEach(function(c){if(c.checked)s[c.dataset.t]=1});return s}
function norm(s){return String(s==null?'':s).normalize('NFD').replace(/[̀-ͯ]/g,'').toLowerCase()}
function okPlace(u,r,c){return (!r||u.reg==r)&&(!c||u.com==c)}
function okQ(u,q){return !q||norm(u.nom).indexOf(q)>=0||norm(u.raz).indexOf(q)>=0||String(u.id)==q}
function kc(l,v,s,c){return '<div class="kc"'+(c?' style="--c:'+c+'"':'')+'><div class="l">'+l+'</div><div class="v" title="'+esc(String(v).replace(/<[^>]+>/g,''))+'">'+v+'</div>'+(s?'<div class="s" title="'+esc(s)+'">'+esc(s)+'</div>':'')+'</div>'}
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
  COLS=[['anio','Año'],['tramo','Tramo'],['idA','ID origen'],['a','Origen'],['comA','Comuna origen'],['regA','Región origen'],['idB','ID destino'],['b','Destino'],['tipoB','Tipo destino'],['comB','Comuna destino'],['regB','Región destino'],['mat','Material'],['t','Toneladas',1],['_ver','']];
  var oA={},oB={},tot=0;rows.forEach(function(x){tot+=x.t;oA[x.idA]=1;oB[x.idB]=1});
  $('dTot').innerHTML=kc('Flujos',rows.length.toLocaleString('es-CL'),yv=='Todos'?'todos los años':'año '+yv,'var(--ng)')+kc('Toneladas',fmt(tot)+' t','suma de los flujos filtrados','var(--n0)')+
   kc('Orígenes',Object.keys(oA).length.toLocaleString('es-CL'),'instalaciones que envían','var(--n1)')+kc('Destinos',Object.keys(oB).length.toLocaleString('es-CL'),'instalaciones que reciben','#fbbf24');
  $('dNote').textContent='';
  if(!sortK)sortK='t';return rows}
 var gS=new Float64Array(GE.length),nI=new Float64Array(N.length),nO=new Float64Array(N.length),gm=new Float64Array(GE.length*M),nm=new Float64Array(N.length*M);
 F1.forEach(function(f){if(yi>=0&&f[0]!=yi)return;if(!ms[f[3]])return;gS[f[1]]+=f[4];gm[f[1]*M+f[3]]+=f[4];nI[f[2]]+=f[4];nm[f[2]*M+f[3]]+=f[4]});
 F2.forEach(function(f){if(yi>=0&&f[0]!=yi)return;if(!ms[f[3]])return;nO[f[1]]+=f[4];nI[f[2]]+=f[4];nm[f[2]*M+f[3]]+=f[4]});
 function princ(a,i){var b=-1,bt=0;for(var j=0;j<M;j++)if(a[i*M+j]>bt){bt=a[i*M+j];b=j}return b<0?'':MATS[b]}
 var rows=[],cnt={},sR=0,sE=0,top=null;
 U.forEach(function(u){if(!ts[u.k])return;var g=u.k=='g',rec=g?null:nI[u.i],env=g?gS[u.i]:(u.k=='0'?(N[u.i][8]?nO[u.i]:null):null);
  if(!(rec>0||env>0))return;if(!okPlace(u,r,c)||!okQ(u,q))return;
  var row={id:u.id,nom:u.nom||u.raz,raz:u.raz,tipo:g?'Generador':NNAME[+u.k],com:u.com,reg:u.reg,mat:g?princ(gm,u.i):princ(nm,u.i),rec:rec,env:env,
   ub:u.ex?'Registrada':'Aprox. (comuna)',peso:rec>0?rec:env,_u:u};
  rows.push(row);if(!top||row.peso>top.peso)top=row;
  cnt[u.k]=(cnt[u.k]||0)+1;sR+=rec||0;sE+=env||0});
 COLS=[['id','ID VU'],['nom','Nombre'],['raz','Razón social'],['tipo','Tipo'],['com','Comuna'],['reg','Región'],['mat','Material principal'],['rec','Recibido (t)',1],['env','Enviado (t)',1],['ub','Ubicación'],['_ver','']];
 var parts=TIPOS.filter(function(t){return cnt[t[0]]}).map(function(t){return cnt[t[0]].toLocaleString('es-CL')+' '+(t[0]=='g'?'generadores':t[0]=='0'?'IRAR':t[1].toLowerCase())});
 $('dTot').innerHTML=kc('Instalaciones',rows.length.toLocaleString('es-CL'),parts.join(' · '),'var(--ng)')+kc('Recibido',fmt(sR)+' t','llega a las instalaciones','var(--n0)')+
  kc('Enviado',fmt(sE)+' t','a IRAR o salidas declaradas','var(--n1)')+kc('Mayor volumen',top?esc(top.nom):'—',top?fmt(top.peso)+' t · '+top.com:'','#fbbf24');
 $('dNote').textContent='Recibido: lo que llega a la instalación (desde generadores y otras IRAR). Enviado: lo que un generador entrega a IRAR, o lo que una IRAR declara como salida.';
 if(!sortK)sortK='peso';return rows
}
var MAXR=1000;
function cell(c,r,j){var v=r[c[0]];
 if(c[0]=='_ver')return '<td><button class="vb" data-j="'+j+'">◎ Ver en mapa</button></td>';
 if(c[2])return '<td class="n">'+(v==null?(c[0]=='env'&&r.tipo=='IRAR'?'<i class="mu">no declara</i>':''):v.toLocaleString('es-CL',{maximumFractionDigits:1}))+'</td>';
 if(c[0]=='tipo'||c[0]=='tipoB')return '<td><span class="bd" style="--c:'+(TCOL[v]||'#9ca3af')+';margin:0">'+esc(v)+'</span></td>';
 if(c[0]=='mat')return '<td style="white-space:nowrap">'+(v?'<span class="md" style="background:var(--m'+MATS.indexOf(v)+')"></span>':'')+esc(v)+'</td>';
 if(c[0]=='id'||c[0]=='idA'||c[0]=='idB')return '<td class="id">'+esc(v)+'</td>';
 if(c[0]=='nom'||c[0]=='a'||c[0]=='b')return '<td class="nm">'+esc(v)+'</td>';
 return '<td>'+esc(v)+'</td>'}
function dRender(){
 ROWS=dCompute();var k=sortK,d=sortD;
 ROWS.sort(function(a,b){var x=a[k],y=b[k];if(x==null&&y==null)return 0;if(x==null)return 1;if(y==null)return -1;
  return (typeof x=='number'&&typeof y=='number'?x-y:String(x).localeCompare(String(y),'es'))*d});
 $('dHead').innerHTML='<tr>'+COLS.map(function(c){return '<th data-k="'+c[0]+'" class="'+(c[2]?'n ':'')+(c[0]==k?'s':'')+'">'+c[1]+(c[0]==k?(d>0?' ↑':' ↓'):'')+'</th>'}).join('')+'</tr>';
 $('dBody').innerHTML=ROWS.length?ROWS.slice(0,MAXR).map(function(r,j){return '<tr>'+COLS.map(function(c){return cell(c,r,j)}).join('')+'</tr>'}).join(''):'<tr><td colspan="'+COLS.length+'" class="empty">Sin resultados con estos filtros</td></tr>';
 var lab=(COLS.filter(function(c){return c[0]==k})[0]||[0,'toneladas'])[1];
 $('dCount').innerHTML='<b style="color:var(--tx)">'+Math.min(ROWS.length,MAXR).toLocaleString('es-CL')+'</b> de '+ROWS.length.toLocaleString('es-CL')+' filas · orden: '+esc(lab.toLowerCase());
 $('dMore').textContent=ROWS.length>MAXR?'Se muestran las primeras '+MAXR.toLocaleString('es-CL')+' filas. El CSV incluye todas.':'';
}
$('dHead').onclick=function(e){var k=e.target.dataset&&e.target.dataset.k;if(!k||k=='_ver')return;if(sortK==k)sortD=-sortD;else{sortK=k;sortD=(k=='rec'||k=='env'||k=='t'||k=='peso')?-1:1}dRender()};
$('dBody').onclick=function(e){var j=e.target.dataset&&e.target.dataset.j;if(j==null)return;var u=ROWS[+j]._u;
 showTab(false);if(hi)map.removeLayer(hi);map.setView([u.lat,u.lon],15);
 hi=L.circleMarker([u.lat,u.lon],{radius:20,color:'#fbbf24',weight:4,fill:false,interactive:false}).addTo(map)};
$('dSeg').onclick=function(e){var v=e.target.dataset&&e.target.dataset.v;if(!v)return;$('dVista').value=v;
 $('dSeg').querySelectorAll('button').forEach(function(b){b.classList.toggle('on',b===e.target)});sortK=null;sortD=-1;fillTipos();dRender()};
$('dReg').onchange=function(){fillCom();dRender()};
['dYr','dCom','dLado'].forEach(function(id){$(id).onchange=dRender});
$('dTipos').onchange=dRender;$('dMats').onchange=dRender;
var qT;$('dQ').oninput=function(){clearTimeout(qT);qT=setTimeout(dRender,250)};
$('dReset').onclick=function(){$('dYr').value=YEARS[YEARS.length-1];$('dReg').value='';fillCom();$('dCom').value='';$('dQ').value='';$('dLado').value='a';
 $('dfil').querySelectorAll('.chips input').forEach(function(c){c.checked=true});dRender()};
$('dFT').onclick=function(){var c=$('dfil').classList.toggle('cerrado');$('dFTi').textContent=c?'▾':'▴'};
if(movil)$('dfil').classList.add('cerrado');
$('dCsv').onclick=function(){
 var cols=COLS.filter(function(c){return c[0]!='_ver'}),sep=';';
 function cl(v){if(v==null)return '';if(typeof v=='number')return String(Math.round(v*100)/100).replace('.',',');v=String(v);return /[;"\n]/.test(v)?'"'+v.replace(/"/g,'""')+'"':v}
 var txt='﻿'+cols.map(function(c){return c[1]}).join(sep)+'\n'+ROWS.map(function(r){return cols.map(function(c){return cl(r[c[0]])}).join(sep)}).join('\n');
 var a=document.createElement('a');a.href=URL.createObjectURL(new Blob([txt],{type:'text/csv;charset=utf-8'}));
 a.download=($('dVista').value=='f'?'flujos':'instalaciones')+'_'+$('dYr').value+($('dReg').value?'_'+norm($('dReg').value).replace(/[^a-z0-9]+/g,'-'):'')+'.csv';
 document.body.appendChild(a);a.click();a.remove()};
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
