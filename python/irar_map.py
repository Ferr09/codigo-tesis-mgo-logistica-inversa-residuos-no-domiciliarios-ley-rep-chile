#!/usr/bin/env python3
"""Mapa de IRAR a partir de las bases SINADER (gi-sinader-*.xlsx).

Lee todos los archivos que calcen con el patron, une los anios y genera:
  - outputs/mapas/irar_tabla.csv : una fila por IRAR, con toneladas por anio y tipo de ubicacion
  - outputs/mapas/mapa_IRAR.html : mapa Leaflet sobre OpenStreetMap, con selector de anio

Uso:
  python python/irar_map.py --data-dir data/raw --out outputs/mapas
"""
import argparse, glob, json, os, random, re, unicodedata
import pandas as pd

COLS = ["año", "id_vu", "comuna", "region", "latitud", "longitud",
        "cantidad_toneladas", "tratamiento_n2_name", "tratamiento_n3_name",
        "trazabilidad__id_vu", "trazabilidad__nombre_establecimiento",
        "trazabilidad__razon_social", "trazabilidad__comuna",
        "trazabilidad__region", "es_outlier"]


def norm(s):
    s = unicodedata.normalize("NFKD", str(s)).encode("ascii", "ignore").decode()
    return s.upper().strip()


def read_file(path):
    print("Leyendo", os.path.basename(path), "...", flush=True)
    xl = pd.ExcelFile(path)
    sheet = "Datos" if "Datos" in xl.sheet_names else xl.sheet_names[0]
    df = xl.parse(sheet, dtype=str, usecols=lambda c: c.strip().lower() in COLS)
    df.columns = [c.strip().lower() for c in df.columns]
    if "es_outlier" not in df:           # la base 2024 no trae esta columna
        df["es_outlier"] = "0"
    return df


def load(data_dir, pattern):
    files = sorted(glob.glob(os.path.join(data_dir, pattern)))
    if not files:
        raise SystemExit(f"No hay archivos {pattern} en {data_dir}")
    df = pd.concat([read_file(f) for f in files], ignore_index=True)
    df["t"] = pd.to_numeric(df["cantidad_toneladas"].str.replace(",", ".", regex=False), errors="coerce")
    df["lat"] = pd.to_numeric(df["latitud"], errors="coerce")
    df["lon"] = pd.to_numeric(df["longitud"], errors="coerce")
    df["anio"] = pd.to_numeric(df["año"], errors="coerce").astype("Int64")
    return df


def build_table(df):
    # ubicacion exacta: IRAR que tambien declaran como generadores (con lat/lon)
    exact = df.dropna(subset=["lat", "lon"]).groupby("id_vu")[["lat", "lon"]].median()
    # centroide de comuna a partir de los generadores de esa comuna
    df["ck"] = df["comuna"].map(norm) + "|" + df["region"].map(norm)
    cent = df.dropna(subset=["lat", "lon"]).groupby("ck")[["lat", "lon"]].median()

    is_irar = df["tratamiento_n2_name"].fillna("").str.contains("I.R.A.R", regex=False)
    irar = df[is_irar & (df["es_outlier"].fillna("0") != "1") & (df["t"] > 0)].copy()
    irar["ck"] = irar["trazabilidad__comuna"].map(norm) + "|" + irar["trazabilidad__region"].map(norm)

    rows = []
    for k, x in irar.groupby("trazabilidad__id_vu"):
        r = x.iloc[0]
        n3 = x.groupby("tratamiento_n3_name")["t"].sum().sort_values(ascending=False)
        if k in exact.index:
            lat, lon = exact.loc[k]; prec = "exacta"
        elif r["ck"] in cent.index:
            lat, lon = cent.loc[r["ck"]]; prec = "centroide comuna"
        else:
            lat = lon = None; prec = "sin ubicacion"
        por_anio = x.groupby("anio")["t"].sum().round(1)
        rows.append(dict(
            id_vu=k, nombre=r["trazabilidad__nombre_establecimiento"],
            razon_social=r["trazabilidad__razon_social"], comuna=r["trazabilidad__comuna"],
            region=r["trazabilidad__region"], lat=lat, lon=lon, ubicacion=prec,
            material_principal=(n3.index[0].replace("Pretratamiento de ", "") if len(n3) else ""),
            **{f"t_{int(a)}": v for a, v in por_anio.items()},
            n_generadores=x["id_vu"].nunique()))
    out = pd.DataFrame(rows)
    tcols = [c for c in out.columns if c.startswith("t_")]
    out[tcols] = out[tcols].fillna(0)
    return out


HTML = """<!DOCTYPE html><html lang="es"><head><meta charset="utf-8"><title>IRAR en Chile (SINADER)</title>
<meta name="viewport" content="width=device-width,initial-scale=1">
<link rel="stylesheet" href="https://cdnjs.cloudflare.com/ajax/libs/leaflet/1.9.4/leaflet.min.css">
<style>html,body,#map{height:100%;margin:0}body{font-family:system-ui,sans-serif}
.box{position:absolute;z-index:1000;top:10px;right:10px;background:#fff;padding:10px 12px;border-radius:6px;box-shadow:0 1px 5px rgba(0,0,0,.35);font-size:12px;line-height:1.6;max-width:260px}
.dot{display:inline-block;width:11px;height:11px;border-radius:50%;margin-right:5px;vertical-align:middle}</style></head><body>
<div id="map"></div>
<div class="box"><b>IRAR receptoras (SINADER)</b><br>Año: <select id="yr"></select><br>
Tamaño: toneladas recibidas en el año<br>
<span class="dot" style="background:#1b7f5c"></span>Ubicación exacta<br>
<span class="dot" style="border:2px solid #d9822b;background:#fff;box-sizing:border-box"></span>Aproximada (centro de comuna)<br>
<span id="cnt" style="color:#666"></span></div>
<script src="https://cdnjs.cloudflare.com/ajax/libs/leaflet/1.9.4/leaflet.min.js"></script>
<script>
var YEARS=@YEARS@, P=@DATA@;
var map=L.map('map').setView([-33.45,-70.66],6);
L.tileLayer('https://tile.openstreetmap.org/{z}/{x}/{y}.png',{maxZoom:18,attribution:'&copy; OpenStreetMap contributors'}).addTo(map);
var layer=L.layerGroup().addTo(map), sel=document.getElementById('yr');
['Todos'].concat(YEARS).forEach(function(y){var o=document.createElement('option');o.text=y;sel.add(o);});
function draw(){layer.clearLayers();var y=sel.value,n=0;
 P.forEach(function(p){var t=(y=='Todos')?p.tt:(p.t[y]||0); if(t<=0)return; n++; var ex=p.u=='exacta';
  var c=L.circleMarker([p.la,p.lo],{radius:Math.max(4,Math.sqrt(t)/6),color:ex?'#1b7f5c':'#d9822b',weight:2,fillColor:ex?'#1b7f5c':'#fff',fillOpacity:ex?.55:.2});
  var det=YEARS.map(function(a){return a+': '+(p.t[a]||0).toLocaleString('es-CL')+' t'}).join('<br>');
  c.bindPopup('<b>'+p.n+'</b><br>'+p.r+'<br>'+p.c+', '+p.g+'<br>Material principal: '+p.m+'<br>Generadores: '+p.ng+'<br>'+det+'<br><i>Ubicación: '+p.u+'</i>');
  layer.addLayer(c);});
 document.getElementById('cnt').textContent=n+' IRAR mostradas';}
sel.onchange=draw; draw();
if(layer.getLayers().length) map.fitBounds(layer.getBounds().pad(.05));
</script></body></html>"""


def write_map(tab, path):
    years = sorted(int(c[2:]) for c in tab.columns if c.startswith("t_"))
    random.seed(1)  # desplazamiento minimo y reproducible para puntos aproximados
    pts = []
    for _, r in tab.dropna(subset=["lat"]).iterrows():
        la, lo = r["lat"], r["lon"]
        if r["ubicacion"] != "exacta":
            la += random.uniform(-.012, .012); lo += random.uniform(-.012, .012)
        t = {str(a): float(r[f"t_{a}"]) for a in years}
        pts.append(dict(la=round(la, 5), lo=round(lo, 5), n=r["nombre"] or r["razon_social"],
                        r=r["razon_social"], c=r["comuna"], g=r["region"], m=r["material_principal"],
                        ng=int(r["n_generadores"]), u=r["ubicacion"], t=t, tt=round(sum(t.values()), 1)))
    html = (HTML.replace("@YEARS@", json.dumps([str(a) for a in years]))
                .replace("@DATA@", json.dumps(pts, ensure_ascii=False)))
    with open(path, "w", encoding="utf-8") as f:
        f.write(html)


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--data-dir", default="data/raw")
    ap.add_argument("--pattern", default="gi-sinader-*.xlsx")
    ap.add_argument("--out", default="outputs/mapas")
    a = ap.parse_args()
    os.makedirs(a.out, exist_ok=True)
    tab = build_table(load(a.data_dir, a.pattern))
    tab.to_csv(os.path.join(a.out, "irar_tabla.csv"), index=False, encoding="utf-8-sig")
    write_map(tab, os.path.join(a.out, "mapa_IRAR.html"))
    print(tab["ubicacion"].value_counts().to_string())
    print("Listo:", os.path.join(a.out, "mapa_IRAR.html"))


if __name__ == "__main__":
    main()
