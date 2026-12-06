#!/usr/bin/env python3
"""Mapa interactivo de la red generador -> IRAR a partir de las bases SINADER.

Lee todos los archivos gi-sinader-*.xlsx, une los anios y genera en --out:
  - mapa_IRAR.html            mapa Leaflet sobre OpenStreetMap (nodos generadores,
                              nodos IRAR y flujos; filtros por anio, material y toneladas)
  - irar_tabla.csv            una fila por IRAR, con toneladas por anio
  - flujos_generador_irar.csv una fila por (anio, generador, IRAR, material), en toneladas

Uso:
  python python/irar_map.py --data-dir data/raw --out outputs/mapas
La primera lectura de los .xlsx es lenta; se guarda un cache en .cache/ para
las siguientes (se rehace solo si cambian los archivos).
"""
import argparse, glob, json, os, pickle, random, unicodedata
import pandas as pd

COLS = ["año", "id_vu", "nombre_establecimiento", "razon_social", "rubro", "comuna", "region",
        "latitud", "longitud", "cantidad_toneladas", "tratamiento_n2_name",
        "tratamiento_n3_name", "trazabilidad__id_vu", "trazabilidad__nombre_establecimiento",
        "trazabilidad__razon_social", "trazabilidad__comuna", "trazabilidad__region", "es_outlier"]

MATS = ["Papel y cartón", "Metales", "Plásticos", "Madera", "Aceites y grasas",
        "Vidrio", "Neumáticos", "Otros"]
MAT_COLORS = ["#2b7bba", "#6b7280", "#d97706", "#8b5a2b", "#9333ea", "#0d9488", "#111827", "#9ca3af"]


def norm(s):
    s = unicodedata.normalize("NFKD", str(s)).encode("ascii", "ignore").decode()
    return s.upper().strip()


def material(n3):
    s = norm(n3).lower()
    for key, i in (("papel", 0), ("metal", 1), ("plastic", 2), ("madera", 3), ("aceite", 4),
                   ("vidrio", 5), ("neumatico", 6)):
        if key in s:
            return i
    return len(MATS) - 1


def read_file(path):
    """Lee un .xlsx y devuelve (coordenadas de generadores, filas destino IRAR)."""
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
    is_irar = df["tratamiento_n2_name"].fillna("").str.contains("I.R.A.R", regex=False)
    ok = is_irar & (df["es_outlier"].fillna("0") != "1") & (df["t"] > 0) & df["anio"].notna()
    irar = df.loc[ok, ["anio", "id_vu", "t", "tratamiento_n3_name", "trazabilidad__id_vu",
                       "trazabilidad__nombre_establecimiento", "trazabilidad__razon_social",
                       "trazabilidad__comuna", "trazabilidad__region"]].copy()
    return coords, irar


def load(data_dir, pattern, cache_dir):
    files = sorted(glob.glob(os.path.join(data_dir, pattern)))
    if not files:
        raise SystemExit(f"No hay archivos {pattern} en {data_dir}")
    stamp = [(os.path.basename(f), os.path.getsize(f)) for f in files]
    cache = os.path.join(cache_dir, "sinader_irar.pkl")
    if os.path.exists(cache):
        with open(cache, "rb") as f:
            saved = pickle.load(f)
        if saved["stamp"] == stamp:
            print("Usando cache", cache)
            return saved["coords"], saved["irar"]
    parts = [read_file(f) for f in files]
    coords = pd.concat([p[0] for p in parts], ignore_index=True)
    irar = pd.concat([p[1] for p in parts], ignore_index=True)
    os.makedirs(cache_dir, exist_ok=True)
    with open(cache, "wb") as f:
        pickle.dump({"stamp": stamp, "coords": coords, "irar": irar}, f)
    return coords, irar


def build(coords, irar):
    # posicion de cada generador / IRAR que tambien declara (exacta)
    pos = coords.groupby("id_vu")[["lat", "lon"]].median()
    meta = coords.drop_duplicates("id_vu").set_index("id_vu")
    # centroide de comuna segun los generadores de esa comuna
    coords = coords.assign(ck=coords["comuna"].map(norm) + "|" + coords["region"].map(norm))
    cent = coords.groupby("ck")[["lat", "lon"]].median()

    irar = irar.assign(
        ck=irar["trazabilidad__comuna"].map(norm) + "|" + irar["trazabilidad__region"].map(norm),
        mat=irar["tratamiento_n3_name"].map(material),
        anio=irar["anio"].astype(int))

    # --- tabla de IRAR (nodos destino)
    ir_rows, ir_idx = [], {}
    for k, x in irar.groupby("trazabilidad__id_vu"):
        r = x.iloc[0]
        if k in pos.index:
            lat, lon = pos.loc[k]; ub = "exacta"
        elif r["ck"] in cent.index:
            lat, lon = cent.loc[r["ck"]]; ub = "centroide comuna"
        else:
            lat = lon = None; ub = "sin ubicacion"
        por_anio = x.groupby("anio")["t"].sum().round(1)
        mat_p = x.groupby("mat")["t"].sum().idxmax()
        ir_rows.append(dict(id_vu=k, nombre=r["trazabilidad__nombre_establecimiento"],
                            razon_social=r["trazabilidad__razon_social"], comuna=r["trazabilidad__comuna"],
                            region=r["trazabilidad__region"], lat=lat, lon=lon, ubicacion=ub,
                            material_principal=MATS[mat_p], n_generadores=x["id_vu"].nunique(),
                            **{f"t_{a}": v for a, v in por_anio.items()}))
    tab = pd.DataFrame(ir_rows)
    tcols = sorted(c for c in tab.columns if c.startswith("t_"))
    tab = tab[[c for c in tab.columns if not c.startswith("t_")] + tcols]
    tab[tcols] = tab[tcols].fillna(0)
    tab_ok = tab.dropna(subset=["lat"]).reset_index(drop=True)
    ir_idx = {k: i for i, k in enumerate(tab_ok["id_vu"])}

    # --- flujos generador -> IRAR por anio y material
    fl = (irar.groupby(["anio", "id_vu", "trazabilidad__id_vu", "mat"], as_index=False)["t"].sum())
    fl = fl[fl["trazabilidad__id_vu"].isin(ir_idx) & fl["id_vu"].isin(pos.index)].copy()
    fl["t"] = fl["t"].round(2)
    perdidos = irar["id_vu"].nunique() - fl["id_vu"].nunique()
    gens = sorted(fl["id_vu"].unique())
    g_idx = {k: i for i, k in enumerate(gens)}
    return tab, tab_ok, ir_idx, fl, gens, g_idx, pos, meta, perdidos


HTML = r"""<!DOCTYPE html><html lang="es"><head><meta charset="utf-8"><title>Red generador - IRAR (SINADER)</title>
<meta name="viewport" content="width=device-width,initial-scale=1">
<link rel="stylesheet" href="https://cdnjs.cloudflare.com/ajax/libs/leaflet/1.9.4/leaflet.min.css">
<style>
html,body,#map{height:100%;margin:0}body{font-family:system-ui,sans-serif}
#panel{position:absolute;z-index:1000;top:10px;right:10px;width:250px;max-height:calc(100% - 20px);overflow:auto;background:#fff;padding:10px 12px;border-radius:6px;box-shadow:0 1px 5px rgba(0,0,0,.35);font-size:12px;line-height:1.5}
#panel h4{margin:8px 0 3px;font-size:12px}
#panel label{display:block;cursor:pointer}
.sw{display:inline-block;width:11px;height:11px;border-radius:50%;margin-right:5px;vertical-align:middle;box-sizing:border-box}
.sq{display:inline-block;width:9px;height:9px;margin-right:6px;vertical-align:middle;background:#1d4ed8}
.ln{display:inline-block;width:18px;height:0;border-top:2px solid #2b7bba;margin-right:5px;vertical-align:middle}
select{width:100%}
#sizes{display:flex;align-items:flex-end;gap:10px;margin:4px 0}
#sizes div{text-align:center;font-size:11px;color:#555}
#sizes i{display:block;margin:0 auto 2px;border:2px solid #15803d;background:rgba(21,128,61,.35);border-radius:50%}
.small{color:#666;font-size:11px}
</style></head><body>
<div id="map"></div>
<div id="panel">
<b>Red generador &rarr; IRAR (SINADER)</b>
<h4>Año</h4><select id="yr"></select>
<h4>Material (pretratamiento en la IRAR)</h4><div id="mats"></div>
<h4>Capas</h4>
<label><input type="checkbox" id="lg" checked><span class="sq"></span>Generadores</label>
<label><input type="checkbox" id="li" checked><span class="sw" style="background:#15803d"></span>IRAR (exacta)
 &nbsp;<span class="sw" style="border:2px solid #d9822b;background:#fff"></span>(aprox.)</label>
<label><input type="checkbox" id="lr" checked><span class="ln"></span>Flujos (líneas rectas)</label>
<h4>Flujo mínimo por línea</h4>
<select id="mt"><option value="0">Todos</option><option value="1">&ge; 1 t</option><option value="10" selected>&ge; 10 t</option>
<option value="50">&ge; 50 t</option><option value="100">&ge; 100 t</option><option value="500">&ge; 500 t</option></select>
<h4>Tamaño de las IRAR</h4>
<div class="small">Toneladas recibidas por la IRAR con los filtros actuales.</div>
<div id="sizes"></div>
<div id="cnt" class="small"></div>
<div class="small" style="margin-top:6px">Clic en una IRAR: muestra solo sus flujos. Clic en el mapa: vuelve a todos. Las líneas unen generador e IRAR en línea recta; no son rutas viales.</div>
</div>
<script src="https://cdnjs.cloudflare.com/ajax/libs/leaflet/1.9.4/leaflet.min.js"></script>
<script>
var YEARS=@YEARS@, MATS=@MATS@, COL=@COLORS@;
var IR=@IR@, GE=@GE@, FL=@FL@;   // IR:[lat,lon,nombre,razon,comuna,region,exacta]  GE:[lat,lon,nombre,comuna,region,rubro]  FL:[anio,gen,irar,mat,t]
var map=L.map('map',{preferCanvas:true}).setView([-33.45,-70.66],5);
L.tileLayer('https://tile.openstreetmap.org/{z}/{x}/{y}.png',{maxZoom:18,attribution:'&copy; OpenStreetMap contributors'}).addTo(map);
var cv=L.canvas({padding:.5});
var gR=L.layerGroup().addTo(map), gG=L.layerGroup().addTo(map), gI=L.layerGroup().addTo(map);
var sel=null, irMk=[], irT=[], maxT=1, nG=0, nI=0, nR=0;
function esc(s){return String(s==null?'':s).replace(/[&<>"]/g,function(c){return {'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]})}
function fmt(x){return Math.round(x).toLocaleString('es-CL')}
// controles
var ySel=document.getElementById('yr');
['Todos'].concat(YEARS).forEach(function(y){var o=document.createElement('option');o.text=y;ySel.add(o)});
ySel.value=YEARS[YEARS.length-1];
var mDiv=document.getElementById('mats');
MATS.forEach(function(m,i){var l=document.createElement('label');
 l.innerHTML='<input type="checkbox" data-m="'+i+'" '+(i<3?'checked':'')+'><span class="sw" style="background:'+COL[i]+'"></span>'+m;mDiv.appendChild(l)});
function matsOn(){var s={};mDiv.querySelectorAll('input').forEach(function(c){if(c.checked)s[c.dataset.m]=1});return s}
function zf(){return Math.min(1.2,Math.max(.55,.55+.1*(map.getZoom()-4)))}
function rad(t){return (3+11*Math.sqrt(t/maxT))*zf()}
function recompute(){
 var yv=ySel.value,ms=matsOn(),yi=(yv=='Todos')?-1:YEARS.indexOf(yv);
 irT=IR.map(function(){return 0});var gT={},pair={},ng={};
 FL.forEach(function(f){
  if(yi>=0&&f[0]!=yi)return; if(!ms[f[3]])return;
  irT[f[2]]+=f[4]; gT[f[1]]=(gT[f[1]]||0)+f[4];
  var k=f[1]*100000+f[2],p=pair[k]; if(!p){p=pair[k]={g:f[1],i:f[2],t:0,m:f[3],bt:0};}
  p.t+=f[4]; if(f[4]>p.bt){p.bt=f[4];p.m=f[3]}
 });
 maxT=Math.max.apply(null,irT.concat([1]));
 return {pair:pair,gT:gT};
}
var S=null;
function drawNodes(){
 gG.clearLayers();gI.clearLayers();irMk=[];
 var showG=document.getElementById('lg').checked, showI=document.getElementById('li').checked;
 nI=0;nG=0;
 if(showG)Object.keys(S.gT).forEach(function(g){var p=GE[g];nG++;
  L.circleMarker([p[0],p[1]],{renderer:cv,radius:2.6,stroke:false,fillColor:'#1d4ed8',fillOpacity:.75})
   .bindPopup('<b>'+esc(p[2])+'</b><br>Generador<br>'+esc(p[3])+', '+esc(p[4])+'<br>'+esc(p[5])+'<br>Envía a IRAR: '+fmt(S.gT[g])+' t').addTo(gG)});
 if(showI)IR.forEach(function(p,i){if(irT[i]<=0)return;nI++;var ex=p[6]==1;
  var m=L.circleMarker([p[0],p[1]],{renderer:cv,radius:rad(irT[i]),color:ex?'#15803d':'#d9822b',weight:2,fillColor:ex?'#15803d':'#fff',fillOpacity:ex?.4:.15});
  m.bindPopup('<b>'+esc(p[2]||p[3])+'</b><br>IRAR<br>'+esc(p[4])+', '+esc(p[5])+'<br>Recibe: '+fmt(irT[i])+' t<br><i>Ubicación '+(ex?'exacta':'aproximada (centro de comuna)')+'</i>');
  m.on('click',function(e){L.DomEvent.stopPropagation(e);sel=i;drawRoutes();});
  m.addTo(gI);irMk.push([m,i]);});
 legend();
}
function legend(){
 document.getElementById('sizes').innerHTML=[maxT,maxT/4,maxT/16].map(function(t){var r=rad(t);
  return '<div><i style="width:'+2*r+'px;height:'+2*r+'px"></i>'+fmt(t)+' t</div>'}).join('');
 document.getElementById('cnt').textContent=nG+' generadores · '+nI+' IRAR · '+nR+' flujos'+(sel!==null?' (IRAR seleccionada)':'');
}
function drawRoutes(){
 gR.clearLayers();nR=0; if(!document.getElementById('lr').checked){legend();return}
 var mt=+document.getElementById('mt').value, mx=1,list=[];
 Object.keys(S.pair).forEach(function(k){var p=S.pair[k]; if(sel!==null){if(p.i!==sel)return}else if(p.t<mt)return; list.push(p); if(p.t>mx)mx=p.t});
 list.forEach(function(p){var a=GE[p.g],b=IR[p.i];
  L.polyline([[a[0],a[1]],[b[0],b[1]]],{renderer:cv,color:COL[p.m],weight:.6+2.6*Math.sqrt(p.t/mx),opacity:sel!==null?.8:.35,interactive:true})
   .bindPopup('<b>'+esc(a[2])+'</b> &rarr; <b>'+esc(b[2]||b[3])+'</b><br>'+fmt(p.t)+' t').addTo(gR)});
 nR=list.length;legend();
}
function refresh(){S=recompute();drawNodes();drawRoutes()}
['yr','mt'].forEach(function(id){document.getElementById(id).onchange=function(){sel=null;refresh()}});
['lg','li','lr'].forEach(function(id){document.getElementById(id).onchange=function(){sel=null;refresh()}});
mDiv.onchange=function(){sel=null;refresh()};
map.on('click',function(){if(sel!==null){sel=null;drawRoutes()}});
map.on('zoomend',function(){irMk.forEach(function(a){a[0].setRadius(rad(irT[a[1]]))});legend()});
refresh();
(function(){var pts=IR.map(function(p){return [p[0],p[1]]});if(pts.length)map.fitBounds(pts,{padding:[20,20]})})();
</script></body></html>"""


def write_map(path, tab_ok, ir_idx, fl, gens, g_idx, pos, meta):
    random.seed(1)  # desplazamiento minimo y reproducible para los puntos aproximados
    years = sorted(int(a) for a in fl["anio"].unique())
    y_idx = {a: i for i, a in enumerate(years)}
    ir = []
    for _, r in tab_ok.iterrows():
        la, lo, ex = r["lat"], r["lon"], int(r["ubicacion"] == "exacta")
        if not ex:
            la += random.uniform(-.012, .012); lo += random.uniform(-.012, .012)
        ir.append([round(la, 5), round(lo, 5), r["nombre"] or "", r["razon_social"] or "",
                   r["comuna"] or "", r["region"] or "", ex])
    ge = []
    for k in gens:
        m = meta.loc[k]
        ge.append([round(pos.loc[k, "lat"], 5), round(pos.loc[k, "lon"], 5),
                   (m["nombre_establecimiento"] if isinstance(m["nombre_establecimiento"], str) else m["razon_social"]) or "",
                   m["comuna"] or "", m["region"] or "", m["rubro"] or ""])
    f = [[y_idx[int(a)], g_idx[g], ir_idx[i], int(m), float(t)]
         for a, g, i, m, t in fl[["anio", "id_vu", "trazabilidad__id_vu", "mat", "t"]].itertuples(index=False)]
    html = (HTML.replace("@YEARS@", json.dumps([str(a) for a in years]))
                .replace("@MATS@", json.dumps(MATS, ensure_ascii=False))
                .replace("@COLORS@", json.dumps(MAT_COLORS))
                .replace("@IR@", json.dumps(ir, ensure_ascii=False, separators=(",", ":")))
                .replace("@GE@", json.dumps(ge, ensure_ascii=False, separators=(",", ":")))
                .replace("@FL@", json.dumps(f, separators=(",", ":"))))
    with open(path, "w", encoding="utf-8") as fh:
        fh.write(html)


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--data-dir", default="data/raw")
    ap.add_argument("--pattern", default="gi-sinader-*.xlsx")
    ap.add_argument("--out", default="outputs/mapas")
    ap.add_argument("--cache-dir", default=".cache")
    a = ap.parse_args()
    os.makedirs(a.out, exist_ok=True)
    coords, irar = load(a.data_dir, a.pattern, a.cache_dir)
    tab, tab_ok, ir_idx, fl, gens, g_idx, pos, meta, perdidos = build(coords, irar)
    tab.to_csv(os.path.join(a.out, "irar_tabla.csv"), index=False, encoding="utf-8-sig")
    out = fl.rename(columns={"id_vu": "id_generador", "trazabilidad__id_vu": "id_irar", "t": "toneladas"})
    out["material"] = out["mat"].map(lambda i: MATS[int(i)])
    out[["anio", "id_generador", "id_irar", "material", "toneladas"]].to_csv(
        os.path.join(a.out, "flujos_generador_irar.csv"), index=False, encoding="utf-8-sig")
    write_map(os.path.join(a.out, "mapa_IRAR.html"), tab_ok, ir_idx, fl, gens, g_idx, pos, meta)
    print(tab["ubicacion"].value_counts().to_string())
    print(f"{len(gens)} generadores, {len(fl)} flujos; generadores sin coordenadas: {perdidos}")
    print("Listo:", os.path.join(a.out, "mapa_IRAR.html"))


if __name__ == "__main__":
    main()
