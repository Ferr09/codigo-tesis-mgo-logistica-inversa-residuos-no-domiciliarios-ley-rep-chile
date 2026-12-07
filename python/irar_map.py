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
    gens = sorted(k for k in set(t1["id_vu"]) if loc.punto(k) is not None)
    return dict(loc=loc, meta=meta, t1=t1, t2=t2, nodes=nodes, idx=idx, tab=tab, res=res, gens=gens,
                sin_coord_gen=t1["id_vu"].nunique() - len(gens))


HTML = r"""<!DOCTYPE html><html lang="es"><head><meta charset="utf-8"><title>Red de logística inversa (SINADER)</title>
<meta name="viewport" content="width=device-width,initial-scale=1">
<link rel="stylesheet" href="https://cdnjs.cloudflare.com/ajax/libs/leaflet/1.9.4/leaflet.min.css">
<style>
html,body,#map{height:100%;margin:0}body{font-family:system-ui,sans-serif}
#panel{position:absolute;z-index:1000;top:10px;right:10px;width:262px;max-height:calc(100% - 20px);overflow:auto;background:#fff;padding:10px 12px;border-radius:6px;box-shadow:0 1px 5px rgba(0,0,0,.35);font-size:12px;line-height:1.5}
#panel h4{margin:9px 0 3px;font-size:12px}
#panel label{display:block;cursor:pointer}
.sw{display:inline-block;width:11px;height:11px;border-radius:50%;margin-right:5px;vertical-align:middle;box-sizing:border-box}
.ln{display:inline-block;width:18px;height:0;border-top:2px solid #2b7bba;margin-right:5px;vertical-align:middle}
.ld{display:inline-block;width:18px;height:0;border-top:2px dashed #374151;margin-right:5px;vertical-align:middle}
select{width:100%}
#sizes{display:flex;align-items:flex-end;gap:10px;margin:4px 0}
#sizes div{text-align:center;font-size:11px;color:#555}
#sizes i{display:block;margin:0 auto 2px;border:2px solid #15803d;background:rgba(21,128,61,.35);border-radius:50%}
.small{color:#666;font-size:11px}
.bar{display:flex;height:10px;border-radius:3px;overflow:hidden;margin:3px 0}
table.r{border-collapse:collapse;width:100%;font-size:11px}table.r td{padding:1px 0}table.r td:last-child{text-align:right}
</style></head><body>
<div id="map"></div>
<div id="panel">
<b>Red de logística inversa (SINADER)</b>
<h4>Año</h4><select id="yr"></select>
<h4>Material</h4><div id="mats"></div>
<h4>Nodos</h4>
<label><input type="checkbox" id="lg" checked><span class="sw" style="background:#1d4ed8;width:7px;height:7px"></span>Generadores</label>
<label><input type="checkbox" id="li" checked><span class="sw" style="background:#15803d"></span>IRAR <span class="small">(hueca: ubicación aproximada)</span></label>
<label><input type="checkbox" id="lp" checked><span class="sw" style="background:#7c3aed"></span>Plantas de valorización</label>
<label><input type="checkbox" id="ld" checked><span class="sw" style="background:#b91c1c"></span>Disposición final</label>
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
<div class="small" style="margin-top:6px">Clic en una IRAR: muestra solo lo que entra y sale de ella. Clic en el mapa: vuelve a todo.</div>
</div>
<script src="https://cdnjs.cloudflare.com/ajax/libs/leaflet/1.9.4/leaflet.min.js"></script>
<script>
var YEARS=@YEARS@, MATS=@MATS@, COL=@COLORS@;
// N:[lat,lon,nombre,razon,comuna,region,tipo(0 IRAR,1 planta,2 disposicion,3 otro),ubicacion(0 aprox,1 exacta/geo),declara_salida]
// GE:[lat,lon,nombre,comuna,region,rubro]   F1:[anio,gen,nodo,mat,t]   F2:[anio,nodoIRAR,nodoDestino,mat,t]
var N=@N@, GE=@GE@, F1=@F1@, F2=@F2@;
var NCOL=['#15803d','#7c3aed','#b91c1c','#6b7280'], NNAME=['IRAR','Planta de valorización','Disposición final','Otro destino'];
var map=L.map('map',{preferCanvas:true}).setView([-33.45,-70.66],5);
L.tileLayer('https://tile.openstreetmap.org/{z}/{x}/{y}.png',{maxZoom:18,attribution:'&copy; OpenStreetMap contributors'}).addTo(map);
var cv=L.canvas({padding:.5});
var gR=L.layerGroup().addTo(map), gG=L.layerGroup().addTo(map), gN=L.layerGroup().addTo(map);
var sel=null, mk=[], inT=[], outT=[], maxT=1, nG=0, nN=0, nR=0, S=null;
function esc(s){return String(s==null?'':s).replace(/[&<>"]/g,function(c){return {'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]})}
function fmt(x){return Math.round(x).toLocaleString('es-CL')}
function on(id){return document.getElementById(id).checked}
var ySel=document.getElementById('yr');
['Todos'].concat(YEARS).forEach(function(y){var o=document.createElement('option');o.text=y;ySel.add(o)});
ySel.value=YEARS[YEARS.length-1];
var mDiv=document.getElementById('mats');
MATS.forEach(function(m,i){var l=document.createElement('label');
 l.innerHTML='<input type="checkbox" data-m="'+i+'" '+(i<3||i==7?'checked':'')+'><span class="sw" style="background:'+COL[i]+'"></span>'+m;mDiv.appendChild(l)});
function matsOn(){var s={};mDiv.querySelectorAll('input').forEach(function(c){if(c.checked)s[c.dataset.m]=1});return s}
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
function drawNodes(){
 gG.clearLayers();gN.clearLayers();mk=[];nG=0;nN=0;
 if(on('lg'))Object.keys(S.gT).forEach(function(g){var p=GE[g];nG++;
  L.circleMarker([p[0],p[1]],{renderer:cv,radius:2.6,stroke:false,fillColor:'#1d4ed8',fillOpacity:.75})
   .bindPopup('<b>'+esc(p[2])+'</b><br>Generador<br>'+esc(p[3])+', '+esc(p[4])+'<br>'+esc(p[5])+'<br>Envía a IRAR: '+fmt(S.gT[g])+' t').addTo(gG)});
 N.forEach(function(p,i){if(inT[i]<=0&&outT[i]<=0)return;if(!nodeOn(p[6]))return;nN++;
  var c=NCOL[p[6]],ex=p[7]==1;
  var m=L.circleMarker([p[0],p[1]],{renderer:cv,radius:rad(inT[i]),color:c,weight:2,fillColor:ex?c:'#fff',fillOpacity:ex?.4:.15});
  var txt='<b>'+esc(p[2]||p[3])+'</b><br>'+NNAME[p[6]]+'<br>'+esc(p[4])+', '+esc(p[5])+'<br>Recibe: '+fmt(inT[i])+' t';
  if(p[6]==0)txt+='<br>Envía (declarado): '+(p[8]?fmt(outT[i])+' t':'<i>no declara salidas</i>');
  txt+='<br><i>Ubicación '+(ex?'registrada (RETC, geocodificada o manual)':'aproximada (centro de comuna)')+'</i>';
  m.bindPopup(txt);
  if(p[6]==0)m.on('click',function(e){L.DomEvent.stopPropagation(e);sel=i;drawRoutes()});
  m.addTo(gN);mk.push([m,i]);});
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
 document.getElementById('cnt').textContent=nG+' generadores · '+nN+' instalaciones · '+nR+' flujos'+(sel!==null?' (IRAR seleccionada)':'');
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
['yr','mt','lg','li','lp','ld','lr1','lr2'].forEach(function(id){document.getElementById(id).onchange=function(){sel=null;refresh()}});
mDiv.onchange=function(){sel=null;refresh()};
map.on('click',function(){if(sel!==null){sel=null;drawRoutes()}});
map.on('zoomend',function(){mk.forEach(function(a){a[0].setRadius(rad(inT[a[1]]))});legend()});
refresh();
(function(){var pts=N.filter(function(p){return p[6]==0}).map(function(p){return [p[0],p[1]]});if(pts.length)map.fitBounds(pts,{padding:[20,20]})})();
</script></body></html>"""


def write_map(path, R):
    random.seed(1)  # desplazamiento minimo y reproducible para los puntos aproximados
    nodes = R["nodes"]
    ok = nodes.dropna(subset=["lat"]).reset_index(drop=True)
    nidx = {k: i for i, k in enumerate(ok["id_vu"])}
    decl = set(R["t2"]["id_vu"])
    N = []
    for _, r in ok.iterrows():
        la, lo = r["lat"], r["lon"]
        exact = int(r["ubicacion"] != "centroide comuna")
        if not exact:
            la += random.uniform(-.012, .012); lo += random.uniform(-.012, .012)
        N.append([round(la, 5), round(lo, 5), r["nombre"] or "", r["razon_social"] or "", r["comuna"] or "",
                  r["region"] or "", int(r["tipo"]), exact, int(r["id_vu"] in decl)])
    pos, meta = R["loc"].pos, R["meta"]
    gens = R["gens"]
    gidx = {k: i for i, k in enumerate(gens)}
    GE = []
    for k in gens:
        m = meta.loc[k]
        nombre = m["nombre_establecimiento"] if isinstance(m["nombre_establecimiento"], str) else m["razon_social"]
        la, lo = R["loc"].punto(k)
        GE.append([round(la, 5), round(lo, 5), nombre or "",
                   m["comuna"] or "", m["region"] or "", m["rubro"] if isinstance(m["rubro"], str) else ""])
    years = sorted(set(R["t1"]["anio"]) | set(R["t2"]["anio"]))
    yidx = {a: i for i, a in enumerate(years)}
    F1 = [[yidx[a], gidx[g], nidx[d], int(m), round(float(t), 2)]
          for a, g, d, m, t in R["t1"][["anio", "id_vu", "trazabilidad__id_vu", "mat", "t"]].itertuples(index=False)
          if g in gidx and d in nidx]
    F2 = [[yidx[a], nidx[o], nidx[d], int(m), round(float(t), 2)]
          for a, o, d, m, t in R["t2"][["anio", "id_vu", "trazabilidad__id_vu", "mat", "t"]].itertuples(index=False)
          if o in nidx and d in nidx and o != d]
    js = lambda x: json.dumps(x, ensure_ascii=False, separators=(",", ":"))
    html = (HTML.replace("@YEARS@", js([str(a) for a in years])).replace("@MATS@", js(MATS))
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
