#!/usr/bin/env python3
"""Geocodifica las instalaciones (IRAR, plantas, disposicion final) sin coordenadas propias.

Lee data/geo/instalaciones_sin_coordenadas.csv (lo escribe python/irar_map.py) y consulta
Nominatim, el buscador de OpenStreetMap. Los resultados se agregan a
data/geo/coordenadas_instalaciones.csv, que es la base interna de coordenadas del repositorio:
irar_map.py la usa con prioridad sobre cualquier otra ubicacion.

- Es incremental: no vuelve a consultar instalaciones ya presentes en el archivo
  (ni las que no se encontraron, salvo con --reintentar).
- Respeta la politica de uso de Nominatim: 1 consulta por segundo y un User-Agent propio.
- Valida cada resultado: debe caer en Chile y a menos de --max-km del centro de la comuna
  declarada; si no, se descarta (evita confundir instalaciones homonimas de otra ciudad).
- Las correcciones manuales se hacen editando el CSV y poniendo fuente = manual; esas filas
  nunca se sobrescriben.

Uso (desde la raiz del repositorio, con internet):
  python python/geocodificar.py --email tu_correo@ejemplo.cl
  python python/irar_map.py           # vuelve a dibujar el mapa con las nuevas coordenadas
"""
import argparse, csv, datetime, json, math, os, time, urllib.parse, urllib.request

PEND = os.path.join("data", "geo", "instalaciones_sin_coordenadas.csv")
GEO = os.path.join("data", "geo", "coordenadas_instalaciones.csv")
FIELDS = ["id_vu", "nombre", "razon_social", "comuna", "region", "lat", "lon",
          "fuente", "consulta", "direccion_encontrada", "fecha"]
URL = "https://nominatim.openstreetmap.org/search"


def km(a, b):
    la1, lo1, la2, lo2 = map(math.radians, (*a, *b))
    h = math.sin((la2 - la1) / 2) ** 2 + math.cos(la1) * math.cos(la2) * math.sin((lo2 - lo1) / 2) ** 2
    return 12742 * math.asin(math.sqrt(h))


class Nominatim:
    def __init__(self, email):
        self.ua = f"tesis-mgo-logistica-inversa/1.0 ({email})"
        self.email = email
        self.last = 0.0
        self.comunas = {}

    def search(self, q):
        wait = 1.1 - (time.time() - self.last)
        if wait > 0:
            time.sleep(wait)
        params = dict(q=q, format="jsonv2", countrycodes="cl", limit=3, email=self.email)
        req = urllib.request.Request(URL + "?" + urllib.parse.urlencode(params), headers={"User-Agent": self.ua})
        try:
            with urllib.request.urlopen(req, timeout=30) as r:
                return json.load(r)
        except Exception as e:  # red caida, limite de uso, etc.
            print("   error de consulta:", e)
            return []
        finally:
            self.last = time.time()

    def comuna(self, comuna, region):
        key = (comuna, region)
        if key not in self.comunas:
            res = self.search(f"{comuna}, {region}, Chile")
            self.comunas[key] = (float(res[0]["lat"]), float(res[0]["lon"])) if res else None
        return self.comunas[key]


def load_geo():
    if not os.path.exists(GEO):
        return {}
    with open(GEO, encoding="utf-8-sig", newline="") as f:
        return {r["id_vu"]: r for r in csv.DictReader(f)}


def save_geo(rows):
    os.makedirs(os.path.dirname(GEO), exist_ok=True)
    tmp = GEO + ".tmp"
    with open(tmp, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=FIELDS)
        w.writeheader()
        for k in sorted(rows):
            w.writerow({c: rows[k].get(c, "") for c in FIELDS})
    os.replace(tmp, GEO)


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--email", required=True, help="correo de contacto, exigido por la politica de Nominatim")
    ap.add_argument("--max-km", type=float, default=25, help="distancia maxima al centro de la comuna")
    ap.add_argument("--limite", type=int, default=0, help="maximo de instalaciones a consultar (0 = todas)")
    ap.add_argument("--reintentar", action="store_true", help="vuelve a consultar las no encontradas")
    a = ap.parse_args()
    if not os.path.exists(PEND):
        raise SystemExit(f"No existe {PEND}. Ejecuta antes: python python/irar_map.py")
    with open(PEND, encoding="utf-8-sig", newline="") as f:
        pend = list(csv.DictReader(f))
    geo = load_geo()
    todo = [p for p in pend if p["id_vu"] not in geo
            or (a.reintentar and geo[p["id_vu"]].get("fuente") == "no encontrada")]
    if a.limite:
        todo = todo[:a.limite]
    print(f"{len(pend)} instalaciones sin coordenadas propias; {len(todo)} por consultar.")
    nom = Nominatim(a.email)
    hoy = datetime.date.today().isoformat()
    ok = 0
    for n, p in enumerate(todo, 1):
        ref = nom.comuna(p["comuna"], p["region"])
        found = None
        consultas = []
        for nombre in dict.fromkeys(x for x in (p["nombre"], p["razon_social"]) if x):
            consultas.append(f"{nombre}, {p['comuna']}, Chile")
        for q in consultas:
            for r in nom.search(q):
                pt = (float(r["lat"]), float(r["lon"]))
                if ref is None or km(pt, ref) <= a.max_km:
                    found = (pt, q, r.get("display_name", ""))
                    break
            if found:
                break
        row = dict(id_vu=p["id_vu"], nombre=p["nombre"], razon_social=p["razon_social"],
                   comuna=p["comuna"], region=p["region"], fecha=hoy)
        if found:
            (lat, lon), q, disp = found
            row.update(lat=f"{lat:.6f}", lon=f"{lon:.6f}", fuente="nominatim", consulta=q, direccion_encontrada=disp)
            ok += 1
        else:
            row.update(lat="", lon="", fuente="no encontrada", consulta=" | ".join(consultas))
        if geo.get(p["id_vu"], {}).get("fuente") != "manual":
            geo[p["id_vu"]] = row
        print(f"[{n}/{len(todo)}] {'OK ' if found else '-- '} {p['nombre'] or p['razon_social']} ({p['comuna']})")
        if n % 20 == 0:
            save_geo(geo)  # guardado parcial: se puede interrumpir y retomar
    save_geo(geo)
    print(f"Encontradas {ok} de {len(todo)}. Base de coordenadas: {GEO}")


if __name__ == "__main__":
    main()
