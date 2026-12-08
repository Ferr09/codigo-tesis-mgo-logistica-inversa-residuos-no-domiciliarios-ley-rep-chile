# codigo-tesis-mgo-logistica-inversa-residuos-no-domiciliarios-ley-rep-chile
Código de tesis (MGO, U. de Chile) sobre diseño y operación bajo incertidumbre de redes de logística inversa para residuos industriales no domiciliarios bajo la Ley REP en Chile. Contiene procesamiento y análisis de datos abiertos RETC/SINADER, algoritmos de optimización en dos etapas y simulaciones interactivas de resultados.

## Estructura
```
.
├── data/raw/                 bases anuales SINADER (gi-sinader-AAAA-ckan.xlsx), 2014-2025
├── data/geo/                 base interna de coordenadas de instalaciones
├── R/                        análisis exploratorio (figuras y tablas del anteproyecto)
│   └── analisis_sinader_rep_v5.R
├── python/                   mapas y, más adelante, simulación y optimización
│   ├── irar_map.py
│   ├── registro_instalaciones.py
│   └── geocodificar.py
├── figuras/anteproyecto/     figuras generadas por el script en R
├── tablas/anteproyecto/      tablas generadas por el script en R
├── outputs/mapas/            mapa interactivo de IRAR y su tabla
└── requirements.txt          dependencias de Python
```
Todos los comandos se ejecutan desde la raíz del repositorio.

## Análisis exploratorio (R)
```
Rscript R/analisis_sinader_rep_v5.R
```
Lee `data/raw/` y escribe en `figuras/anteproyecto/` y `tablas/anteproyecto/`.

## Mapa de la red generador → IRAR → planta (Python)
```
pip install -r requirements.txt
python python/irar_map.py --data-dir data/raw --out outputs/mapas
```
La primera ejecución lee todos los .xlsx (unos 7 minutos) y guarda un cache en `.cache/` (no versionado); las siguientes tardan segundos. El cache se rehace solo si cambian los archivos.

Salidas en `outputs/mapas/`:
- `mapa_IRAR.html`: mapa sobre OpenStreetMap (requiere internet para el fondo) con generadores, IRAR, plantas de valorización y sitios de disposición final, y los dos tramos de flujo, con agrupación de nodos cercanos y una pestaña de consulta de datos. Filtros por año, material y flujo mínimo; clic en una IRAR muestra lo que entra y sale de ella. El panel incluye un resumen del año.
- `irar_tabla.csv`: una fila por IRAR, con toneladas recibidas por año, si declara salidas y su ubicación.
- `flujos_generador_irar.csv`: tramo 1, por año, generador, IRAR y material.
- `flujos_irar_destino.csv`: tramo 2, por año, IRAR, destino, tipo de destino y material.
- `resumen_tramo2.csv`: por año, toneladas recibidas por las IRAR, porcentaje con destino declarado y reparto de las salidas entre planta y disposición final.

Publicación web: el workflow `.github/workflows/pages.yml` sube `outputs/mapas/mapa_IRAR.html` a GitHub Pages cada vez que ese archivo cambia en `main`. Se activa una sola vez en Settings > Pages > Source: "GitHub Actions". Ojo: un sitio de GitHub Pages es público en internet aunque el repositorio sea privado (el acceso restringido solo existe en GitHub Enterprise Cloud).

Lectura del mapa:
- **Tamaño de un nodo**: toneladas que recibe con los filtros activos (escala raíz cuadrada, relativa al mayor nodo mostrado). Se reduce al alejar el zoom.
- **Tramo 1** (línea continua, color del material) y **tramo 2** (línea punteada, color del destino). Grosor según toneladas. Las líneas son rectas, no rutas viales.
- **Material**: pretratamiento declarado en la IRAR o, si no lo indica, el código LER. "Rechazo de clasificación" = LER 19 12 (residuos del tratamiento mecánico).
- **Grupos (clusters)**: los nodos cercanos del mismo tipo se agrupan en un círculo con el número de instalaciones (se puede desactivar en el panel). Clic en un grupo acerca el mapa; si todas comparten la misma ubicación, muestra la lista. Cuando un grupo tapa a otro de distinto tipo, se desplaza unos píxeles; las líneas siempre llegan a la ubicación real.

Interfaz: paneles flotantes con tema claro u oscuro para toda la página (botón arriba a la derecha; se recuerda en el navegador y por defecto sigue la preferencia del sistema). Arriba, chips de material; a la izquierda, el resumen del año (minimizable); a la derecha, el panel de capas; abajo, la línea de tiempo con los años y el botón ▶ para recorrerlos. El panel lateral se oculta con la × y se vuelve a abrir con «Red y filtros». En celular el panel parte oculto y aparece como hoja inferior; en la pestaña Datos los filtros se despliegan con «Filtros» y la tabla se desliza hacia los lados.

Pestaña **Datos** (botón arriba a la izquierda): consulta la misma base sin alterar el mapa.
- **Instalaciones**: filtra por año, región, comuna, tipo (generador, IRAR, planta, disposición final, otro), material y texto (nombre, razón social o ID VU). Muestra el total de instalaciones y las toneladas recibidas y enviadas. *Recibido* = lo que llega a la instalación; *Enviado* = lo que un generador entrega a IRAR o lo que una IRAR declara como salida.
- **Flujos**: lista cada flujo (año, origen, destino, material, toneladas) por tramo; región y comuna se aplican al origen, al destino o a cualquiera.
- Clic en el encabezado de una columna para ordenar; *Ver en mapa* centra el mapa en la instalación; *Descargar CSV* exporta todas las filas filtradas (separador `;`, decimales con coma, listo para Excel en español). Las regiones con nombres distintos entre años en SINADER (p. ej. "La Araucanía" / "Araucanía") se unifican.

Criterios y limitaciones:
- IRAR = destino con `tratamiento_n2_name` que contiene "I.R.A.R"; se excluyen filas con `es_outlier = 1` y toneladas no positivas.
- El tramo 2 solo existe para las IRAR que también declaran en SINADER (cerca de la mitad de lo recibido). Como algunas son industrias que declaran además su propia producción, el tramo 2 cuenta solo materiales reciclables identificables y rechazo de clasificación, y excluye la categoría "Otros" (queda registrada en `resumen_tramo2.csv`, columna `excluido_otros_t`).

## Coordenadas de las instalaciones
La base de generadores trae coordenadas solo para quien declara, no para los destinos (IRAR, plantas, rellenos). Para ubicarlos se construye un registro único de instalaciones cruzando por ID Ventanilla Única (`id_vu`) las bases del RETC:

| Carpeta en `data/geo/` | Contenido | Años |
|---|---|---|
| `establecimientos_registrados_ventanilla_unica/` | registro oficial de establecimientos (coordenadas y calle) | vigente |
| `irar_residuos_no_peligrosos/` | declaraciones de IRAR | 2020-2024 |
| `destinatarios_finales_residuos_no_peligrosos/` | declaraciones de destinatarios finales | 2014-2024 |
| `gestores_destinatarios_residuos_no_peligrosos/` | declaraciones de gestores destinatarios | 2025 |

Estas carpetas (~220 MB) se versionan en el repositorio para que el registro sea reproducible con los mismos datos usados en la tesis. Fuente: portal de datos abiertos del RETC (datosretc.mma.gob.cl), descargadas en diciembre de 2026.

```
python python/registro_instalaciones.py     # crea data/geo/registro_instalaciones.csv (~10 min la primera vez)
python python/irar_map.py                   # usa el registro para ubicar los nodos
```

`registro_instalaciones.csv` (versionado) tiene una fila por `id_vu` con nombre, razón social, RUT, calle, comuna, región, coordenadas, fuente de la coordenada, roles (generador, IRAR, destinatario, gestor), años declarados y alertas de calidad (coordenadas discrepantes entre fuentes, comuna distinta, ausencia en el registro oficial). Es también la tabla de nodos para el modelo de optimización.

Prioridad de la coordenada de cada instalación en el mapa:
1. **manual**: filas con `fuente = manual` en `data/geo/coordenadas_instalaciones.csv`.
2. **registro RETC**: registro oficial de Ventanilla Única; si no está, la coordenada que la instalación declara como IRAR, gestor o destinatario; si no, la que declara como generador.
3. **geocodificada**: `python/geocodificar.py` (Nominatim) para las pocas que quedan (`data/geo/instalaciones_sin_coordenadas.csv`).
4. **centroide comuna**: aproximada.

`geocodificar.py` acepta un resultado solo si cae a menos de 25 km del centro de la comuna declarada, es incremental y puede interrumpirse y retomarse. Para corregir a mano una instalación, edita su fila en `coordenadas_instalaciones.csv` y pon `fuente = manual`.

Datos: Ministerio del Medio Ambiente, SINADER-RETC. Mapa base © colaboradores de OpenStreetMap.
