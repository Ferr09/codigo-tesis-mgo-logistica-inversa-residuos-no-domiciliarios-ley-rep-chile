# codigo-tesis-mgo-logistica-inversa-residuos-no-domiciliarios-ley-rep-chile
Código de tesis (MGO, U. de Chile) sobre diseño y operación bajo incertidumbre de redes de logística inversa para residuos industriales no domiciliarios bajo la Ley REP en Chile. Contiene procesamiento y análisis de datos abiertos RETC/SINADER, algoritmos de optimización en dos etapas y simulaciones interactivas de resultados.

## Estructura
```
.
├── data/raw/                 bases anuales SINADER (gi-sinader-AAAA-ckan.xlsx), 2014-2025
├── R/                        análisis exploratorio (figuras y tablas del anteproyecto)
│   └── analisis_sinader_rep_v5.R
├── python/                   mapas y, más adelante, simulación y optimización
│   └── irar_map.py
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

## Mapa de la red generador → IRAR (Python)
```
pip install -r requirements.txt
python python/irar_map.py --data-dir data/raw --out outputs/mapas
```
La primera ejecución lee todos los .xlsx (unos 5 minutos) y guarda un cache en `.cache/` (no versionado); las siguientes tardan segundos. El cache se rehace solo si cambian los archivos.

Salidas en `outputs/mapas/`:
- `mapa_IRAR.html`: mapa sobre OpenStreetMap (requiere internet para el fondo) con nodos generadores, nodos IRAR y flujos entre ambos. Filtros por año, material y flujo mínimo; clic en una IRAR muestra solo sus flujos.
- `irar_tabla.csv`: una fila por IRAR, con toneladas por año y tipo de ubicación.
- `flujos_generador_irar.csv`: una fila por año, generador, IRAR y material, en toneladas (insumo para calibrar el modelo).

Lectura del mapa:
- **Tamaño de una IRAR**: toneladas que recibe con los filtros activos (escala raíz cuadrada, relativa a la mayor IRAR mostrada). Se reduce al alejar el zoom para no tapar la vista.
- **Grosor de un flujo**: toneladas entre ese generador y esa IRAR. Color: material principal del flujo. Las líneas son rectas, no rutas viales.
- **Material**: tipo de pretratamiento declarado en la IRAR (papel y cartón, metales, plásticos, madera, aceites y grasas, vidrio, neumáticos, otros).

Criterios:
- IRAR = filas con `tratamiento_n2_name` que contiene "I.R.A.R"; se excluyen filas con `es_outlier = 1` y toneladas no positivas.
- La base trae coordenadas solo para los generadores. Ubicación **exacta**: la IRAR también declara como generador. **Centroide comuna**: centro de la comuna según sus generadores (aproximada, con un desplazamiento mínimo). **Sin ubicacion**: la comuna no tiene generadores; sus flujos no se dibujan.
- Pendiente: geocodificar nombre y comuna con Nominatim para reducir las ubicaciones aproximadas.

Datos: Ministerio del Medio Ambiente, SINADER-RETC. Mapa base © colaboradores de OpenStreetMap.
