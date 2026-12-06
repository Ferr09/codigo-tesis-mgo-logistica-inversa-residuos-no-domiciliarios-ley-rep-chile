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

## Mapa de IRAR (Python)
```
pip install -r requirements.txt
python python/irar_map.py --data-dir data/raw --out outputs/mapas
```
Genera `outputs/mapas/mapa_IRAR.html` (mapa sobre OpenStreetMap con selector de año, requiere internet para el fondo) y `outputs/mapas/irar_tabla.csv` (una fila por IRAR, con toneladas por año).

Criterios:
- IRAR = filas con `tratamiento_n2_name` que contiene "I.R.A.R"; se excluyen filas con `es_outlier = 1` y toneladas no positivas.
- La base trae coordenadas solo para los generadores. Ubicación **exacta**: la IRAR también declara como generador. **Centroide comuna**: centro de la comuna según sus generadores (aproximada). **Sin ubicacion**: la comuna no tiene generadores.
- Pendiente: geocodificar nombre y comuna con Nominatim para reducir las ubicaciones aproximadas.

Datos: Ministerio del Medio Ambiente, SINADER-RETC. Mapa base © colaboradores de OpenStreetMap.
