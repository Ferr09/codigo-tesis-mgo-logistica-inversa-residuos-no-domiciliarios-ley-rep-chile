# ==============================================================================
# ANÁLISIS EXPLORATORIO SINADER - ENVASES Y EMBALAJES (LEY REP)  |  VERSIÓN 3
# Autor: Fernando Rojas Rivera | Tesis MGO - Universidad de Chile
#
# Novedades respecto de la v1:
#   (a) Se incorpora el destino "Recepción y almacenamiento (IRAR)" (antes se
#       descartaba y sesgaba al alza la tasa de valorización).
#   (b) Materialidades ampliadas (se agregan Vidrio, Compuestos, Mezclados, Textil).
#   (c) Fig. 2: cajas y bigotes de la tasa de valorización POR ESTABLECIMIENTO,
#       por año y material, contrastada con la meta de CADA AÑO (D.S. 12/2020,
#       envases no domiciliarios) -> indicador de cumplimiento (sí/no).
#   (d) Fig. 4 y 5: flujo de entrada de materiales (kt) y frecuencia de
#       tratamiento por tipo de material.
#   (e) Fig. 6: composición por actividad económica (CIIU Rev.4) de los generadores por región.
#   (f) CCCI = Centros de Clasificación y Consolidación Intermedios. En SINADER se aproximan
#       con instalaciones receptoras IRAR: Fig. 7 y 8, tablas t7-t9.
#   (g) Fig. 0 (cobertura temporal) y Fig. 3 con índice estacional solo en años con mes 1-12.
# ==============================================================================

# 1. Paquetes necesarios -------------------------------------------------------
paquetes <- c("readxl", "dplyr", "stringr", "tidyr", "ggplot2", "scales",
              "purrr", "forcats", "readr")
instalar <- paquetes[!(paquetes %in% installed.packages()[, "Package"])]
if (length(instalar)) install.packages(instalar)

library(readxl); library(dplyr); library(stringr); library(tidyr)
library(ggplot2); library(scales); library(purrr); library(forcats); library(readr)

# Parámetros ajustables --------------------------------------------------------
ruta_carpeta   <- "data/raw"   # carpeta con los .xlsx anuales (puede ser solo 2025)
min_ton_celda  <- 1                  # t mínimas por celda región-mes (o región-año si mes = 0) para entrar a las cajas
n_ciiu_top     <- 12                 # nº de divisiones CIIU mostradas en el mapa de calor

# 2. Lectura y homologación ----------------------------------------------------
archivos <- list.files(path = ruta_carpeta, pattern = "\\.xlsx$", full.names = TRUE)

leer_sinader <- function(archivo) {
  message("Leyendo: ", basename(archivo))
  hojas <- excel_sheets(archivo)
  hoja  <- if ("Datos" %in% hojas) "Datos" else hojas[1]   # el CKAN 2025 trae hoja 'Resumen'
  df <- read_excel(archivo, sheet = hoja, col_types = "text")
  names(df) <- tolower(trimws(names(df)))

  cols_objetivo <- c(
    "año", "mes", "id_vu", "rut_razon_social", "ciiu4", "ciiu4_id", "rubro",
    "region", "comuna", "latitud", "longitud", "rol_establecimiento",
    "cantidad_toneladas", "tratamiento_n1_name", "tratamiento_n2_name",
    "ler", "ler_numero", "ler_numero_capitulo", "trazabilidad__id_vu", "trazabilidad__comuna",
    "trazabilidad__region", "es_outlier"
  )
  for (col in cols_objetivo) if (!col %in% names(df)) df[[col]] <- NA_character_

  df %>% select(all_of(cols_objetivo)) %>% mutate(archivo_origen = basename(archivo))
}

raw_sinader <- map_dfr(archivos, leer_sinader)

# 3. Limpieza, filtro LER Cap. 15 y clasificaciones ----------------------------
lab_val  <- "Valorización"
lab_eli  <- "Eliminación"
lab_irar <- "Recepción y almacenamiento (IRAR)"
lab_cons <- "Conservador: V / (V + E + IRAR)"
lab_opt  <- "Optimista: V / (V + E)"

region_corta <- function(x) {
  case_when(
    str_detect(x, "Arica")          ~ "Arica y Parinacota",
    str_detect(x, "Tarapac")        ~ "Tarapacá",
    str_detect(x, "Antofagasta")    ~ "Antofagasta",
    str_detect(x, "Atacama")        ~ "Atacama",
    str_detect(x, "Coquimbo")       ~ "Coquimbo",
    str_detect(x, "Valpara")        ~ "Valparaíso",
    str_detect(x, "Metropolitana")  ~ "Metropolitana",
    str_detect(x, "Higgins")        ~ "O'Higgins",
    str_detect(x, "Maule")          ~ "Maule",
    str_detect(x, "Ñuble")          ~ "Ñuble",
    str_detect(x, "Biob")           ~ "Biobío",
    str_detect(x, "Araucan")        ~ "Araucanía",
    str_detect(x, "Ríos")           ~ "Los Ríos",
    str_detect(x, "Lagos")          ~ "Los Lagos",
    str_detect(x, "Ays")            ~ "Aysén",
    str_detect(x, "Magallanes")     ~ "Magallanes",
    TRUE ~ x
  )
}
orden_regiones <- c("Arica y Parinacota", "Tarapacá", "Antofagasta", "Atacama", "Coquimbo",
                    "Valparaíso", "Metropolitana", "O'Higgins", "Maule", "Ñuble", "Biobío",
                    "Araucanía", "Los Ríos", "Los Lagos", "Aysén", "Magallanes")

df_ee <- raw_sinader %>%
  mutate(
    anio = as.integer(año),
    mes = as.integer(mes),
    toneladas = as.numeric(str_replace(cantidad_toneladas, ",", ".")),
    cap_ler = suppressWarnings(as.integer(ler_numero_capitulo)),
    # Código LER unificado: 2014-2021 lo traen solo en `ler_numero`; 2022-2025 en `ler`
    cod_ler = coalesce(
      str_trim(str_extract(ler, "^[0-9]{2}\\s*[0-9]{2}\\s*[0-9]{2}")),
      {
        n <- str_pad(str_extract(as.character(ler_numero), "[0-9]+"), 6, pad = "0")
        if_else(is.na(n), NA_character_,
                paste(str_sub(n, 1, 2), str_sub(n, 3, 4), str_sub(n, 5, 6)))
      }
    ),
    outlier_flag = coalesce(suppressWarnings(as.integer(es_outlier)), 0L)
  ) %>%
  filter(
    outlier_flag == 0L,   # OJO: es_outlier solo existe en 2025; ver sensibilidad más abajo
    !is.na(toneladas), toneladas > 0,
    (cap_ler %in% 15) | str_starts(coalesce(cod_ler, ""), "15")
  ) %>%
  mutate(
    material = case_when(
      str_starts(cod_ler, "15 01 01") ~ "Papel y Cartón",
      str_starts(cod_ler, "15 01 02") ~ "Plástico",
      str_starts(cod_ler, "15 01 03") ~ "Madera",
      str_starts(cod_ler, "15 01 04") ~ "Metal",
      str_starts(cod_ler, "15 01 05") ~ "Envases compuestos",
      str_starts(cod_ler, "15 01 06") ~ "Envases mezclados",
      str_starts(cod_ler, "15 01 07") ~ "Vidrio",
      str_starts(cod_ler, "15 01 09") ~ "Textil",
      TRUE ~ "Otros (cap. 15)"
    ),
    trat1 = str_to_lower(coalesce(tratamiento_n1_name, "")),
    n2l   = str_to_lower(coalesce(tratamiento_n2_name, "")),
    destino = case_when(
      str_detect(trat1, "valoriz|reciclaje")        ~ lab_val,
      str_detect(trat1, "elimin")                   ~ lab_eli,
      str_detect(trat1, "recepci|almacenamiento")   ~ lab_irar,
      TRUE ~ "Sin clasificar"
    ),
    tratamiento = case_when(
      str_detect(n2l, "i\\.r\\.a\\.r")  ~ "Pretratamiento IRAR",
      str_starts(n2l, "pretratamiento") ~ "Pretratamiento (otro)",
      str_starts(n2l, "reciclaje")      ~ "Reciclaje",
      str_detect(n2l, "reutiliz")       ~ "Preparación p/ reutilización",
      str_detect(n2l, "energ")          ~ "Recuperación de energía",
      str_detect(n2l, "disposici")      ~ "Disposición final",
      n2l == ""                         ~ "Sin dato N2",
      TRUE                              ~ "Otros (suelo, pirólisis, etc.)"
    ),
    region_c  = region_corta(region),
    ciiu_div  = str_sub(ciiu4_id, 1, 3),   # letra + división (ej. G47, C17)
    macrozona = case_when(
      str_detect(region, "Arica|Tarapacá|Antofagasta|Atacama|Coquimbo") ~ "Macrozona Norte",
      str_detect(region, "Valparaíso|Metropolitana|O'Higgins|Maule|Ñuble|Biobío") ~ "Macrozona Centro-Sur",
      str_detect(region, "Araucanía|Ríos|Lagos|Aysén|Magallanes") ~ "Macrozona Sur-Austral",
      TRUE ~ "Otra"
    )
  ) %>%
  filter(destino != "Sin clasificar")

# Metas D.S. N° 12/2020 - envases NO domiciliarios (Tabla 2). Año 1 = 2023.
# >>> VERIFICAR contra la tabla de tu anteproyecto y editar si difiere <<<
metas_rep <- tibble(
  anio             = 2023:2031,
  "Metal"          = c(23, 32, 42, 51, 61, 64, 66, 68, 70),
  "Papel y Cartón" = c(48, 54, 60, 65, 71, 74, 78, 81, 85),
  "Plástico"       = c(13, 19, 25, 32, 38, 42, 46, 51, 55)
) %>%
  pivot_longer(-anio, names_to = "material", values_to = "meta") %>%
  mutate(meta = meta / 100)

materiales_meta <- c("Papel y Cartón", "Plástico", "Metal")

dir.create("figuras/anteproyecto", recursive = TRUE, showWarnings = FALSE)
dir.create("tablas/anteproyecto",  recursive = TRUE, showWarnings = FALSE)

col_navy  <- "#0F3057"; col_teal <- "#006972"; col_slate <- "#64748B"; col_amber <- "#C05621"

tema_tesis <- theme_minimal(base_size = 11) +
  theme(
    plot.title = element_text(face = "bold", color = col_navy, size = 12),
    plot.subtitle = element_text(color = "#334155", size = 9.5, margin = margin(b = 10)),
    plot.caption = element_text(color = col_slate, size = 8, hjust = 0),
    panel.grid.minor = element_blank(),
    panel.grid.major.x = element_blank(),
    legend.position = "bottom",
    legend.title = element_blank(),
    strip.text = element_text(face = "bold", color = col_navy)
  )

# ==============================================================================
# GRÁFICO 1: EVOLUCIÓN ANUAL POR DESTINO (valorización / IRAR / eliminación)
# ==============================================================================
resumen_anual <- df_ee %>%
  group_by(anio, destino) %>%
  summarise(ton = sum(toneladas, na.rm = TRUE) / 1e3, .groups = "drop") %>%
  group_by(anio) %>%
  mutate(pct = ton / sum(ton)) %>%
  ungroup() %>%
  mutate(destino = factor(destino, levels = c(lab_eli, lab_irar, lab_val)))

write_csv(resumen_anual, "tablas/anteproyecto/t1_resumen_anual_destino.csv")

p1 <- ggplot(resumen_anual, aes(x = factor(anio), y = ton, fill = destino)) +
  geom_col(width = 0.68, alpha = 0.92) +
  geom_text(
    data = resumen_anual %>% filter(destino == lab_val),
    aes(label = percent(pct, accuracy = 0.1)),
    position = position_stack(vjust = 0.5), size = 3.1, fontface = "bold", color = "white"
  ) +
  scale_fill_manual(values = setNames(c(col_amber, "#94A3B8", col_teal), c(lab_eli, lab_irar, lab_val))) +
  scale_y_continuous(labels = label_number(big.mark = ".", suffix = " kt"),
                     expand = expansion(mult = c(0, 0.08))) +
  labs(
    title = "Generación de Envases y Embalajes Industriales por Destino (LER Cap. 15)",
    subtitle = "Miles de toneladas declaradas en SINADER. El % indica la fracción valorizada sobre el total declarado.",
    x = NULL, y = "Miles de toneladas (kt)",
    caption = "Fuente: Elaboración propia a partir de datos abiertos SINADER-RETC (MMA)."
  ) +
  tema_tesis

ggsave("figuras/anteproyecto/fig1_evolucion_destino_sinader.png", p1, width = 8.5, height = 4.6, dpi = 300)

# ==============================================================================
# GRÁFICO 2: CUMPLIMIENTO DE META REP POR AÑO Y MATERIAL (cajas y bigotes)
#   - Unidad de la caja: celda región x mes (región x año en años con mes = 0).
#     (Por establecimiento la tasa es casi binaria, 0 % o 100 %, y la caja degenera.)
#   - Rombo: tasa nacional ponderada. Línea ámbar: meta de ESE año (D.S. 12/2020).
#   - Dos escenarios para IRAR (destino intermedio sin trazabilidad final):
#       Conservador: IRAR no cuenta como valorizado.  Optimista: IRAR fuera del denominador.
# ==============================================================================
base_celda <- df_ee %>%
  filter(material %in% materiales_meta, !is.na(region_c)) %>%
  group_by(anio, material, region_c, mes) %>%
  summarise(
    ton_total = sum(toneladas),
    ton_val   = sum(toneladas[destino == lab_val]),
    ton_ve    = sum(toneladas[destino %in% c(lab_val, lab_eli)]),
    .groups = "drop"
  ) %>%
  filter(ton_total >= min_ton_celda)

tasas_celda <- bind_rows(
  base_celda %>% transmute(anio, material, region_c, mes, escenario = lab_cons, tasa = ton_val / ton_total),
  base_celda %>% filter(ton_ve > 0) %>%
    transmute(anio, material, region_c, mes, escenario = lab_opt, tasa = ton_val / ton_ve)
) %>%
  mutate(escenario = factor(escenario, levels = c(lab_cons, lab_opt)))

nacional <- df_ee %>%
  filter(material %in% materiales_meta) %>%
  group_by(anio, material) %>%
  summarise(
    ton_total = sum(toneladas),
    ton_val   = sum(toneladas[destino == lab_val]),
    ton_elim  = sum(toneladas[destino == lab_eli]),
    ton_irar  = sum(toneladas[destino == lab_irar]),
    .groups = "drop"
  ) %>%
  mutate(
    tasa_conservadora = ton_val / ton_total,
    tasa_optimista    = if_else(ton_val + ton_elim > 0, ton_val / (ton_val + ton_elim), NA_real_)
  ) %>%
  left_join(metas_rep, by = c("anio", "material")) %>%
  mutate(
    brecha_cons_pp = (tasa_conservadora - meta) * 100,
    brecha_opt_pp  = (tasa_optimista - meta) * 100,
    cumple_cons    = tasa_conservadora >= meta,
    cumple_opt     = tasa_optimista >= meta
  )

cumpl_celdas <- tasas_celda %>%
  inner_join(metas_rep, by = c("anio", "material")) %>%
  group_by(anio, material, escenario) %>%
  summarise(n_celdas = n(), mediana_tasa = median(tasa),
            pct_celdas_cumple = mean(tasa >= meta), .groups = "drop")

# Complemento tabular: % de establecimientos que cumplen (no se grafica por ser binario)
cumpl_estab <- df_ee %>%
  filter(material %in% materiales_meta) %>%
  group_by(anio, material, id_vu) %>%
  summarise(ton_total = sum(toneladas), ton_val = sum(toneladas[destino == lab_val]), .groups = "drop") %>%
  filter(ton_total >= 0.5) %>%
  inner_join(metas_rep, by = c("anio", "material")) %>%
  group_by(anio, material) %>%
  summarise(n_estab = n(), pct_estab_cumple_cons = mean(ton_val / ton_total >= meta), .groups = "drop")

write_csv(nacional,      "tablas/anteproyecto/t2_cumplimiento_nacional.csv")
write_csv(cumpl_celdas,  "tablas/anteproyecto/t3_cumplimiento_celdas_region_mes.csv")
write_csv(cumpl_estab,   "tablas/anteproyecto/t3b_cumplimiento_establecimientos.csv")

datos_box <- tasas_celda %>% inner_join(metas_rep, by = c("anio", "material"))

nac_plot <- bind_rows(
  nacional %>% transmute(anio, material, meta, escenario = lab_cons, tasa = tasa_conservadora, cumple = cumple_cons),
  nacional %>% transmute(anio, material, meta, escenario = lab_opt,  tasa = tasa_optimista,    cumple = cumple_opt)
) %>%
  filter(!is.na(meta), !is.na(tasa)) %>%
  mutate(
    escenario = factor(escenario, levels = c(lab_cons, lab_opt)),
    resultado = if_else(cumple, "Cumple", "No cumple")
  )

p2 <- ggplot(datos_box, aes(x = factor(anio), y = tasa)) +
  geom_boxplot(fill = col_teal, alpha = 0.25, color = col_teal,
               outlier.size = 0.8, outlier.alpha = 0.4, width = 0.6) +
  geom_errorbar(data = nac_plot, aes(x = factor(anio), ymin = meta, ymax = meta),
                inherit.aes = FALSE, width = 0.8, color = col_amber, linewidth = 1) +
  geom_point(data = nac_plot, aes(x = factor(anio), y = tasa, fill = resultado),
             inherit.aes = FALSE, shape = 23, size = 3.2, color = col_navy) +
  geom_text(data = nac_plot, aes(x = factor(anio), y = 1.1, label = resultado),
            inherit.aes = FALSE, size = 2.8, fontface = "bold", color = col_navy) +
  scale_fill_manual(values = c("Cumple" = col_teal, "No cumple" = col_amber)) +
  scale_y_continuous(labels = percent_format(accuracy = 1), breaks = seq(0, 1, 0.25)) +
  coord_cartesian(ylim = c(0, 1.15)) +
  facet_grid(escenario ~ material, labeller = labeller(escenario = label_wrap_gen(22))) +
  labs(
    title = "Cumplimiento de la Meta REP por Año y Materialidad",
    subtitle = paste0("Caja: tasa en celdas región-mes (≥ ", min_ton_celda,
                      " t). Rombo: tasa nacional. Línea ámbar: meta del año (D.S. N° 12/2020, no domiciliarios)."),
    x = NULL, y = "Tasa de valorización",
    caption = "Nota: las metas aplican a productores sobre lo puesto en el mercado; aquí son una referencia sobre residuos declarados. Fuente: SINADER-RETC y D.S. N° 12/2020."
  ) +
  tema_tesis

ggsave("figuras/anteproyecto/fig2_cumplimiento_meta_rep.png", p2, width = 10, height = 6.5, dpi = 300)

# ==============================================================================
# GRÁFICO 3: ESTACIONALIDAD MENSUAL POR MACROZONA (índice estacional)
#   Solo años con cobertura mensual real (>= 90 % de las toneladas con mes 1-12).
#   Los registros con mes = 0 son declaraciones anuales y NO sirven para estacionalidad.
# ==============================================================================
cobertura <- df_ee %>%
  group_by(anio) %>%
  summarise(ton_total = sum(toneladas), pct_mensual = sum(toneladas[mes > 0]) / sum(toneladas), .groups = "drop")
write_csv(cobertura, "tablas/anteproyecto/t0_cobertura_mensual_por_anio.csv")
anios_mensuales <- cobertura %>% filter(pct_mensual >= 0.9) %>% pull(anio)

estacionalidad <- df_ee %>%
  filter(anio %in% anios_mensuales, macrozona != "Otra", mes %in% 1:12) %>%
  group_by(macrozona, anio, mes) %>%
  summarise(ton_mes = sum(toneladas, na.rm = TRUE) / 1e3, .groups = "drop") %>%
  group_by(macrozona, anio) %>%
  mutate(indice = ton_mes / mean(ton_mes)) %>%
  ungroup() %>%
  mutate(mes = factor(mes, levels = 1:12))

p3 <- ggplot(estacionalidad, aes(x = mes, y = indice, group = factor(anio), color = factor(anio))) +
  geom_hline(yintercept = 1, linetype = "dashed", color = col_amber) +
  geom_line(linewidth = 0.8) + geom_point(size = 1.8) +
  facet_wrap(~macrozona, ncol = 3) +
  scale_color_manual(values = c(col_navy, col_teal, col_slate, col_amber)[seq_along(anios_mensuales)]) +
  labs(
    title = "Estacionalidad Mensual de la Generación por Macrozona",
    subtitle = "Índice = toneladas del mes / promedio mensual de la macrozona en el año. Solo años con declaración mensual.",
    x = "Mes del año", y = "Índice estacional",
    caption = "Fuente: Elaboración propia a partir de declaraciones mensuales SINADER-RETC."
  ) +
  tema_tesis

ggsave("figuras/anteproyecto/fig3_estacionalidad_macrozonas.png", p3, width = 10, height = 3.6, dpi = 300)

, dpi = 300)

# ==============================================================================
# GRÁFICO 4: FLUJO DE ENTRADA DE MATERIALES (kt) Y SU TRATAMIENTO
# ==============================================================================
colores_trat <- c(
  "Pretratamiento IRAR"            = "#94A3B8",
  "Reciclaje"                      = col_teal,
  "Preparación p/ reutilización"   = "#4FB3A9",
  "Recuperación de energía"        = "#E9B44C",
  "Disposición final"              = col_amber,
  "Pretratamiento (otro)"          = "#CBD5E1",
  "Otros (suelo, pirólisis, etc.)" = "#8B5CF6",
  "Sin dato N2"                    = "#E2E8F0"
)

flujo <- df_ee %>%
  group_by(anio, material, tratamiento) %>%
  summarise(kt = sum(toneladas) / 1e3, n_registros = n(), .groups = "drop")

write_csv(flujo, "tablas/anteproyecto/t4_flujo_kt_material_tratamiento.csv")

flujo_tot <- flujo %>%
  group_by(material) %>%
  summarise(kt = sum(kt), n_registros = sum(n_registros), .groups = "drop") %>%
  arrange(desc(kt))

flujo_ag <- flujo %>%
  group_by(material, tratamiento) %>%
  summarise(kt = sum(kt), n_registros = sum(n_registros), .groups = "drop") %>%
  mutate(material = factor(material, levels = rev(flujo_tot$material)),
         tratamiento = factor(tratamiento, levels = names(colores_trat)))

p4 <- ggplot(flujo_ag, aes(x = material, y = kt, fill = tratamiento)) +
  geom_col(position = "fill", width = 0.65) +
  geom_text(data = flujo_tot %>% mutate(material = factor(material, levels = rev(flujo_tot$material))),
            aes(x = material, y = 1, label = paste0(number(kt, accuracy = 0.1, decimal.mark = ","), " kt")),
            inherit.aes = FALSE, hjust = -0.1, size = 3.2, fontface = "bold", color = col_navy) +
  coord_flip(clip = "off") +
  scale_fill_manual(values = colores_trat, drop = FALSE) +
  scale_y_continuous(labels = percent_format(), expand = expansion(mult = c(0, 0.12))) +
  labs(
    title = "Flujo de Entrada de Materiales (kt) y Composición del Tratamiento",
    subtitle = "Barra: % de las toneladas de cada material según tratamiento N2. Etiqueta: toneladas totales (kt).",
    x = NULL, y = "Participación del material",
    caption = "Fuente: Elaboración propia a partir de SINADER-RETC."
  ) +
  guides(fill = guide_legend(nrow = 2)) +
  tema_tesis +
  theme(panel.grid.major.y = element_blank(), panel.grid.major.x = element_line(color = "#E2E8F0"))

ggsave("figuras/anteproyecto/fig4_flujo_kt_material_tratamiento.png", p4, width = 9.5, height = 5, dpi = 300)

# ==============================================================================
# GRÁFICO 5: FRECUENCIA DE TRATAMIENTO (nº de declaraciones) POR MATERIAL
# ==============================================================================
freq <- flujo_ag %>%
  group_by(material) %>%
  mutate(pct_reg = n_registros / sum(n_registros)) %>%
  ungroup() %>%
  filter(n_registros > 0)

p5 <- ggplot(freq, aes(x = tratamiento, y = material, fill = pct_reg)) +
  geom_tile(color = "white") +
  geom_text(aes(label = number(n_registros, big.mark = ".")), size = 3, color = "#0F172A") +
  scale_fill_gradient(low = "#F1F5F9", high = col_teal, labels = percent_format(accuracy = 1)) +
  labs(
    title = "Frecuencia de Tratamiento por Tipo de Material",
    subtitle = "Número de declaraciones (celda) y % dentro de cada material (color).",
    x = NULL, y = NULL,
    caption = "Fuente: Elaboración propia a partir de SINADER-RETC."
  ) +
  tema_tesis +
  theme(axis.text.x = element_text(angle = 30, hjust = 1), panel.grid = element_blank(),
        legend.position = "right", legend.title = element_text())

ggsave("figuras/anteproyecto/fig5_frecuencia_tratamiento_material.png", p5, width = 9.5, height = 5, dpi = 300)

# ==============================================================================
# GRÁFICO 6: CONCENTRACIÓN DE CIIU (división) A TRAVÉS DE LAS REGIONES
#   Color: % del total regional aportado por cada división CIIU.
#   Texto: % (solo si >= 3 %).  Tabla t5: kt, %, e índice HHI por región.
# ==============================================================================
etiquetas_ciiu <- df_ee %>%
  filter(!is.na(ciiu_div)) %>%
  count(ciiu_div, ciiu4, sort = TRUE) %>%
  group_by(ciiu_div) %>% slice(1) %>% ungroup() %>%
  transmute(ciiu_div, etiqueta = paste0(ciiu_div, " ", str_trunc(ciiu4, 36)))

conc_full <- df_ee %>%
  filter(!is.na(region_c), !is.na(ciiu_div)) %>%
  group_by(region_c, ciiu_div) %>%
  summarise(kt = sum(toneladas) / 1e3, .groups = "drop") %>%
  group_by(region_c) %>%
  mutate(share = kt / sum(kt)) %>%
  ungroup()

hhi_region <- conc_full %>%
  group_by(region_c) %>%
  summarise(kt_total = sum(kt), n_divisiones = n(), HHI = sum(share^2),
            division_dominante = ciiu_div[which.max(share)],
            share_dominante = max(share), .groups = "drop") %>%
  arrange(desc(HHI))

write_csv(conc_full %>% left_join(etiquetas_ciiu, by = "ciiu_div"), "tablas/anteproyecto/t5_concentracion_ciiu_region.csv")
write_csv(hhi_region, "tablas/anteproyecto/t6_hhi_ciiu_por_region.csv")

top_div <- conc_full %>% group_by(ciiu_div) %>% summarise(kt = sum(kt)) %>%
  arrange(desc(kt)) %>% slice_head(n = n_ciiu_top) %>% pull(ciiu_div)

conc_plot <- conc_full %>%
  mutate(ciiu_g = if_else(ciiu_div %in% top_div, ciiu_div, "Otros")) %>%
  group_by(region_c, ciiu_g) %>%
  summarise(kt = sum(kt), share = sum(share), .groups = "drop") %>%
  left_join(etiquetas_ciiu, by = c("ciiu_g" = "ciiu_div")) %>%
  mutate(etiqueta = coalesce(etiqueta, "Otras divisiones"),
         region_c = factor(region_c, levels = orden_regiones))

orden_ciiu <- c(
  conc_plot %>% filter(ciiu_g != "Otros") %>% group_by(etiqueta) %>% summarise(k = sum(kt)) %>%
    arrange(k) %>% pull(etiqueta) %>% rev(),
  "Otras divisiones"
)
conc_plot <- conc_plot %>% mutate(etiqueta = factor(etiqueta, levels = rev(orden_ciiu)))

p6 <- ggplot(conc_plot, aes(x = region_c, y = etiqueta, fill = share)) +
  geom_tile(color = "white") +
  geom_text(aes(label = if_else(share >= 0.03, percent(share, accuracy = 1), "")),
            size = 2.8, color = "#0F172A") +
  scale_fill_gradient(low = "#F1F5F9", high = col_navy, labels = percent_format(accuracy = 1)) +
  labs(
    title = "Concentración de Actividades CIIU Rev.4 (división) por Región",
    subtitle = paste0("% de las toneladas de envases y embalajes de cada región (norte → sur). Top ", n_ciiu_top, " divisiones nacionales."),
    x = NULL, y = NULL,
    caption = "Nota: la etiqueta corresponde a la clase CIIU4 más frecuente de cada división. Fuente: SINADER-RETC."
  ) +
  tema_tesis +
  theme(axis.text.x = element_text(angle = 40, hjust = 1), panel.grid = element_blank(),
        legend.position = "right", legend.title = element_text())

ggsave("figuras/anteproyecto/fig6_concentracion_ciiu_regiones.png", p6, width = 10, height = 6.5, dpi = 300)

# ==============================================================================
# GRÁFICO 0: COBERTURA TEMPORAL (declaración anual vs. mensual)
# ==============================================================================
cob_tipo <- df_ee %>%
  mutate(tipo = if_else(mes == 0, "Declaración anual (mes = 0)", "Declaración mensual (mes 1-12)")) %>%
  group_by(anio, tipo) %>%
  summarise(kt = sum(toneladas) / 1e3, .groups = "drop")

p0 <- ggplot(cob_tipo, aes(x = factor(anio), y = kt, fill = tipo)) +
  geom_col(width = 0.7) +
  scale_fill_manual(values = c("Declaración anual (mes = 0)" = "#94A3B8", "Declaración mensual (mes 1-12)" = col_teal)) +
  scale_y_continuous(labels = label_number(suffix = " kt"), expand = expansion(mult = c(0, 0.08))) +
  labs(title = "Cobertura temporal de la base: declaraciones anuales vs. mensuales (LER Cap. 15)",
       x = NULL, y = "Miles de toneladas (kt)", caption = "Fuente: Elaboración propia a partir de SINADER-RETC.") +
  tema_tesis
ggsave("figuras/anteproyecto/fig0_cobertura_declaracion.png", p0, width = 8, height = 3.6, dpi = 300)

# ==============================================================================
# CCCI (Centros de Clasificación y Consolidación Intermedios) - PROXY: instalaciones IRAR
#   Instalación = trazabilidad__id_vu en registros con tratamiento IRAR.
#   GRÁFICO 7: generación vs. recepción IRAR y nº de instalaciones por región.
#   GRÁFICO 8: matriz origen-destino región generadora -> región de la instalación.
#   Tablas: t7 (resumen regional + HHI), t8 (matriz O-D, kt), t9 (distancias).
# ==============================================================================
df_irar <- df_ee %>%
  filter(destino == lab_irar) %>%
  mutate(region_dest = region_corta(trazabilidad__region)) %>%
  filter(!is.na(region_dest))

gen_reg <- df_ee %>% filter(!is.na(region_c)) %>% group_by(region_c) %>%
  summarise(gen_kt = sum(toneladas) / 1e3, .groups = "drop")

fac_reg <- df_irar %>%
  group_by(region_dest, trazabilidad__id_vu) %>%
  summarise(ton = sum(toneladas), .groups = "drop") %>%
  group_by(region_dest) %>%
  mutate(sh = ton / sum(ton)) %>%
  summarise(n_instalaciones = n(), recibido_kt = sum(ton) / 1e3,
            HHI_instalaciones = sum(sh^2), share_top1 = max(sh), .groups = "drop")

resumen_ccci <- tibble(region = orden_regiones) %>%
  left_join(gen_reg, by = c("region" = "region_c")) %>%
  left_join(fac_reg, by = c("region" = "region_dest")) %>%
  mutate(across(c(gen_kt, n_instalaciones, recibido_kt), ~ coalesce(.x, 0)),
         region = factor(region, levels = orden_regiones))
write_csv(resumen_ccci, "tablas/anteproyecto/t7_ccci_proxy_irar_por_region.csv")

p7a <- resumen_ccci %>%
  select(region, `Generación declarada (kt)` = gen_kt, `Recepción IRAR (kt)` = recibido_kt) %>%
  pivot_longer(-region, names_to = "serie", values_to = "kt") %>%
  ggplot(aes(x = fct_rev(region), y = kt, fill = serie)) +
  geom_col(position = position_dodge(width = 0.75), width = 0.7) +
  coord_flip() +
  scale_y_continuous(trans = "pseudo_log", breaks = c(0, 1, 10, 100), labels = label_number()) +
  scale_fill_manual(values = c("Generación declarada (kt)" = "#94A3B8", "Recepción IRAR (kt)" = col_teal)) +
  labs(title = "Generación vs. recepción IRAR por región", x = NULL, y = "kt (escala log simétrica)",
       caption = "Fuente: Elaboración propia a partir de SINADER-RETC.") +
  tema_tesis +
  theme(panel.grid.major.y = element_blank(), panel.grid.major.x = element_line(color = "#E2E8F0"))
ggsave("figuras/anteproyecto/fig7_ccci_proxy_irar_regiones.png", p7a, width = 8.5, height = 5, dpi = 300)

od <- df_irar %>%
  filter(!is.na(region_c)) %>%
  group_by(region_origen = region_c, region_dest) %>%
  summarise(kt = sum(toneladas) / 1e3, .groups = "drop") %>%
  group_by(region_origen) %>%
  mutate(pct_origen = kt / sum(kt)) %>%
  ungroup()
write_csv(od, "tablas/anteproyecto/t8_matriz_origen_destino_irar.csv")

p8 <- od %>%
  mutate(region_origen = factor(region_origen, levels = rev(orden_regiones)),
         region_dest   = factor(region_dest, levels = orden_regiones)) %>%
  ggplot(aes(x = region_dest, y = region_origen, fill = pct_origen)) +
  geom_tile(color = "white") +
  geom_text(aes(label = if_else(pct_origen >= 0.1, round(pct_origen * 100), NA_real_)), size = 2.6, na.rm = TRUE) +
  scale_fill_gradient(low = "#F1F5F9", high = col_navy, labels = percent_format(accuracy = 1)) +
  labs(title = "Destino IRAR de los flujos de cada región (% de kt de origen)",
       x = "Región de la instalación IRAR receptora", y = "Región del generador",
       caption = "Fuente: Elaboración propia a partir de SINADER-RETC.") +
  tema_tesis +
  theme(axis.text.x = element_text(angle = 60, hjust = 1), panel.grid = element_blank(),
        legend.position = "right", legend.title = element_text())
ggsave("figuras/anteproyecto/fig8_matriz_origen_destino_irar.png", p8, width = 8, height = 6.2, dpi = 300)

# Distancias en línea recta generador -> centroide de la comuna de la instalación (aprox.)
haversine <- function(lat1, lon1, lat2, lon2) {
  r <- 6371; rad <- pi / 180
  a <- sin((lat2 - lat1) * rad / 2)^2 + cos(lat1 * rad) * cos(lat2 * rad) * sin((lon2 - lon1) * rad / 2)^2
  2 * r * asin(sqrt(a))
}
centroides <- raw_sinader %>%
  mutate(region_c = region_corta(region), lat = suppressWarnings(as.numeric(latitud)),
         lon = suppressWarnings(as.numeric(longitud))) %>%
  filter(!is.na(lat), !is.na(lon)) %>%
  group_by(region_c, comuna) %>%
  summarise(lat_d = median(lat), lon_d = median(lon), .groups = "drop")

dist_irar <- df_irar %>%
  mutate(lat_o = suppressWarnings(as.numeric(latitud)), lon_o = suppressWarnings(as.numeric(longitud))) %>%
  left_join(centroides, by = c("region_dest" = "region_c", "trazabilidad__comuna" = "comuna")) %>%
  filter(!is.na(lat_o), !is.na(lat_d)) %>%
  mutate(km = haversine(lat_o, lon_o, lat_d, lon_d))

resumen_dist <- dist_irar %>%
  group_by(region_origen = region_c) %>%
  summarise(kt = sum(toneladas) / 1e3, km_ponderado = weighted.mean(km, toneladas),
            pct_kt_sobre_500km = sum(toneladas[km > 500]) / sum(toneladas), .groups = "drop")
write_csv(resumen_dist, "tablas/anteproyecto/t9_distancia_generador_irar.csv")
message("Distancia media ponderada generador->IRAR (km): ", round(weighted.mean(dist_irar$km, dist_irar$toneladas), 1))

message("Proceso finalizado. Figuras en figuras/anteproyecto y tablas en tablas/anteproyecto")


# ---- Control de calidad: registros Cap. 15 sin material por año (debe ser ~0) ----
cat("\nSensibilidad atípicos 2025 (kt, con vs sin filtro):\n")
raw_sinader %>%
  mutate(anio = as.integer(año), t = as.numeric(str_replace(cantidad_toneladas, ",", ".")),
         o = coalesce(suppressWarnings(as.integer(es_outlier)), 0L)) %>%
  filter(anio == 2025) %>%
  summarise(con_filtro_kt = sum(t[o == 0], na.rm = TRUE) / 1000,
            sin_filtro_kt = sum(t, na.rm = TRUE) / 1000) %>% print()
