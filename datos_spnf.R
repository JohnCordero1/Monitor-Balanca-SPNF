# =============================================================================
# datos_spnf.R  -  Pipeline del dashboard "Balance del SPNF"
# Lee los Excel, actualiza la serie histórica con los archivos MEFP recientes,
# empalma/el PIB, calcula medidas y escribe dashboard_data.json + index.html
# =============================================================================
suppressPackageStartupMessages({library(readxl); library(jsonlite); library(dplyr);
  library(tidyr); library(stringr); library(lubridate)})
t0  <- Sys.time()
say <- function(...) cat(sprintf("[%5.1fs] ", as.numeric(difftime(Sys.time(), t0, units = "secs"))), ..., "\n", sep = "")

# ---- 0. Configuración --------------------------------------------------------
DIR_IN <- DIR_IN <- "D:/Usuario/Desktop/SPNF"
F <- lapply(list(hist = "Datos-SPNF-1990-2026.xlsx", 
                 y25 = "SPNFGOBEMP2025_0.xlsx",
                 y26 = "SPNFGOBEMP2026-WEB_08.xlsx", 
                 pib90 = "PIB_Tipo_Gasto_Trim_1990-2024.xlsx",
                 pib17 = "PIB_Tipo_Gasto_Trim_2017-2026.xlsx", 
                 tpl = "template.html"),
            function(f) file.path(DIR_IN, f))
for (f in F) if (!file.exists(f)) stop("Falta el insumo: ", f, call. = FALSE)
OUT_JSON <- file.path(DIR_IN, "dashboard_data.json"); 
OUT_HTML <- file.path(DIR_IN, "index.html")
ANIO_BASE_NUEVA <- 2017L

num <- function(x) suppressWarnings(as.numeric(x))
rd  <- function(f, sheet = 1) read_excel(f, sheet = sheet, col_names = FALSE, col_types = "text", .name_repair = "minimal")
ROM <- c("I", "II", "III", "IV")
MES <- c("ENE","FEB","MAR","ABR","MAY","JUN","JUL","AGO","SEP","OCT","NOV","DIC")

# Etiqueta de fila -> clave única (TRANSFERENCIAS CORRIENTES aparece en ingresos y en egresos)
KEYS <- c("INGRESOS TOTALES"="ing_tot",
          "INGRESOS CORRIENTES"="ing_cor",
          "INGRESOS TRIBUTARIOS"="ing_trib",
          "IMPUESTOS S/ HIDROCARBUROS"="ing_hidroimp",
          "HIDROCARBUROS"="ing_hidro",
          "OTRAS EMPRESAS"="ing_otemp",
          "OTROS INGRESOS CORRIENTES"="ing_otros",
          "INGRESOS DE CAPITAL"="ing_cap",
          "EGRESOS TOTALES"="egr_tot",
          "EGRESOS CORRIENTES"="egr_cor",
          "SERVICIOS PERSONALES"="egr_pers",
          "BIENES Y SERVICIOS"="egr_bys",
          "INTERESES DEUDA EXTERNA"="egr_intext",
          "INTERESES DEUDA INTERNA"="egr_intint",
          "OTROS EGRESOS CORRIENTES"="egr_otros",
          "GASTOS NO IDENTIFICADOS"="egr_noident",
          "EGRESOS DE CAPITAL"="egr_cap",
          "FINANCIAMIENTO"="fin",
          "CREDITO EXTERNO NETO"="cred_ext",
          "CREDITO INTERNO NETO"="cred_int")
norm_lab <- function(x) toupper(stringi::stri_trans_general(str_squish(x), "Latin-ASCII")) #sin tildes, mayúsculas
spnf_key <- function(lab, sec) {
  l <- norm_lab(lab)
  if (l == "TRANSFERENCIAS CORRIENTES") return(paste0(sec, "_transf"))
  unname(KEYS[l])
}

# ---- 1. SPNF histórico (formato corto: T1..T4 + año en columnas) ------------
read_hist <- function(f) {
  raw <- rd(f); 
  hr <- which(apply(raw, 1, function(r) any(r %in% "T1")))[1]
  hd <- as.character(unlist(raw[hr, ])); 
  yr <- q <- rep(NA_integer_, length(hd)); 
  pend <- integer(0)
  for (c in seq_along(hd)) { h <- hd[c]; if (is.na(h)) next
    if (grepl("^T[1-4]$", h)) { q[c] <- as.integer(substr(h, 2, 2)); pend <- c(pend, c) }
    else if (grepl("^[0-9]{4}", h)) { yr[pend] <- as.integer(substr(h, 1, 4)); pend <- integer(0) } }
  cols <- which(!is.na(q) & !is.na(yr)); sec <- "ing"; out <- list()
  for (r in (hr + 1):nrow(raw)) { lab <- raw[[1]][r]; if (is.na(lab)) next
    if (grepl("^(Fuente|Elaboraci)", lab)) break
    if (norm_lab(lab) == "EGRESOS TOTALES") sec <- "egr"
    k <- spnf_key(lab, sec); if (is.na(k)) next
    out[[length(out) + 1]] <- tibble(key = k, year = yr[cols], q = q[cols], value = num(unlist(raw[r, cols]))) }
  bind_rows(out)
}

# ---- 2. Archivos MEFP mensuales (ENE..DIC + TRIM.n + TOTAL) -----------------
read_mensual <- function(f, sheet) {
  raw <- rd(f, sheet); 
  hr <- which(apply(raw, 1, function(r) any(r %in% "ENE")))[1]
  yr <- as.integer(str_extract(paste(unlist(raw[1:3, 1]), collapse = " "), "[0-9]{4}"))
  hd <- as.character(unlist(raw[hr, ]));
  mcol <- which(hd %in% MES);
  tcol <- which(grepl("^TRIM\\.[1-4]$", hd))
  sec <- "ing";
  m <- list();
  qq <- list()
  for (r in (hr + 1):nrow(raw)) { lab <- raw[[1]][r]; if (is.na(lab)) next
    if (norm_lab(lab) == "EGRESOS TOTALES") sec <- "egr"
    k <- spnf_key(lab, sec); if (is.na(k)) next
    m[[length(m) + 1]]   <- tibble(key = k, year = yr, month = match(hd[mcol], MES), value = num(unlist(raw[r, mcol])))
    qq[[length(qq) + 1]] <- tibble(key = k, year = yr, q = as.integer(substr(hd[tcol], 6, 6)), value = num(unlist(raw[r, tcol]))) }
  full <- sapply(1:4, function(i) all((3 * i - 2):(3 * i) %in% match(hd[mcol], MES)))   # trimestre con sus 3 meses
  say("  ", basename(f), ": año ", yr, ", meses ", paste(hd[mcol][c(1, length(mcol))], collapse = "-"),
      ", trimestres completos: ", paste(which(full), collapse = ","))
  list(month = bind_rows(m), quarter = filter(bind_rows(qq), full[q]))
}

say("Leyendo SPNF...")
h   <- filter(read_hist(F$hist), !is.na(value))
n25 <- read_mensual(F$y25, "SPNF");
n26 <- read_mensual(F$y26, "SPNF_Web")
qn  <- bind_rows(n25$quarter, n26$quarter)
chg <- inner_join(h, qn, by = c("key", "year", "q"), suffix = c("_ant", "_nuevo")) %>% mutate(d = value_nuevo - value_ant)
say(sprintf("Valores trimestrales actualizados con los archivos MEFP: %d (mayor diferencia: %.2f MM Bs)", nrow(chg), max(abs(chg$d))))
q <- bind_rows(qn, anti_join(h, qn, by = c("key", "year", "q"))) # lo nuevo reemplaza al histórico

w <- q %>% pivot_wider(names_from = key, values_from = value) %>% arrange(year, q) %>%
  mutate(bal_glob = ing_tot - egr_tot,
         bal_prim = ing_tot - egr_tot + egr_intext + egr_intint,
         bal_cor  = ing_cor - egr_cor)
stopifnot(!anyNA(w$ing_tot), all(diff(w$year * 4 + w$q) == 1)) # serie completa y sin saltos

# ---- 3. Validaciones de consistencia ----------------------------------------
chk <- function(nm, d, tol = 0.5) { bad <- which(abs(d) > tol); i <- which.max(abs(d))
  say(sprintf("  %-40s %s", nm, if (!length(bad)) "OK" else
    sprintf("ADVERTENCIA %d periodos |dif|>%.1f (máx %.2f en T%d-%d)", length(bad), tol, abs(d[i]), w$q[i], w$year[i]))) }
say("Validaciones:")
chk("Ingresos = corrientes + capital", w$ing_tot - w$ing_cor - w$ing_cap)
chk("Egresos = corrientes + capital",  w$egr_tot - w$egr_cor - w$egr_cap)
chk("Suma de ingresos corrientes", w$ing_cor - (w$ing_trib + w$ing_hidroimp + w$ing_hidro + w$ing_otemp + w$ing_transf + w$ing_otros))
chk("Suma de egresos corrientes",  w$egr_cor - (w$egr_pers + w$egr_bys + w$egr_intext + w$egr_intint + w$egr_transf + w$egr_otros + w$egr_noident))
chk("Financiamiento = -Balance global", w$fin + w$bal_glob)

# ---- 4. PIB a precios corrientes (millones de Bs) ---------------------------
read_pib90 <- function(f) { # base 1990, en MILES de Bs -> millones
  raw <- rd(f); 
  a <- str_squish(raw[[1]]); 
  hr <- which(a == "PERIODO")[1]
  pc <- which(grepl("^PIB A PRECIOS", toupper(str_squish(unlist(raw[hr, ])))))[1]; 
  yr <- NA; out <- list()
  for (r in (hr + 1):nrow(raw)) { x <- a[r]; if (is.na(x)) next; if (grepl("^Fuente", x)) break
    if (grepl("^[0-9]{4}", x)) yr <- as.integer(substr(x, 1, 4)) else {
      rr <- str_match(x, "^(IV|III|II|I) Trimestre")[, 2]
      if (!is.na(rr)) out[[length(out) + 1]] <- tibble(year = yr, q = match(rr, ROM), pib = num(raw[[pc]][r]) / 1000) } }
  bind_rows(out)
}
read_pib17 <- function(f) { # base 2017, ya en millones de Bs
  raw <- rd(f)   # readxl descarta columnas vacías a la izquierda: ubicamos "PERIODO" por contenido
  pos <- which(matrix(str_squish(unlist(raw)) %in% "PERIODO", nrow = nrow(raw)), arr.ind = TRUE)[1, ]
  hr <- pos[["row"]]; lc <- pos[["col"]]
  pr <- which(grepl("^PRODUCTO", norm_lab(raw[[lc]])))[1]
  yr <- as.integer(str_extract(unlist(raw[hr, ]), "[0-9]{4}")); for (i in 2:length(yr)) if (is.na(yr[i])) yr[i] <- yr[i - 1]
  tibble(year = yr, q = match(str_squish(unlist(raw[hr + 1, ])), ROM), pib = num(unlist(raw[pr, ]))) %>%
    filter(!is.na(q), !is.na(pib), year >= ANIO_BASE_NUEVA)
}
say("Leyendo PIB...")
p90 <- read_pib90(F$pib90); 
p17 <- read_pib17(F$pib17)
ov  <- inner_join(p90, p17, by = c("year", "q"), suffix = c("_90", "_17")) %>% group_by(year) %>%
  summarise(razon = sum(pib_17) / sum(pib_90), .groups = "drop")
f_emp <- ov$razon[ov$year == ANIO_BASE_NUEVA]
say("  Razón PIB base2017/base1990 en el solape: ", paste(ov$year, round(ov$razon, 3), collapse = " | "))
pib <- bind_rows(filter(p90, year < ANIO_BASE_NUEVA), p17) %>% arrange(year, q) %>%
  mutate(pib_se = pib, pib_e = if_else(year < ANIO_BASE_NUEVA, pib * f_emp, pib)) %>% select(year, q, pib_se, pib_e)
stopifnot(all(diff(pib$year * 4 + pib$q) == 1))

# ---- 5. Medidas por granularidad (T = trimestral, A4 = últimos 4 trim., A = anual)
LV  <- c("ing_tot","ing_cor","ing_trib","ing_hidroimp","ing_hidro","ing_otemp","ing_transf","ing_otros","ing_cap",
         "egr_tot","egr_cor","egr_pers","egr_bys","egr_intext","egr_intint","egr_transf","egr_otros","egr_noident","egr_cap",
         "fin","cred_ext","cred_int","bal_glob","bal_prim","bal_cor")
ING <- c("ing_trib","ing_hidroimp","ing_hidro","ing_otemp","ing_transf","ing_otros","ing_cap")
EGR <- c("egr_pers","egr_bys","egr_intext","egr_intint","egr_transf","egr_otros","egr_noident","egr_cap")
CREC <- c(setdiff(c(ING, EGR), "egr_noident"), "ing_tot", "ing_cor", "egr_tot", "egr_cor")  # solo series positivas
base <- left_join(w[, c("year", "q", LV)], pib, by = c("year", "q")) %>% arrange(year, q)
roll4 <- function(x) vapply(seq_along(x), function(i) if (i < 4) NA_real_ else sum(x[(i - 3):i]), 0)
SUMC <- c(LV, "pib_se", "pib_e")
agg <- list(
  T  = mutate(base, l = paste0("T", q, "-", year)),
  A4 = base %>% mutate(across(all_of(SUMC), roll4), l = paste0("T", q, "-", year)) %>% filter(!is.na(ing_tot)),
  A  = base %>% group_by(year) %>% filter(n() == 4) %>% summarise(across(all_of(SUMC), sum), .groups = "drop") %>%
         mutate(l = as.character(year)))
measures <- function(d, lag) {
  s <- as.list(d[LV]); s$pib_se <- d$pib_se; s$pib_e <- d$pib_e
  for (k in LV) { s[[paste0("pp_", k)]] <- 100 * d[[k]] / d$pib_se    # % PIB sin empalme
                  s[[paste0("pe_", k)]] <- 100 * d[[k]] / d$pib_e }   # % PIB empalmado
  for (k in c(ING, EGR)) s[[paste0("s_", k)]] <- 100 * d[[k]] / d[[if (k %in% ING) "ing_tot" else "egr_tot"]]
  for (k in CREC) { x <- d[[k]]; p <- c(rep(NA_real_, lag), head(x, -lag))
                    s[[paste0("g_", k)]] <- ifelse(!is.na(p) & p > 0, 100 * (x / p - 1), NA_real_) }
  list(p = list(l = d$l, y = d$year), s = s)
}
gran <- list(T = measures(agg$T, 4), A4 = measures(agg$A4, 4), A = measures(agg$A, 1))

# ---- 6. Acumulado del año en curso vs mismo periodo del año anterior --------
mm   <- bind_rows(n25$month, n26$month) %>% filter(!is.na(value))
ult  <- filter(n26$month, !is.na(value)); 
mcut <- max(ult$month); yA <- max(ult$year); 
yP <- yA - 1
acum <- function(yy) { x <- mm %>% filter(year == yy, month <= mcut) %>% group_by(key) %>% summarise(v = sum(value), .groups = "drop")
  v <- setNames(x$v, x$key)
  c(v, bal_glob = v[["ing_tot"]] - v[["egr_tot"]], bal_cor = v[["ing_cor"]] - v[["egr_cor"]],
    bal_prim = v[["ing_tot"]] - v[["egr_tot"]] + v[["egr_intext"]] + v[["egr_intint"]]) }
a <- acum(yA); p <- acum(yP); ks <- c("ing_tot", "egr_tot", "bal_glob", "bal_prim", "bal_cor")
ytd <- list(mes = c("Ene","Feb","Mar","Abr","May","Jun","Jul","Ago","Sep","Oct","Nov","Dic")[mcut], anio = yA, previo = yP,
            items = setNames(lapply(ks, function(k) list(act = a[[k]], prev = p[[k]])), ks))
say(sprintf("Acumulado Ene-%s %d: balance global %.1f vs %.1f en %d", ytd$mes, yA, a[["bal_glob"]], p[["bal_glob"]], yP))

# ---- 7. Serialización -------------------------------------------------------
ult_l <- tail(agg$T$l, 1)
meta <- list(variable = "Balance del SPNF", titulo = "Dashboard del Balance del SPNF",
  fuente = "Ministerio de Economía y Finanzas Públicas (MEFP); PIB: Instituto Nacional de Estadística (INE)",
  unidad = "Millones de Bs y % del PIB", base = "No aplica (PIB a precios corrientes)", periodicidad_origen = "trimestral",
  decimales = 2, polaridad = list(sube = "bueno"), ultimo_trimestre = ult_l, factor_empalme = f_emp,
  anio_cambio_base = ANIO_BASE_NUEVA, fecha_generacion = format(now(), "%Y-%m-%dT%H:%M:%S%z"),
  notas = c("Anual = suma de trimestres completos; 4T = suma móvil de 4 trimestres.",
            paste0("El trimestre en curso (", ytd$mes, " ", yA, ") es parcial y solo se usa en el acumulado."),
            "Cifras recientes preliminares y sujetas a revisión."))
js <- toJSON(list(meta = meta, gran = gran, ytd = ytd), auto_unbox = TRUE, null = "null", na = "null", digits = 4)
writeLines(js, OUT_JSON, useBytes = TRUE)

tpl <- paste(readLines(F$tpl, encoding = "UTF-8", warn = FALSE), collapse = "\n")
mk <- "<!--INLINE_DATA-->"; pos <- as.integer(regexpr(mk, tpl, fixed = TRUE))
if (pos < 0) stop("template.html no contiene el marcador ", mk, call. = FALSE)
writeLines(paste0(substr(tpl, 1, pos - 1), "<script>var INLINE_DATA=", as.character(js), ";</script>",
                  substr(tpl, pos + nchar(mk), nchar(tpl))), OUT_HTML, useBytes = TRUE)
say(sprintf("Listo. Último trimestre: %s | JSON: %.0f KB | %s", ult_l, file.size(OUT_JSON) / 1024, basename(OUT_HTML)))
