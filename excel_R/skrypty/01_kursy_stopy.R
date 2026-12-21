# 01_kursy_stopy.R - pakiet 0: kursy NBP i stopy referencyjne (dawniej pakiet0/skrypty/licz.py)
#
# Uzycie (z katalogu projektu, w ktorym sa pakiet0 ... pakiet5 i excel_R):
#   Rscript excel_R/skrypty/01_kursy_stopy.R
#
# Czyta tylko pliki z pakiet0/dane_surowe/ (pobrane przez 00_pobierz.R). Nie laczy sie z siecia.
# Zapisuje do excel_R/wyniki_R/:
#   kursy_dzienne.csv, kursy_cny_tabela_b.csv, kursy_miesieczne.csv, kursy_kwartalne.csv,
#   stopy_dzienne.csv, stopy_miesieczne.csv, stopy_kwartalne.csv, kontrole_stop.csv
# Liczby w %, kursy w zl za 1 jednostke waluty. Zalozenia: pakiet0/zalozenia.md (Z1-Z10).
# Pakiety: jsonlite, readxl.

suppressPackageStartupMessages({ library(jsonlite); library(readxl) })
a <- commandArgs(trailingOnly = TRUE)
ROOT <- if (length(a) >= 1) a[1] else "."
S <- file.path(ROOT, "pakiet0", "dane_surowe")
W <- file.path(ROOT, "excel_R", "wyniki_R"); dir.create(W, showWarnings = FALSE, recursive = TRUE)
WALUTY <- c("EUR", "USD", "CHF", "JPY", "GBP", "CNY", "SEK")

# --- parametry zamiennikow stop (zalozenia Z8, Z9) ---------------------------------------------
ISDA_USD6M <- 0.42826   # korekta ISDA LIBOR USD 6M -> SOFR, pp
ISDA_CHF3M <- 0.0571    # korekta ISDA LIBOR CHF 3M -> SARON, pp
OKNO_PREMII <- c("2015-10", "2016-09")   # okno mediany premii 6M-3M (odcinek B)
KONIEC_A <- "2016-09"; KONIEC_B <- "2023-06"; KONIEC_SYNT <- "2024-09"; KONIEC_LIBOR_CHF <- "2021-12"

zapisz <- function(df, nazwa, cyfry) {
  df <- as.data.frame(df)
  for (k in names(df)) {
    if (is.numeric(df[[k]])) df[[k]] <- ifelse(is.na(df[[k]]), "", formatC(df[[k]], format = "f", digits = cyfry))
    if (is.logical(df[[k]])) df[[k]] <- ifelse(df[[k]], "True", "False")
  }
  q <- which(sapply(df, function(k) is.character(k) && any(grepl(",", k))))
  write.csv(df, file.path(W, nazwa), row.names = FALSE, na = "", quote = if (length(q)) q else FALSE)
}
ostatni <- function(x) { x <- x[!is.na(x)]; if (length(x)) x[length(x)] else NA }
srednia <- function(x) if (all(is.na(x))) NA_real_ else mean(x, na.rm = TRUE)
miesiac <- function(d) format(d, "%Y-%m")
kwartal <- function(d) paste0(format(d, "%Y"), "Q", (as.integer(format(d, "%m")) - 1) %/% 3 + 1)
m2q <- function(m) paste0(substr(m, 1, 4), "Q", (as.integer(substr(m, 6, 7)) - 1) %/% 3 + 1)

# ============================================================ kursy NBP
# 2001: archiwum xls (naglowek "1 USD", "100 JPY" -> przeliczenie na 1 jednostke)
x <- suppressMessages(read_excel(file.path(S, "nbp", "archiwum_tab_a_2001.xls"), col_names = FALSE, col_types = "text"))
nag <- as.character(unlist(x[1, ]))
d0 <- suppressWarnings(as.Date(as.numeric(x[[1]]), origin = "1899-12-30"))
ok <- which(!is.na(d0)); ok <- ok[ok > 1]
a2001 <- data.frame(data = d0[ok], tabela = x[[ncol(x)]][ok], stringsAsFactors = FALSE)
for (j in seq_along(nag)) {
  p <- strsplit(trimws(nag[j]), "\\s+")[[1]]
  if (length(p) == 2 && p[2] %in% WALUTY) a2001[[p[2]]] <- as.numeric(x[[j]][ok]) / as.numeric(p[1])
}
# 2002-: API NBP, cale tabele A (kurs za 1 jednostke)
wiersze <- list()
for (f in sort(Sys.glob(file.path(S, "nbp", "tabA_*.json")))) {
  txt <- paste(readLines(f, warn = FALSE, encoding = "UTF-8"), collapse = "")
  if (!startsWith(trimws(txt), "[")) next          # 404 "Brak danych"
  js <- fromJSON(txt, simplifyVector = FALSE)
  for (t in js) {
    r <- list(data = as.Date(t$effectiveDate), tabela = t$no)
    for (q in t$rates) if (q$code %in% WALUTY) r[[q$code]] <- q$mid
    wiersze[[length(wiersze) + 1]] <- r
  }
}
aapi <- do.call(rbind, lapply(wiersze, function(r) {
  d <- data.frame(data = r$data, tabela = r$tabela, stringsAsFactors = FALSE)
  for (w in WALUTY) d[[w]] <- if (is.null(r[[w]])) NA_real_ else r[[w]]
  d
}))
for (w in WALUTY) if (is.null(a2001[[w]])) a2001[[w]] <- NA_real_
kd <- rbind(a2001[, c("data", "tabela", WALUTY)], aapi[, c("data", "tabela", WALUTY)])
kd <- kd[!duplicated(kd$data), ]; kd <- kd[order(kd$data), ]
zapisz(transform(kd, data = format(data)), "kursy_dzienne.csv", 6)

# CNY z tabeli B (do 2007-12-31; w tabeli A od 2008-01-02)
b <- suppressMessages(read_excel(file.path(S, "nbp", "archiwum_tab_b_1999_2011.xls"), col_names = FALSE, col_types = "text"))
kol <- which(trimws(unlist(b[3, ])) == "1 CNY")[1]
cb <- data.frame(data = suppressWarnings(as.Date(as.numeric(b[[1]][-(1:3)]), origin = "1899-12-30")),
                 CNY_tabB = suppressWarnings(as.numeric(b[[kol]][-(1:3)])))
cb <- cb[!is.na(cb$data) & !is.na(cb$CNY_tabB) & cb$data >= as.Date("2000-12-01") & cb$data <= as.Date("2007-12-31"), ]
zapisz(transform(cb, data = format(data)), "kursy_cny_tabela_b.csv", 6)

agreguj <- function(okres_f, nazwa) {
  g <- okres_f(kd$data); okresy <- unique(g)
  out <- data.frame(okres = okresy, stringsAsFactors = FALSE)
  for (w in WALUTY) {
    out[[paste0(w, "_sr")]] <- as.numeric(tapply(kd[[w]], g, srednia)[okresy])
    out[[paste0(w, "_kon")]] <- as.numeric(tapply(kd[[w]], g, ostatni)[okresy])
  }
  # CNY przed 2008: tabela B (srednia z notowan w okresie; koniec = ostatnie notowanie)
  gb <- okres_f(cb$data)
  przed <- out$okres < okres_f(as.Date("2008-01-01"))
  out$CNY_sr[przed] <- as.numeric(tapply(cb$CNY_tabB, gb, srednia)[out$okres[przed]])
  out$CNY_kon[przed] <- as.numeric(tapply(cb$CNY_tabB, gb, ostatni)[out$okres[przed]])
  out$CNY_zrodlo <- ifelse(przed, "NBP tabela B", "NBP tabela A")
  out$liczba_notowan_A <- as.integer(tapply(!is.na(kd$EUR), g, sum)[okresy])
  out$ostatni_dzien <- format(as.Date(tapply(kd$data, g, max)[okresy]))
  out$ostatnia_tabela <- as.character(tapply(kd$tabela, g, ostatni)[okresy])
  names(out)[1] <- nazwa
  out
}
km <- agreguj(miesiac, "miesiac"); km <- km[km$miesiac >= "2001-01", ]
kq <- agreguj(kwartal, "kwartal"); kq <- kq[kq$kwartal >= "2001Q1", ]
km$okres_pelny <- c(rep(TRUE, nrow(km) - 1), FALSE)   # okres biezacy jest niepelny
kq$okres_pelny <- c(rep(TRUE, nrow(kq) - 1), FALSE)
zapisz(km, "kursy_miesieczne.csv", 6)
zapisz(kq, "kursy_kwartalne.csv", 6)

# ============================================================ stopy
fred <- function(sid) {
  d <- read.csv(file.path(S, "fred", paste0(sid, ".csv")), stringsAsFactors = FALSE)
  setNames(data.frame(as.Date(d[[1]]), suppressWarnings(as.numeric(d[[2]]))), c("data", sid))
}
dz <- Reduce(function(a, b) merge(a, b, by = "data", all = TRUE), lapply(c("DED6", "DED3", "DTB6", "DTB3"), fred))
sofr <- fromJSON(file.path(S, "nyfed", "sofr.json"))$refRates
dz <- merge(dz, data.frame(data = as.Date(sofr$effectiveDate), SOFR = sofr$percentRate), by = "data", all = TRUE)
sai <- fromJSON(file.path(S, "nyfed", "sofrai.json"))$refRates
dz <- merge(dz, data.frame(data = as.Date(sai$effectiveDate), SOFR_sr90d = sai$average90day,
                           SOFR_sr180d = sai$average180day, SOFR_indeks = sai$index), by = "data", all = TRUE)
dz <- dz[dz$data >= as.Date("2000-01-01"), ]; dz <- dz[order(dz$data), ]
wy <- dz[rowSums(!is.na(dz[, -1])) > 0, ]
wy$data <- format(wy$data); zapisz(wy, "stopy_dzienne.csv", 5)

gm <- miesiac(dz$data); mm <- unique(gm)
agg <- function(k, f) as.numeric(tapply(dz[[k]], gm, f)[mm])
sm <- data.frame(miesiac = mm,
                 DED6_sr = agg("DED6", srednia), DED3_sr = agg("DED3", srednia),
                 DED6_kon = agg("DED6", ostatni), DED3_kon = agg("DED3", ostatni),
                 TB6_sr = agg("DTB6", srednia), TB6_kon = agg("DTB6", ostatni), TB3_kon = agg("DTB3", ostatni),
                 SOFR_sr = agg("SOFR", srednia), SOFR_sr180d_kon = agg("SOFR_sr180d", ostatni),
                 SOFR_sr90d_kon = agg("SOFR_sr90d", ostatni), stringsAsFactors = FALSE)
for (t in c("1M", "3M", "6M")) {
  e <- read.csv(file.path(S, "ebc", sprintf("FM_M_U2_EUR_RT_MM_EURIBOR%sD__HSTA.csv", t)), stringsAsFactors = FALSE)
  sm <- merge(sm, setNames(data.frame(e$TIME_PERIOD, as.numeric(e$OBS_VALUE)), c("miesiac", paste0("EURIBOR", t, "_sr"))),
              by = "miesiac", all = TRUE)
}
snb <- read.csv(file.path(S, "snb", "zimoma.csv"), sep = ";", skip = 3, stringsAsFactors = FALSE)
for (p in list(c("3M1", "LIBOR3M_USD_kon"), c("3M0", "LIBOR3M_CHF_kon"), c("3M4", "LIBOR3M_EUR_kon"),
               c("SARON", "SARON_kon"), c("EURIBOR", "EURIBOR3M_SNB_kon"))) {
  s <- snb[snb$D0 == p[1], ]
  sm <- merge(sm, setNames(data.frame(s$Date, as.numeric(s$Value)), c("miesiac", p[2])), by = "miesiac", all = TRUE)
}
sm <- sm[sm$miesiac >= "2000-07" & sm$miesiac <= km$miesiac[nrow(km)], ]
sm <- sm[order(sm$miesiac), ]
lag1 <- function(x) c(NA, x[-length(x)])
M <- sm$miesiac
okno <- M >= OKNO_PREMII[1] & M <= OKNO_PREMII[2]
premia <- median(sm$DED6_sr[okno] - sm$DED3_sr[okno])
l3 <- (sm$LIBOR3M_USD_kon + lag1(sm$LIBOR3M_USD_kon)) / 2
sm$LIBOR3M_USD_sr_przybl <- l3
z <- rep(NA_real_, nrow(sm)); zr <- rep("", nrow(sm))
mA <- !is.na(sm$DED6_sr) & M <= KONIEC_A
z[mA] <- l3[mA] + (sm$DED6_sr[mA] - sm$DED3_sr[mA]); zr[mA] <- "A: LIBOR3M SNB + (DED6-DED3)"
mB <- M > KONIEC_A & M <= KONIEC_B
z[mB] <- l3[mB] + premia; zr[mB] <- "B: LIBOR3M SNB + premia stala"
mC <- M > KONIEC_B
z[mC] <- sm$SOFR_sr[mC] + ISDA_USD6M; zr[mC] <- "C: SOFR + 0,42826"
sm$USD6M_zamiennik <- z; sm$USD6M_zamiennik_zrodlo <- zr
syn <- z; mS <- M > KONIEC_B & M <= KONIEC_SYNT
syn[mS] <- l3[mS] + premia; syn[M > KONIEC_SYNT] <- NA
sm$USD6M_syntetyczny <- syn
sm$USD6M_DED6 <- ifelse(M <= KONIEC_A, sm$DED6_sr, NA)
sm$USD6M_TB6_plus_030 <- sm$TB6_sr + 0.30
c3 <- (sm$LIBOR3M_CHF_kon + lag1(sm$LIBOR3M_CHF_kon)) / 2
sa <- (sm$SARON_kon + lag1(sm$SARON_kon)) / 2
sm$LIBOR3M_CHF_sr_przybl <- c3
sm$CHF3M_zamiennik <- ifelse(M <= KONIEC_LIBOR_CHF, c3, sa - ISDA_CHF3M)
sm$EURIBOR3M_SNB_sr_przybl <- (sm$EURIBOR3M_SNB_kon + lag1(sm$EURIBOR3M_SNB_kon)) / 2
zapisz(sm, "stopy_miesieczne.csv", 5)

num <- names(sm)[sapply(sm, is.numeric)]
kolq <- num[grepl("_sr$|_przybl$", num) | startsWith(num, "USD6M") | startsWith(num, "CHF3M")]
gq <- m2q(M); qq <- unique(gq)
sq <- data.frame(kwartal = qq, stringsAsFactors = FALSE)
for (k in kolq) sq[[k]] <- as.numeric(tapply(sm[[k]], gq, srednia)[qq])
sq$USD6M_zamiennik_zrodlo <- as.character(tapply(zr, gq, function(v) paste(sort(unique(substr(v[v != ""], 1, 1))), collapse = "+"))[qq])
sq <- sq[sq$kwartal >= "2001Q1", ]
zapisz(sq, "stopy_kwartalne.csv", 5)

L <- sm$LIBOR3M_USD_kon
kt <- data.frame(miesiac = M, LIBOR3M_USD_SNB = L, DED3_kon_minus_LIBOR = sm$DED3_kon - L,
                 TB3_kon_plus_030_minus_LIBOR = sm$TB3_kon + 0.30 - L,
                 TB6_kon_plus_030_minus_LIBOR3M = sm$TB6_kon + 0.30 - L,
                 DED6_minus_DED3_sr = sm$DED6_sr - sm$DED3_sr, SNB_EURIBOR3M_kon = sm$EURIBOR3M_SNB_kon)
zapisz(kt[!is.na(L), ], "kontrole_stop.csv", 4)

cat(sprintf("premia 6M-3M (odcinek B): %.4f pp\n", premia))
cat(sprintf("kursy: %d dni, %s - %s; brakujace notowania: %s\n", nrow(kd), min(kd$data), max(kd$data),
            paste(sprintf("%s=%d", WALUTY, colSums(is.na(kd[, WALUTY]))), collapse = " ")))
