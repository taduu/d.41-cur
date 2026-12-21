# 02_obligacje_SP.R - pakiet 1: D.41 od obligacji zagranicznych SP, seria po serii (dawniej pakiet1/skrypty/licz.py)
#
# Uzycie (z katalogu projektu):  Rscript excel_R/skrypty/02_obligacje_SP.R
#
# Czyta: pakiet1/dane_surowe/mf/baza_transakcji_obligacje_zagraniczne.xls (operacje MF, Z1)
#        excel_R/wyniki_R/stopy_miesieczne.csv, kursy_dzienne.csv (z 01_kursy_stopy.R)
# Zapisuje do excel_R/wyniki_R/ (kwoty w mln jednostek waluty; przeliczenie na zl robi skoroszyt):
#   p1_serie.csv                  143 serie: waluta, typ, kupon, stopa bazowa, marza, kupony w roku
#   p1_serie_kwartalne.csv        kazda seria: D.41 w walucie (wynik i metoda N x y), stan na koniec i sredni
#   p1_kwartalne_waluty.csv       sumy wg waluty: D.41 (razem, stale, zmienne, Brady, metoda N x y), stan
#   p1_stan_miesieczny.csv        stan nominalny na koniec miesiaca wg waluty (do kontroli z tabela MF)
#   p1_kasa.csv                   przeplywy kasowe z bazy (kupony, dyskonto, odkupy), rocznie, wg waluty
#   p1_test_konwencji_rentownosci.csv, p1_test_dyskonta.csv   jednorazowe testy z planu (krok 1.1)
#
# Metoda (pakiet1/zalozenia.md):
#   stalokuponowe - metoda efektywnej stopy: kazda transza ma wlasna rentownosc y; D.41 w okresie =
#                   nominal x (kupon x dni / dni_w_roku + zmiana ceny czystej przy y / 100);
#   zmiennokuponowe - nominal x (stopa bazowa z miesiaca resetu + marza) / dni_w_roku, dziennie,
#                   plus liniowa amortyzacja dyskonta z emisji;
#   Brady - nominal x stopa kuponu z aneksow MF (tablica BRADY ponizej).
# Pakiety: readxl.

suppressPackageStartupMessages(library(readxl))
a <- commandArgs(trailingOnly = TRUE)
ROOT <- if (length(a) >= 1) a[1] else "."
W <- file.path(ROOT, "excel_R", "wyniki_R")
POCZ <- as.Date("2001-01-01"); KON <- as.Date("2026-12-31"); KON1 <- KON + 1
DNI <- seq(POCZ, KON, by = "day"); ND <- length(DNI)
DNI_W_ROKU <- ifelse(as.integer(format(DNI, "%Y")) %% 4 == 0, 366, 365)   # lata 2001-2026: przestepny co 4
KWD <- paste0(format(DNI, "%Y"), "Q", (as.integer(format(DNI, "%m")) - 1) %/% 3 + 1)
QQ <- unique(KWD)
ix <- function(d) as.integer(d - POCZ) + 1L

# Brady: aneksy MF do raportu rocznego 2005-2012, tab. "Polskie obligacje Brady'ego"
BRADY <- data.frame(isin = c("XS0053583299", "XS0053632765", "XS0053613112", "XS0053605951"),
                    rodzaj = c("Par", "RSTA", "PDI", "DCB"), stopa = c(4.00, 4.75, 6.00, 6.00))
BAZY <- c("EUR_3" = "EURIBOR3M_sr", "USD_6" = "USD6M_zamiennik", "USD_3" = "LIBOR3M_USD_sr_przybl", "CHF_3" = "CHF3M_zamiennik")
DEM_EUR <- 1.95583

zapisz <- function(df, nazwa, cyfry = 6) {
  for (k in names(df)) {
    if (inherits(df[[k]], "Date")) df[[k]] <- format(df[[k]])
    if (is.numeric(df[[k]])) df[[k]] <- ifelse(is.na(df[[k]]), "", formatC(df[[k]], format = "f", digits = cyfry))
  }
  q <- which(sapply(df, function(k) is.character(k) && any(grepl(",", k))))
  write.csv(df, file.path(W, nazwa), row.names = FALSE, na = "", quote = if (length(q)) q else FALSE)
}
minus_mies <- function(d, n) {           # d - n miesiecy, dzien przyciety do konca miesiaca (jak pandas DateOffset)
  y <- as.integer(format(d, "%Y")); m <- as.integer(format(d, "%m")) - n; dd <- as.integer(format(d, "%d"))
  y <- y + (m - 1) %/% 12; m <- (m - 1) %% 12 + 1
  ost <- as.integer(format(as.Date(sprintf("%04d-%02d-01", y + (m == 12), m %% 12 + 1)) - 1, "%d"))
  as.Date(sprintf("%04d-%02d-%02d", y, m, pmin(dd, ost)))
}
daty_kuponow <- function(wykup, f, od, do) {  # od daty wykupu wstecz co 12/f miesiecy
  d <- as.Date(character()); k <- 0
  repeat {
    t <- minus_mies(wykup, k * 12 %/% f)
    if (t < minus_mies(od, 12)) break
    if (t <= do) d <- c(d, t)
    k <- k + 1
  }
  sort(d)
}

# ------------------------------------------------------------------ baza operacji (Z1)
b <- suppressMessages(read_excel(file.path(ROOT, "pakiet1", "dane_surowe", "mf", "baza_transakcji_obligacje_zagraniczne.xls"),
                                 sheet = "Operacje_Operations", col_types = "text"))
names(b) <- c("id", "data_transakcji", "data_rozliczenia", "typ_transakcji", "typ_operacji", "lata",
              "oprocentowanie", "wykup", "waluta", "isin", "kupon", "popyt", "kwota", "cena", "rentownosc")
b <- as.data.frame(b, stringsAsFactors = FALSE)
b <- b[!is.na(b$data_rozliczenia), ]
xd <- function(v) as.Date(as.numeric(v), origin = "1899-12-30")
b$data_rozliczenia <- xd(b$data_rozliczenia); b$wykup <- xd(b$wykup)
for (k in c("kwota", "cena", "rentownosc")) b[[k]] <- suppressWarnings(as.numeric(b[[k]]))
b$isin <- gsub(" ", "", b$isin)
b$seria <- paste(b$waluta, format(b$wykup), b$isin, sep = "_")
b$rent_pct <- b$rentownosc * 100

serie <- do.call(rbind, lapply(unique(b$seria), function(s) {
  g <- b[b$seria == s, ]; g0 <- g[1, ]; sp <- g[g$kwota > 0, ]
  typ <- "stale"; stopa <- NA; baza <- NA; marza <- NA; mies <- NA
  if (g0$isin %in% BRADY$isin) { typ <- "Brady"; stopa <- BRADY$stopa[BRADY$isin == g0$isin] }
  else if (g0$oprocentowanie == "Z") {
    m <- regmatches(gsub("ML", "M L", g0$kupon), regexec("^\\s*(\\d)M\\s*(L|EURIBOR)\\s*\\+\\s*([0-9,\\.]+)%", gsub("ML", "M L", g0$kupon)))[[1]]
    mies <- as.integer(m[2]); marza <- as.numeric(sub(",", ".", m[4])); typ <- "zmienne"
    baza <- BAZY[[paste(g0$waluta, mies, sep = "_")]]
  }
  kup <- suppressWarnings(as.numeric(sub(",", ".", sub("%", "", g0$kupon))))
  if (!grepl("%", g0$kupon)) kup <- kup * 100
  data.frame(seria = s, isin = g0$isin, waluta = g0$waluta, wykup = g0$wykup, typ = typ, kupon_pct = kup,
             brady = if (typ == "Brady") BRADY$rodzaj[BRADY$isin == g0$isin] else "", stopa_brady = stopa,
             baza = baza, marza = marza, okres_kuponu_mies = mies, pierwsza_emisja = min(sp$data_rozliczenia),
             nominal_sprzedany = sum(sp$kwota), cena_min = min(sp$cena), liczba_operacji = nrow(g), stringsAsFactors = FALSE)
}))
# kupony w roku: Brady 2; zmienne 12/okres; USD (Yankee) i JPY Samurai (ISIN JP...) 2; pozostale 1
serie$kupony_w_roku <- ifelse(serie$typ == "Brady", 2, ifelse(serie$typ == "zmienne", 12 %/% serie$okres_kuponu_mies,
                        ifelse(serie$waluta == "USD" | (serie$waluta == "JPY" & startsWith(serie$isin, "JP")), 2, 1)))

st <- read.csv(file.path(W, "stopy_miesieczne.csv"), stringsAsFactors = FALSE)
stopa_mies <- function(d, baza) st[[baza]][match(format(d, "%Y-%m"), st$miesiac)]

# ------------------------------------------------------------------ rachunek dzienny: nominal N i N x stopa
N <- list(); NY <- list(); AM <- list()
for (i in seq_len(nrow(serie))) {
  r <- serie[i, ]; s <- r$seria
  g <- b[b$seria == s, ]; g <- g[order(g$data_rozliczenia), ]
  zd <- data.frame(d = c(g$data_rozliczenia, r$wykup), kw = c(g$kwota, NA), y = c(g$rent_pct, NA))
  n <- numeric(ND); ny <- numeric(ND); cn <- 0; cy <- 0
  for (j in seq_len(nrow(zd))) {
    kw <- zd$kw[j]
    if (is.na(kw)) { cn <- 0; cy <- 0 }
    else if (kw > 0) { if (r$typ == "stale") cy <- cy + kw * zd$y[j]; cn <- cn + kw }
    else { if (cn > 0) cy <- cy * (cn + kw) / cn; cn <- cn + kw; if (abs(cn) < 1e-6) { cn <- 0; cy <- 0 } }
    od <- max(zd$d[j], POCZ); do <- min(if (j < nrow(zd)) zd$d[j + 1] else KON1, KON1)
    if (do > od) { n[ix(od):(ix(do) - 1)] <- cn; ny[ix(od):(ix(do) - 1)] <- cy }
  }
  am <- numeric(ND)
  if (r$typ == "Brady") ny <- n * r$stopa_brady
  if (r$typ == "zmienne") {
    kdat <- daty_kuponow(r$wykup, r$kupony_w_roku, r$pierwsza_emisja, r$wykup)
    sto <- rep(NA_real_, ND)
    for (j in seq_len(length(kdat) - 1)) {
      t0 <- kdat[j]; t1 <- kdat[j + 1]
      if (t1 <= POCZ) next
      od <- max(t0, POCZ); do <- min(t1, KON1)
      if (do > od) sto[ix(od):(ix(do) - 1)] <- stopa_mies(t0, r$baza) + r$marza
    }
    sto[is.na(sto)] <- 0
    ny <- n * sto
    # dyskonto / premia z emisji ponizej / powyzej 100: amortyzacja liniowa do wykupu
    sp <- g[g$kwota > 0, ]
    for (j in seq_len(nrow(sp))) {
      lat <- as.numeric(r$wykup - sp$data_rozliczenia[j]) / 365.25
      od <- max(sp$data_rozliczenia[j], POCZ); do <- min(r$wykup, KON1)
      if (do > od) am[ix(od):(ix(do) - 1)] <- am[ix(od):(ix(do) - 1)] + sp$kwota[j] * (100 - sp$cena[j]) / lat
    }
    sprz <- cummax(ifelse(n > 0, n, 0))          # odkupy zmniejszaja amortyzacje proporcjonalnie
    am <- ifelse(n > 0, am * n / ifelse(sprz > 0, sprz, 1), 0)
  }
  N[[s]] <- n; NY[[s]] <- ny; AM[[s]] <- am
}
sumq <- function(v) as.numeric(tapply(v, KWD, sum)[QQ])
lastq <- function(v) as.numeric(tapply(v, KWD, function(x) x[length(x)])[QQ])
meanq <- function(v) as.numeric(tapply(v, KWD, mean)[QQ])

# ------------------------------------------------------------------ cena czysta obligacji stalokuponowej
cena_czysta <- function(rozl, wykup, c, y, f) {
  kd <- daty_kuponow(wykup, f, minus_mies(rozl, 12), wykup)
  nast <- kd[kd > rozl]; pop <- kd[kd <= rozl]
  pop <- if (length(pop)) max(pop) else minus_mies(nast[1], 12 %/% f)
  u <- as.numeric(rozl - pop) / as.numeric(nast[1] - pop)
  v <- 1 / (1 + y / 100 / f); k <- seq_along(nast) - 1
  sum(c / f * v^(k + 1 - u)) + 100 * v^(length(nast) - u) - c / f * u
}

# ------------------------------------------------------------------ stalokuponowe: metoda efektywnej stopy
POCZ_KW <- seq(POCZ, as.Date("2027-01-01"), by = "3 months")
d41_efektywna <- function(r) {
  g <- b[b$seria == r$seria, ]; g <- g[order(g$data_rozliczenia), ]
  f <- r$kupony_w_roku; c <- r$kupon_pct
  trs <- g[g$kwota > 0, c("data_rozliczenia", "kwota", "rent_pct")]
  gr <- sort(unique(c(g$data_rozliczenia, r$wykup, POCZ_KW)))
  gr <- gr[gr >= POCZ & gr <= KON1]
  cache <- new.env()
  P <- function(u, y) {
    if (u >= r$wykup) return(100)
    k <- paste(u, y)
    if (is.null(cache[[k]])) cache[[k]] <- cena_czysta(u, r$wykup, c, y, f)
    cache[[k]]
  }
  wynik <- setNames(numeric(length(QQ)), QQ)
  for (j in seq_len(length(gr) - 1)) {
    u0 <- gr[j]; u1 <- gr[j + 1]
    if (u0 >= r$wykup) break
    n_ <- if (u0 <= KON) N[[r$seria]][ix(u0)] else 0
    if (n_ <= 0) next
    t <- trs[trs$data_rozliczenia <= u0, ]
    dni <- as.numeric(u1 - u0); rok <- if (as.integer(format(u0, "%Y")) %% 4 == 0) 366 else 365
    v <- 0
    for (k in seq_len(nrow(t)))
      v <- v + t$kwota[k] * n_ / sum(t$kwota) * (c / 100 * dni / rok + (P(u1, t$rent_pct[k]) - P(u0, t$rent_pct[k])) / 100)
    q <- KWD[ix(u0)]; wynik[q] <- wynik[q] + v
  }
  wynik
}

# ------------------------------------------------------------------ wyniki wg serii
dl <- list()
for (i in seq_len(nrow(serie))) {
  r <- serie[i, ]; s <- r$seria
  nxy <- sumq((NY[[s]] + AM[[s]]) / 100 / DNI_W_ROKU)
  d41 <- if (r$typ == "stale") as.numeric(d41_efektywna(r)) else nxy
  t <- data.frame(kwartal = QQ, d41_waluta = d41, d41_metoda_N_x_y = nxy, stan_koniec = lastq(N[[s]]),
                  stan_sredni = meanq(N[[s]]), seria = s, stringsAsFactors = FALSE)
  dl[[s]] <- t[rowSums(abs(t[, 2:5])) > 0, ]
}
dl <- do.call(rbind, dl); rownames(dl) <- NULL
dl$stopa_impl_pct <- ifelse(dl$stan_sredni > 0, dl$d41_waluta * 4 / dl$stan_sredni * 100, NA)
dl$waluta <- serie$waluta[match(dl$seria, serie$seria)]; dl$typ <- serie$typ[match(dl$seria, serie$seria)]
zapisz(dl, "p1_serie_kwartalne.csv")
zapisz(serie, "p1_serie.csv")

WAL <- sort(unique(serie$waluta))
agr <- function(kol, war = rep(TRUE, nrow(dl))) {
  sapply(WAL, function(w) { x <- dl[war & dl$waluta == w, ]; v <- tapply(x[[kol]], x$kwartal, sum)[QQ]; ifelse(is.na(v), 0, v) })
}
out <- data.frame(kwartal = QQ)
for (p in list(list("d41_", "d41_waluta", TRUE), list("d41_stale_", "d41_waluta", dl$typ == "stale"),
               list("d41_zmienne_", "d41_waluta", dl$typ == "zmienne"), list("d41_Brady_", "d41_waluta", dl$typ == "Brady"),
               list("d41_NxY_", "d41_metoda_N_x_y", TRUE), list("stan_kon_", "stan_koniec", TRUE),
               list("stan_sr_", "stan_sredni", TRUE))) {
  m <- agr(p[[2]], if (isTRUE(p[[3]])) rep(TRUE, nrow(dl)) else p[[3]])
  for (w in WAL) out[[paste0(p[[1]], w)]] <- m[, w]
}
zapisz(out, "p1_kwartalne_waluty.csv")

# stan nominalny na koniec miesiaca wg waluty (zmienne osobno) - do kontroli z tabela MF w skoroszycie
MD <- format(DNI, "%Y-%m"); MM <- unique(MD); ostd <- !duplicated(MD, fromLast = TRUE)
sm <- data.frame(miesiac = MM)
for (w in WAL) sm[[paste0("stan_", w)]] <- Reduce(`+`, lapply(serie$seria[serie$waluta == w], function(s) N[[s]][ostd]))
for (w in c("EUR", "USD", "CHF")) {
  zs <- serie$seria[serie$waluta == w & serie$typ != "stale"]
  sm[[paste0("stan_zmienne_", w)]] <- if (length(zs)) Reduce(`+`, lapply(zs, function(s) N[[s]][ostd])) else 0
}
zapisz(sm, "p1_stan_miesieczny.csv", 3)

# ------------------------------------------------------------------ test 1: konwencja rentownosci (plan 1.1)
tr <- list()
for (j in which(b$kwota > 0 & !is.na(b$rentownosc))) {
  o <- b[j, ]; r <- serie[serie$seria == o$seria, ]
  if (r$typ != "stale" || is.na(o$cena)) next
  p1 <- cena_czysta(o$data_rozliczenia, r$wykup, r$kupon_pct, o$rent_pct, 1)
  p2 <- cena_czysta(o$data_rozliczenia, r$wykup, r$kupon_pct, o$rent_pct, 2)
  tr[[length(tr) + 1]] <- data.frame(seria = o$seria, data = o$data_rozliczenia, waluta = r$waluta,
    kupony_w_roku = r$kupony_w_roku, kupon = r$kupon_pct, cena = o$cena, rentownosc = o$rent_pct,
    cena_przy_y_roczna = p1, cena_przy_y_polroczna = p2, blad_roczna = p1 - o$cena, blad_polroczna = p2 - o$cena,
    rent_minus_kupon_pb = (o$rent_pct - r$kupon_pct) * 100)
}
tr <- do.call(rbind, tr)
tr$konwencja_zgodna_z_cena <- ifelse(abs(tr$blad_roczna) < abs(tr$blad_polroczna), "roczna", "polroczna")
zapisz(tr, "p1_test_konwencji_rentownosci.csv", 4)

# test 2: dyskonto - metoda efektywnej stopy wobec N x y, wg serii
x <- dl[dl$typ == "stale", ]
td <- aggregate(cbind(d41_waluta, d41_metoda_N_x_y) ~ seria, x, sum)
td$waluta <- serie$waluta[match(td$seria, serie$seria)]; td$cena_min <- serie$cena_min[match(td$seria, serie$seria)]
td$roznica_pct <- (td$d41_waluta / td$d41_metoda_N_x_y - 1) * 100
zapisz(td[order(td$cena_min), ], "p1_test_dyskonta.csv", 4)

# ------------------------------------------------------------------ kasa: kupony, dyskonto przy wykupie, odkupy
kd <- read.csv(file.path(W, "kursy_dzienne.csv"), stringsAsFactors = FALSE)
kd$data <- as.Date(kd$data); kd$DEM <- kd$EUR / DEM_EUR
kurs_dnia <- function(d, w) { v <- kd[[w]][findInterval(as.numeric(d), as.numeric(kd$data))]; v }  # ostatnia tabela przed dniem
Nd <- function(s, d) if (d >= POCZ && d <= KON) N[[s]][ix(d)] else 0
kasa <- list(); dodaj <- function(...) kasa[[length(kasa) + 1]] <<- data.frame(..., stringsAsFactors = FALSE)
for (i in seq_len(nrow(serie))) {
  r <- serie[i, ]; s <- r$seria; f <- r$kupony_w_roku
  kdat <- daty_kuponow(r$wykup, f, r$pierwsza_emisja, r$wykup)
  for (j in seq_len(length(kdat) - 1)) {
    t0 <- kdat[j]; t1 <- kdat[j + 1]
    if (t1 < POCZ || t1 > KON) next
    n_ <- Nd(s, t1 - 1); if (n_ <= 0) next
    kup <- if (r$typ == "zmienne") n_ * (stopa_mies(t0, r$baza) + r$marza) / 100 * as.numeric(t1 - t0) / 360
           else if (r$typ == "Brady") n_ * r$stopa_brady / 100 / f else n_ * r$kupon_pct / 100 / f
    dodaj(seria = s, data = t1, waluta = r$waluta, rodzaj = "kupon", kwota_waluta = kup)
  }
  g <- b[b$seria == s, ]
  if (r$wykup >= POCZ && r$wykup <= KON && r$typ != "Brady") {   # dyskonto netto wyplacane przy wykupie
    sp <- g[g$kwota > 0, ]; cs <- sum(sp$kwota * sp$cena) / sum(sp$kwota)
    dodaj(seria = s, data = r$wykup, waluta = r$waluta, rodzaj = "dyskonto_netto_przy_wykupie",
          kwota_waluta = Nd(s, r$wykup - 1) * (100 - cs) / 100)
  }
  for (j in which(g$kwota < 0 & !is.na(g$cena))) {          # odsetki narosle przy odkupie przed terminem
    d <- g$data_rozliczenia[j]
    if (d < POCZ || d > KON || d >= r$wykup) next
    pop <- kdat[kdat <= d]; nast <- kdat[kdat > d]
    if (!length(pop) || !length(nast)) next
    pop <- max(pop); nast <- min(nast)
    kr <- if (r$typ == "zmienne") (stopa_mies(pop, r$baza) + r$marza) * as.numeric(d - pop) / 360
          else (if (r$typ == "Brady") r$stopa_brady else r$kupon_pct) / f * as.numeric(d - pop) / as.numeric(nast - pop)
    dodaj(seria = s, data = d, waluta = r$waluta, rodzaj = "odsetki_narosle_przy_odkupie", kwota_waluta = -g$kwota[j] * kr / 100)
  }
  for (j in which(g$kwota < 0 & !is.na(g$cena) & g$cena > 100)) {   # premia przy odkupie
    d <- g$data_rozliczenia[j]
    if (d >= POCZ && d <= KON)
      dodaj(seria = s, data = d, waluta = r$waluta, rodzaj = "premia_przy_odkupie", kwota_waluta = -g$kwota[j] * (g$cena[j] - 100) / 100)
  }
}
kasa <- do.call(rbind, kasa)
kasa$kurs <- mapply(kurs_dnia, kasa$data, kasa$waluta)
kasa$mln_zl <- kasa$kwota_waluta * kasa$kurs
kasa$rok <- as.integer(format(kasa$data, "%Y"))
ka <- aggregate(cbind(kwota_waluta, mln_zl) ~ rok + waluta + rodzaj, kasa, function(x) sum(x, na.rm = TRUE), na.action = na.pass)
zapisz(ka[order(ka$rok, ka$waluta, ka$rodzaj), ], "p1_kasa.csv", 3)

cat(sprintf("serie: %d (%s); kwartaly %s-%s\n", nrow(serie), paste(names(table(serie$typ)), table(serie$typ), collapse = ", "),
            QQ[1], QQ[length(QQ)]))
