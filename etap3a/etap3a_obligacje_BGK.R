# etap3a_obligacje_BGK.R - etap 3a: D.41 od obligacji BGK na rzecz funduszy (KFD, FPC, FP, FWSZ) w walutach obcych,
# kwartalnie, w walutach i w zl
#
# Uzycie:
#   Rscript etap3a_obligacje_BGK.R  BAZA_BGK.xlsx  KURSY_STOPY.xlsx  [WYNIK.xlsx]
# np.
#   Rscript etap3a_obligacje_BGK.R "Baza obligacji 2.xlsx" kursy_stopy.xlsx etap3a_wynik.xlsx
#
# Wejscie:
#   1. Baza obligacji BGK (pierwszy arkusz, naglowki w 1. wierszu): seria, data emisji, data wykupu, ISIN, typ transakcji
#      (fundusz: KFD, FPC, FP, FWSZ, wlasne), typ operacji (S sprzedaz / O odkup), lata, oprocentowanie, kupon, waluta,
#      wartosc emisji (w jednostkach waluty), cena, rentownosc. Kupon, cena i rentownosc jako ulamek (0,0175 = 1,75%)
#      albo tekst z procentem ("99,810%").
#      Skrypt bierze tylko emisje w walutach obcych (bez PLN) i pomija emisje na potrzeby wlasne BGK ("wlasne").
#   2. Skoroszyt kursow z etapu 1 (zakladka Kursy: data, EUR, USD, JPY, ... - kurs sredni NBP za 1 jednostke).
#      Zakladka Stopy nie jest potrzebna (wszystkie emisje maja staly kupon).
#   3. Obligacja BGK na rzecz KFD z 2006 r. (200 mln EUR, poza baza) - tablica KFD_2006 ponizej, z raportow NIK:
#      NIK, KFD 2012 (s. 23 pliku): "z 2006 r. na kwote 200 mln EUR" - obligacja 10-letnia;
#      NIK, KFD 2013 (s. 22 pliku): "wykupu 1/4 kwoty 10-letnich obligacji BGK (wyemitowanych w 2006 r. na kwote 200,0 mln EUR)".
#      Zalozenia: emisja 1 VII 2006, wykup w 4 rownych ratach 1 VII 2013-2016; kupon nieznany - srednia stopa 10-letnia
#      strefy euro (EBC) z 2006 r. 3,8387% + 0,2 pp = 4,0387%. Obligacja byla zabezpieczona swapem; przeplywy swapu
#      to F.7, nie D.41, wiec liczy sie tylko kupon obligacji.
#
# Wynik (jeden plik .xlsx):
#   kwartalnie_zl       D.41 wg waluty i wg funduszu w mln zl (kurs sredni kwartalu), stan na koniec kwartalu w mln zl
#   kwartalnie_waluty   D.41 i stan w mln jednostek waluty
#   rocznie_zl          sumy roczne D.41, mln zl
#   serie_kwartalnie    kazda seria: D.41 w walucie, stan na koniec i sredni, stopa implikowana
#   serie               lista serii; transze (emisja i dosprzedaze) z wlasna rentownoscia
#
# Metoda jak w etapie 1 (metoda efektywnej stopy): kazda transza ma wlasna rentownosc y; D.41 w okresie =
# nominal x (kupon x dni / dni w roku + zmiana ceny czystej przy rentownosci y / 100). Dyskonto dosprzedazy
# (np. EUR1136 po cenie 70,4) rozklada sie na okres do wykupu. Kupony: USD i JPY polroczne, pozostale roczne.
# Pakiety R: readxl, openxlsx.

suppressPackageStartupMessages({ library(readxl); library(openxlsx) })
a <- commandArgs(trailingOnly = TRUE)
if (length(a) < 2) a <- c(intersect(c("Baza obligacji 2.xlsx", "baza_obligacji_BGK.xlsx"), list.files())[1], "kursy_stopy_wzor.xlsx", "etap3a_wynik.xlsx")  # bez argumentow: pliki z biezacego folderu
if (is.na(a[1])) stop("Brak pliku bazy BGK w folderze (Baza obligacji 2.xlsx albo baza_obligacji_BGK.xlsx)")
PLIK_BAZA <- a[1]; PLIK_KS <- a[2]; PLIK_WYNIK <- if (length(a) >= 3) a[3] else "etap3a_wynik.xlsx"

# ------------------------------------------------------------------ ustawienia
POCZ <- as.Date("2006-01-01")        # poczatek rachunku
KON <- as.Date("2026-12-31")         # koniec rachunku (ostatni dzien ostatniego kwartalu)
POMIN_FUNDUSZ <- c("własne", "wlasne")
KFD_2006 <- data.frame(seria = paste0("KFD_EUR_2006_rata", 1:4), isin = paste0("KFD_EUR_2006_rata", 1:4), fundusz = "KFD",
                       waluta = "EUR", data = as.Date("2006-07-01"), wykup = as.Date(paste0(2013:2016, "-07-01")),
                       kwota = 50, cena = 100, kupon_pct = 4.0387, rent_pct = 4.0387,
                       zrodlo = "NIK KFD 2012 s. 23, NIK KFD 2013 s. 22; kupon szacowany", stringsAsFactors = FALSE)

KON1 <- KON + 1
DNI <- seq(POCZ, KON, by = "day"); ND <- length(DNI)
ROK_D <- as.integer(format(DNI, "%Y"))
DNI_W_ROKU <- ifelse((ROK_D %% 4 == 0 & ROK_D %% 100 != 0) | ROK_D %% 400 == 0, 366, 365)
KWD <- paste0(format(DNI, "%Y"), "Q", (as.integer(format(DNI, "%m")) - 1) %/% 3 + 1)
QQ <- unique(KWD)
ix <- function(d) as.integer(d - POCZ) + 1L
jako_data <- function(v) {
  if (inherits(v, "Date")) return(v)
  if (inherits(v, "POSIXt")) return(as.Date(v))
  n <- suppressWarnings(as.numeric(v))
  out <- as.Date(ifelse(is.na(n), NA, n), origin = "1899-12-30")
  t <- is.na(n) & !is.na(v); out[t] <- as.Date(substr(v[t], 1, 10))
  out
}
procent <- function(v) {             # 0,0175 / "1,75%" / "99,810%" -> liczba w %
  t <- trimws(as.character(v)); p <- grepl("%", t)
  x <- suppressWarnings(as.numeric(sub(",", ".", sub("%", "", t))))
  ifelse(p, x, x * 100)
}
minus_mies <- function(d, n) {       # d - n miesiecy, dzien przyciety do konca miesiaca (wektorowo, bez tekstu)
  l <- as.POSIXlt(d); y <- l$year + 1900L; m <- l$mon + 1L - n; dd <- l$mday
  y <- y + (m - 1) %/% 12; m <- (m - 1) %% 12 + 1
  ost <- c(31L, 28L, 31L, 30L, 31L, 30L, 31L, 31L, 30L, 31L, 30L, 31L)[m] +
         (m == 2 & ((y %% 4 == 0 & y %% 100 != 0) | y %% 400 == 0))
  # dzien juliański 1. dnia miesiaca (algorytm "days from civil"), potem + dzien
  yy <- y - (m <= 2); era <- yy %/% 400; yoe <- yy - era * 400
  doy <- (153 * (m + ifelse(m > 2, -3, 9)) + 2) %/% 5
  doe <- yoe * 365 + yoe %/% 4 - yoe %/% 100 + doy
  as.Date(era * 146097 + doe - 719468 + pmin(dd, ost) - 1, origin = "1970-01-01")
}
daty_kuponow <- function(wykup, f, od, do) {   # od daty wykupu wstecz co 12/f miesiecy (wektorowo)
  krok <- 12 %/% f
  if (is.na(krok) || krok < 1) stop("zla liczba kuponow w roku: ", f)
  gr <- minus_mies(od, 12)
  lw <- as.POSIXlt(wykup); lg <- as.POSIXlt(gr)
  nm <- (lw$year - lg$year) * 12 + (lw$mon - lg$mon)
  t <- minus_mies(wykup, (0:max(0, nm %/% krok + 2)) * krok)
  sort(t[t >= gr & t <= do])
}

# ------------------------------------------------------------------ kursy
kd <- as.data.frame(read_excel(PLIK_KS, sheet = "Kursy", col_types = "text"))
kd$data <- jako_data(kd$data)
kd <- kd[!is.na(kd$data), ]; kd <- kd[order(kd$data), ]
kd$kw <- paste0(format(kd$data, "%Y"), "Q", (as.integer(format(kd$data, "%m")) - 1) %/% 3 + 1)

# ------------------------------------------------------------------ baza BGK
x <- as.data.frame(read_excel(PLIK_BAZA, sheet = 1, col_types = "text"))[, 1:13]
names(x) <- c("seria_bgk", "data", "wykup", "isin", "fundusz", "operacja", "lata", "oprocentowanie", "kupon", "waluta",
              "kwota", "cena", "rentownosc")
x <- x[!is.na(x$waluta) & x$waluta != "PLN" & !x$fundusz %in% POMIN_FUNDUSZ, ]
if (any(!grepl("^st", x$oprocentowanie))) stop("w bazie sa emisje walutowe o zmiennym kuponie - skrypt ich nie obsluguje")
x$data <- jako_data(x$data); x$wykup <- jako_data(x$wykup)
x$isin <- trimws(sub("/.*", "", x$isin))       # transze Reg S / 144A tej samej emisji: pierwszy ISIN
x$kwota <- as.numeric(x$kwota) / 1e6 * ifelse(x$operacja == "O", -1, 1)   # mln waluty, odkup ze znakiem minus
x$cena <- procent(x$cena); x$kupon_pct <- procent(x$kupon); x$rent_pct <- procent(x$rentownosc)
x$zrodlo <- "baza obligacji BGK"
b <- rbind(data.frame(seria = paste(x$waluta, format(x$wykup), x$isin, sep = "_"), x[, c("isin", "fundusz", "waluta", "data", "wykup", "kwota",
                      "cena", "kupon_pct", "rent_pct", "zrodlo")], stringsAsFactors = FALSE), KFD_2006)
b <- b[order(b$seria, b$data), ]

serie <- do.call(rbind, lapply(unique(b$seria), function(s) {
  g <- b[b$seria == s, ]; sp <- g[g$kwota > 0, ]
  data.frame(seria = s, isin = g$isin[1], fundusz = g$fundusz[1], waluta = g$waluta[1], wykup = g$wykup[1],
             kupon_pct = g$kupon_pct[1], pierwsza_emisja = min(sp$data), liczba_transz = nrow(sp),
             nominal = sum(g$kwota), zrodlo = g$zrodlo[1], stringsAsFactors = FALSE)
}))
serie$kupony_w_roku <- ifelse(serie$waluta %in% c("USD", "JPY"), 2, 1)

# ------------------------------------------------------------------ nominal dzienny
N <- list()
for (s in serie$seria) {
  g <- b[b$seria == s, ]; w <- serie$wykup[serie$seria == s]
  zd <- data.frame(d = c(g$data, w), kw = c(g$kwota, NA))
  n <- numeric(ND); cn <- 0
  for (j in seq_len(nrow(zd))) {
    cn <- if (is.na(zd$kw[j])) 0 else cn + zd$kw[j]
    od <- max(zd$d[j], POCZ); do <- min(if (j < nrow(zd)) zd$d[j + 1] else KON1, KON1)
    if (do > od) n[ix(od):(ix(do) - 1)] <- cn
  }
  N[[s]] <- n
}

# ------------------------------------------------------------------ metoda efektywnej stopy
cena_czysta <- function(rozl, wykup, c, y, f) {
  kd_ <- daty_kuponow(wykup, f, minus_mies(rozl, 12), wykup)
  nast <- kd_[kd_ > rozl]; pop <- kd_[kd_ <= rozl]
  pop <- if (length(pop)) max(pop) else minus_mies(nast[1], 12 %/% f)
  u <- as.numeric(rozl - pop) / as.numeric(nast[1] - pop)
  v <- 1 / (1 + y / 100 / f); k <- seq_along(nast) - 1
  sum(c / f * v^(k + 1 - u)) + 100 * v^(length(nast) - u) - c / f * u
}
POCZ_KW <- seq(POCZ, KON1, by = "3 months")
d41_efektywna <- function(r) {
  g <- b[b$seria == r$seria, ]
  f <- r$kupony_w_roku; c <- r$kupon_pct
  trs <- g[g$kwota > 0, c("data", "kwota", "rent_pct")]
  gr <- sort(unique(c(g$data, r$wykup, POCZ_KW))); gr <- gr[gr >= POCZ & gr <= KON1]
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
    t <- trs[trs$data <= u0, ]
    dni <- as.numeric(u1 - u0); rok <- DNI_W_ROKU[ix(u0)]
    v <- 0
    for (k in seq_len(nrow(t)))
      v <- v + t$kwota[k] * n_ / sum(t$kwota) * (c / 100 * dni / rok + (P(u1, t$rent_pct[k]) - P(u0, t$rent_pct[k])) / 100)
    q <- KWD[ix(u0)]; wynik[q] <- wynik[q] + v
  }
  wynik
}

# ------------------------------------------------------------------ wyniki
lastq <- function(v) as.numeric(tapply(v, KWD, function(x) x[length(x)])[QQ])
meanq <- function(v) as.numeric(tapply(v, KWD, mean)[QQ])
dl <- list()
for (i in seq_len(nrow(serie))) {
  if (i %% 20 == 0 || i == nrow(serie)) { cat(sprintf("seria %d z %d\n", i, nrow(serie))); flush.console() }
  r <- serie[i, ]; s <- r$seria
  t <- data.frame(kwartal = QQ, seria = s, d41_mln_waluty = as.numeric(d41_efektywna(r)),
                  stan_koniec_mln_waluty = lastq(N[[s]]), stan_sredni_mln_waluty = meanq(N[[s]]), stringsAsFactors = FALSE)
  dl[[s]] <- t[rowSums(abs(t[, 3:5])) > 0, ]
}
dl <- do.call(rbind, dl); rownames(dl) <- NULL
dl$stopa_impl_pct <- ifelse(dl$stan_sredni_mln_waluty > 0, dl$d41_mln_waluty * 4 / dl$stan_sredni_mln_waluty * 100, NA)
dl$waluta <- serie$waluta[match(dl$seria, serie$seria)]; dl$fundusz <- serie$fundusz[match(dl$seria, serie$seria)]

WAL <- sort(unique(serie$waluta)); FUN <- sort(unique(serie$fundusz))
kq <- data.frame(kwartal = QQ)
for (w in WAL) {
  if (!w %in% names(kd)) stop("zakladka Kursy: brak kolumny ", w)
  v <- suppressWarnings(as.numeric(kd[[w]]))
  kq[[paste0(w, "_sr")]] <- as.numeric(tapply(v, kd$kw, function(z) if (all(is.na(z))) NA else mean(z, na.rm = TRUE))[QQ])
  kq[[paste0(w, "_kon")]] <- as.numeric(tapply(v, kd$kw, function(z) { z <- z[!is.na(z)]; if (length(z)) z[length(z)] else NA })[QQ])
}
dl$kurs_sr <- mapply(function(q, w) kq[[paste0(w, "_sr")]][match(q, QQ)], dl$kwartal, dl$waluta)
dl$kurs_kon <- mapply(function(q, w) kq[[paste0(w, "_kon")]][match(q, QQ)], dl$kwartal, dl$waluta)
brak <- unique(paste(dl$waluta, dl$kwartal)[is.na(dl$kurs_sr) | is.na(dl$kurs_kon)])
if (length(brak)) stop("brak kursu: ", paste(brak, collapse = ", "))
dl$d41_mln_zl <- dl$d41_mln_waluty * dl$kurs_sr
dl$stan_koniec_mln_zl <- dl$stan_koniec_mln_waluty * dl$kurs_kon

suma <- function(kol, grupa, poziomy) {
  sapply(poziomy, function(p) { y <- dl[dl[[grupa]] == p, ]; v <- tapply(y[[kol]], y$kwartal, sum)[QQ]; ifelse(is.na(v), 0, v) })
}
wz <- data.frame(kwartal = QQ)
m <- suma("d41_mln_zl", "waluta", WAL); for (w in WAL) wz[[paste0("d41_", w)]] <- m[, w]
wz$d41_razem <- rowSums(m)
m <- suma("d41_mln_zl", "fundusz", FUN); for (f in FUN) wz[[paste0("d41_", f)]] <- m[, f]
m <- suma("stan_koniec_mln_zl", "waluta", WAL); for (w in WAL) wz[[paste0("stan_", w)]] <- m[, w]
wz$stan_razem <- rowSums(m)
ww <- data.frame(kwartal = QQ)
m <- suma("d41_mln_waluty", "waluta", WAL); for (w in WAL) ww[[paste0("d41_", w)]] <- m[, w]
m <- suma("stan_koniec_mln_waluty", "waluta", WAL); for (w in WAL) ww[[paste0("stan_", w)]] <- m[, w]
ro <- aggregate(wz[, grep("^d41_", names(wz))], list(rok = as.integer(substr(wz$kwartal, 1, 4))), sum)

wb <- createWorkbook()
dodaj <- function(nazwa, df, opis) {
  addWorksheet(wb, nazwa)
  writeData(wb, nazwa, opis, startRow = 1)
  writeData(wb, nazwa, df, startRow = 3)
  freezePane(wb, nazwa, firstActiveRow = 4, firstActiveCol = 2)
  setColWidths(wb, nazwa, 1:ncol(df), 13)
}
dodaj("kwartalnie_zl", wz, "D.41 od obligacji BGK na rzecz funduszy w walutach, mln zl (kurs sredni kwartalu), wg waluty i funduszu; stan na koniec kwartalu, mln zl (kurs z konca kwartalu)")
dodaj("kwartalnie_waluty", ww, "D.41 i stan na koniec kwartalu, mln jednostek waluty")
dodaj("rocznie_zl", ro, "D.41 od obligacji BGK na rzecz funduszy w walutach, mln zl, sumy roczne")
dodaj("serie_kwartalnie", dl, "kazda seria: D.41 i stan (mln waluty i mln zl), stopa implikowana (% rocznie)")
dodaj("serie", serie, "lista serii")
dodaj("transze", b, "transze z bazy BGK (emisje i dosprzedaze, kwoty w mln waluty, ceny i stopy w %) oraz obligacja KFD z 2006 r.")
saveWorkbook(wb, PLIK_WYNIK, overwrite = TRUE)
cat(sprintf("serie: %d (%s); transze: %d; kwartaly %s-%s; zapisano %s\n", nrow(serie),
            paste(names(table(serie$waluta)), table(serie$waluta), collapse = ", "), nrow(b), QQ[1], QQ[length(QQ)], PLIK_WYNIK))
