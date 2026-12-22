# etap1_obligacje_SP.R - etap 1: D.41 od obligacji zagranicznych Skarbu Panstwa, kwartalnie, w walutach i w zl
#
# Uzycie:
#   Rscript etap1_obligacje_SP.R  BAZA_MF.xls  KURSY_STOPY.xlsx  [WYNIK.xlsx]
# np.
#   Rscript etap1_obligacje_SP.R zrodla/baza_transakcji_obligacje_zagraniczne.xls zrodla/kursy_stopy_wzor.xlsx etap1_wynik.xlsx
#
# Wejscie:
#   1. Baza transakcji MF na obligacjach zagranicznych (arkusz "Operacje_Operations", kwoty w mln waluty), plik .xls z gov.pl.
#   2. Skoroszyt kursow i stop z dwiema zakladkami (naglowki w pierwszym wierszu):
#      Kursy - jeden wiersz na dzien notowania NBP: data (RRRR-MM-DD albo data Excela) oraz kolumny
#              EUR, USD, CHF, JPY, GBP, CNY, SEK - kurs sredni za 1 jednostke waluty (takze JPY).
#      Stopy - jeden wiersz na miesiac: miesiac (RRRR-MM) oraz srednie miesieczne w %:
#              EURIBOR3M_sr           obligacje w EUR o kuponie 3M
#              USD6M_zamiennik        obligacje w USD o kuponie 6M (LIBOR USD 6M, potem zamiennik, np. SOFR + 0,42826)
#              LIBOR3M_USD_sr_przybl  obligacje w USD o kuponie 3M
#              CHF3M_zamiennik        obligacje w CHF o kuponie 3M (LIBOR CHF 3M, potem SARON + 0,0571)
#      Zakres: kursy i stopy od grudnia 2000 r. do konca okresu (stopa jest brana z miesiaca, w ktorym
#      zaczyna sie okres kuponu, wiec pierwsze kupony 2001 r. potrzebuja stop z 2000 r.).
#   3. Kupony obligacji Brady'ego z aneksow MF do raportow rocznych 2005-2012 - tablica BRADY ponizej.
#
# Wynik (jeden plik .xlsx):
#   kwartalnie_zl       D.41 wg waluty w mln zl (kurs sredni kwartalu), razem, euro / pozostale, stale / zmienne / Brady;
#                       stan na koniec kwartalu wg waluty w mln zl (kurs z konca kwartalu)
#   kwartalnie_waluty   to samo w mln jednostek waluty
#   rocznie_zl          sumy roczne D.41 w mln zl
#   serie_kwartalnie    kazda seria: D.41 w walucie, stan na koniec i sredni, stopa implikowana
#   serie               lista serii: waluta, typ, kupon, stopa bazowa, marza, liczba kuponow w roku
#   kursy_kwartalne     kursy srednie i z konca kwartalu uzyte w przeliczeniu
#
# Metoda:
#   stalokuponowe   - metoda efektywnej stopy: kazda transza ma wlasna rentownosc y z bazy MF; D.41 w okresie =
#                     nominal x (kupon x dni / dni w roku + zmiana ceny czystej przy rentownosci y / 100);
#                     w ten sposob dyskonto i premia z emisji sa rozkladane na caly okres do wykupu;
#   zmiennokuponowe - nominal x (stopa bazowa z miesiaca poczatku okresu kuponu + marza) / dni w roku, dziennie,
#                     plus liniowa amortyzacja dyskonta z emisji;
#   Brady           - nominal x stopa kuponu z aneksow MF.
#   Odkup przed terminem zmniejsza nominal transz proporcjonalnie. DEM przeliczane przez EUR (1,95583).
# Pakiety R: readxl, openxlsx.

suppressPackageStartupMessages({ library(readxl); library(openxlsx) })
a <- commandArgs(trailingOnly = TRUE)
if (length(a) < 2) a <- c("zrodla/baza_transakcji_obligacje_zagraniczne.xls", "zrodla/kursy_stopy_wzor.xlsx", "etap1_wynik.xlsx")  # bez argumentow: folder etap1
PLIK_BAZA <- a[1]; PLIK_KS <- a[2]; PLIK_WYNIK <- if (length(a) >= 3) a[3] else "etap1_wynik.xlsx"

# ------------------------------------------------------------------ ustawienia
POCZ <- as.Date("2001-01-01")        # poczatek rachunku
KON <- as.Date("2026-12-31")         # koniec rachunku (ostatni dzien ostatniego kwartalu)
DEM_EUR <- 1.95583
# Brady: aneksy MF do raportu rocznego 2005-2012, tab. "Polskie obligacje Brady'ego" (stopa kuponu, %)
BRADY <- data.frame(isin = c("XS0053583299", "XS0053632765", "XS0053613112", "XS0053605951"),
                    rodzaj = c("Par", "RSTA", "PDI", "DCB"), stopa = c(4.00, 4.75, 6.00, 6.00))
# stopa bazowa obligacji zmiennokuponowych: waluta_okres kuponu w miesiacach -> kolumna zakladki Stopy
BAZY <- c("EUR_3" = "EURIBOR3M_sr", "USD_6" = "USD6M_zamiennik", "USD_3" = "LIBOR3M_USD_sr_przybl", "CHF_3" = "CHF3M_zamiennik")

KON1 <- KON + 1
DNI <- seq(POCZ, KON, by = "day"); ND <- length(DNI)
ROK_D <- as.integer(format(DNI, "%Y"))
DNI_W_ROKU <- ifelse((ROK_D %% 4 == 0 & ROK_D %% 100 != 0) | ROK_D %% 400 == 0, 366, 365)
KWD <- paste0(format(DNI, "%Y"), "Q", (as.integer(format(DNI, "%m")) - 1) %/% 3 + 1)
QQ <- unique(KWD)
ix <- function(d) as.integer(d - POCZ) + 1L
jako_data <- function(v) {           # data tekstowa RRRR-MM-DD albo liczba seryjna / data Excela
  if (inherits(v, "Date")) return(v)
  if (inherits(v, "POSIXt")) return(as.Date(v))
  n <- suppressWarnings(as.numeric(v))
  out <- as.Date(ifelse(is.na(n), NA, n), origin = "1899-12-30")
  t <- is.na(n) & !is.na(v); out[t] <- as.Date(substr(v[t], 1, 10))
  out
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

# ------------------------------------------------------------------ kursy i stopy
kd <- as.data.frame(read_excel(PLIK_KS, sheet = "Kursy", col_types = "text"))   # tekst: puste lata CNY nie psuja typu kolumny
kd$data <- jako_data(kd$data)
kd <- kd[!is.na(kd$data), ]; kd <- kd[order(kd$data), ]
for (w in c("EUR", "USD", "CHF", "JPY", "GBP", "CNY", "SEK")) {
  if (!w %in% names(kd)) stop("zakladka Kursy: brak kolumny ", w)
  kd[[w]] <- suppressWarnings(as.numeric(kd[[w]]))
}
kd$DEM <- kd$EUR / DEM_EUR
st <- as.data.frame(read_excel(PLIK_KS, sheet = "Stopy", col_types = "text"))
st$miesiac <- substr(st$miesiac, 1, 7)
for (k in BAZY) {
  if (!k %in% names(st)) stop("zakladka Stopy: brak kolumny ", k)
  st[[k]] <- suppressWarnings(as.numeric(st[[k]]))
}
brak_stop <- character()
stopa_mies <- function(d, baza) {
  v <- st[[baza]][match(format(d, "%Y-%m"), st$miesiac)]
  if (is.na(v)) brak_stop <<- union(brak_stop, paste(baza, format(d, "%Y-%m")))
  v
}

# kursy kwartalne: srednia z notowan w kwartale i ostatnie notowanie kwartalu
kd$kw <- paste0(format(kd$data, "%Y"), "Q", (as.integer(format(kd$data, "%m")) - 1) %/% 3 + 1)
WAL_K <- c("EUR", "USD", "CHF", "JPY", "GBP", "CNY", "SEK", "DEM")
kq <- data.frame(kwartal = QQ)
for (w in WAL_K) {
  kq[[paste0(w, "_sr")]] <- as.numeric(tapply(kd[[w]], kd$kw, function(x) if (all(is.na(x))) NA else mean(x, na.rm = TRUE))[QQ])
  kq[[paste0(w, "_kon")]] <- as.numeric(tapply(kd[[w]], kd$kw, function(x) { x <- x[!is.na(x)]; if (length(x)) x[length(x)] else NA })[QQ])
}

# ------------------------------------------------------------------ baza operacji MF
b <- suppressMessages(read_excel(PLIK_BAZA, sheet = "Operacje_Operations", col_types = "text"))
names(b)[1:15] <- c("id", "data_transakcji", "data_rozliczenia", "typ_transakcji", "typ_operacji", "lata",
                    "oprocentowanie", "wykup", "waluta", "isin", "kupon", "popyt", "kwota", "cena", "rentownosc")
b <- as.data.frame(b[, 1:15], stringsAsFactors = FALSE)
b <- b[!is.na(b$data_rozliczenia), ]
b$data_rozliczenia <- jako_data(b$data_rozliczenia); b$wykup <- jako_data(b$wykup)
for (k in c("kwota", "cena", "rentownosc")) b[[k]] <- suppressWarnings(as.numeric(b[[k]]))
b$isin <- gsub(" ", "", b$isin)
b$seria <- paste(b$waluta, format(b$wykup), b$isin, sep = "_")
b$rent_pct <- b$rentownosc * 100

serie <- do.call(rbind, lapply(unique(b$seria), function(s) {
  g <- b[b$seria == s, ]; g0 <- g[1, ]; sp <- g[g$kwota > 0, ]
  typ <- "stale"; stopa <- NA; baza <- NA; marza <- NA; mies <- NA
  if (g0$isin %in% BRADY$isin) { typ <- "Brady"; stopa <- BRADY$stopa[BRADY$isin == g0$isin] }
  else if (g0$oprocentowanie == "Z") {
    kup <- gsub("ML", "M L", g0$kupon)
    m <- regmatches(kup, regexec("^\\s*(\\d)M\\s*(L|EURIBOR)\\s*\\+\\s*([0-9,\\.]+)%", kup))[[1]]
    mies <- as.integer(m[2]); marza <- as.numeric(sub(",", ".", m[4])); typ <- "zmienne"
    baza <- BAZY[[paste(g0$waluta, mies, sep = "_")]]
  }
  kup <- suppressWarnings(as.numeric(sub(",", ".", sub("%", "", g0$kupon))))
  if (!grepl("%", g0$kupon)) kup <- kup * 100
  data.frame(seria = s, isin = g0$isin, waluta = g0$waluta, wykup = g0$wykup, typ = typ, kupon_pct = kup,
             brady = if (typ == "Brady") BRADY$rodzaj[BRADY$isin == g0$isin] else "", stopa_brady = stopa,
             baza = baza, marza = marza, okres_kuponu_mies = mies, pierwsza_emisja = min(sp$data_rozliczenia),
             nominal_sprzedany = sum(sp$kwota), liczba_operacji = nrow(g), stringsAsFactors = FALSE)
}))
# kupony w roku: Brady 2; zmienne 12/okres; USD (Yankee) i JPY Samurai (ISIN JP...) 2; pozostale 1
serie$kupony_w_roku <- ifelse(serie$typ == "Brady", 2, ifelse(serie$typ == "zmienne", 12 %/% serie$okres_kuponu_mies,
                        ifelse(serie$waluta == "USD" | (serie$waluta == "JPY" & startsWith(serie$isin, "JP")), 2, 1)))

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
      if (t1 <= POCZ || t0 > KON) next
      od <- max(t0, POCZ); do <- min(t1, KON1)
      if (do > od && any(n[ix(od):(ix(do) - 1)] > 0)) sto[ix(od):(ix(do) - 1)] <- stopa_mies(t0, r$baza) + r$marza
    }
    sto[is.na(sto)] <- 0
    ny <- n * sto
    sp <- g[g$kwota > 0, ]                          # dyskonto / premia z emisji: amortyzacja liniowa do wykupu
    for (j in seq_len(nrow(sp))) {
      lat <- as.numeric(r$wykup - sp$data_rozliczenia[j]) / 365.25
      od <- max(sp$data_rozliczenia[j], POCZ); do <- min(r$wykup, KON1)
      if (do > od) am[ix(od):(ix(do) - 1)] <- am[ix(od):(ix(do) - 1)] + sp$kwota[j] * (100 - sp$cena[j]) / lat
    }
    sprz <- cummax(ifelse(n > 0, n, 0))             # odkupy zmniejszaja amortyzacje proporcjonalnie
    am <- ifelse(n > 0, am * n / ifelse(sprz > 0, sprz, 1), 0)
  }
  N[[s]] <- n; NY[[s]] <- ny; AM[[s]] <- am
}
sumq <- function(v) as.numeric(tapply(v, KWD, sum)[QQ])
lastq <- function(v) as.numeric(tapply(v, KWD, function(x) x[length(x)])[QQ])
meanq <- function(v) as.numeric(tapply(v, KWD, mean)[QQ])

# ------------------------------------------------------------------ stalokuponowe: metoda efektywnej stopy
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
    dni <- as.numeric(u1 - u0); rok <- DNI_W_ROKU[ix(u0)]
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
  if (i %% 20 == 0 || i == nrow(serie)) { cat(sprintf("seria %d z %d\n", i, nrow(serie))); flush.console() }
  r <- serie[i, ]; s <- r$seria
  nxy <- sumq((NY[[s]] + AM[[s]]) / 100 / DNI_W_ROKU)
  d41 <- if (r$typ == "stale") as.numeric(d41_efektywna(r)) else nxy
  t <- data.frame(kwartal = QQ, seria = s, d41_mln_waluty = d41, stan_koniec_mln_waluty = lastq(N[[s]]),
                  stan_sredni_mln_waluty = meanq(N[[s]]), stringsAsFactors = FALSE)
  dl[[s]] <- t[rowSums(abs(t[, 3:5])) > 0, ]
}
dl <- do.call(rbind, dl); rownames(dl) <- NULL
dl$stopa_impl_pct <- ifelse(dl$stan_sredni_mln_waluty > 0, dl$d41_mln_waluty * 4 / dl$stan_sredni_mln_waluty * 100, NA)
dl$waluta <- serie$waluta[match(dl$seria, serie$seria)]; dl$typ <- serie$typ[match(dl$seria, serie$seria)]

WAL <- sort(unique(serie$waluta))
suma_w <- function(kol, war = rep(TRUE, nrow(dl))) {
  sapply(WAL, function(w) { x <- dl[war & dl$waluta == w, ]; v <- tapply(x[[kol]], x$kwartal, sum)[QQ]; ifelse(is.na(v), 0, v) })
}
D <- suma_w("d41_mln_waluty"); S <- suma_w("stan_koniec_mln_waluty")
Dst <- suma_w("d41_mln_waluty", dl$typ == "stale"); Dzm <- suma_w("d41_mln_waluty", dl$typ == "zmienne")
Dbr <- suma_w("d41_mln_waluty", dl$typ == "Brady")
kurs <- function(w, typ) { v <- kq[[paste0(w, "_", typ)]]; if (is.null(v)) stop("brak kursu ", w); v }
for (w in WAL) {
  brak <- QQ[(D[, w] != 0 & is.na(kurs(w, "sr"))) | (S[, w] != 0 & is.na(kurs(w, "kon")))]
  if (length(brak)) stop("brak kursu ", w, " w kwartalach: ", paste(brak, collapse = ", "))
}
zl <- function(M, typ) { o <- sapply(WAL, function(w) M[, w] * ifelse(M[, w] == 0, 0, kurs(w, typ))); matrix(o, ncol = length(WAL), dimnames = list(NULL, WAL)) }

wz <- data.frame(kwartal = QQ)
Dzl <- zl(D, "sr")
for (w in WAL) wz[[paste0("d41_", w)]] <- Dzl[, w]
wz$d41_razem <- rowSums(Dzl)
wz$d41_euro <- if ("EUR" %in% WAL) Dzl[, "EUR"] else 0   # jak w pakiecie 1: DEM w pozostalych walutach
wz$d41_pozostale <- wz$d41_razem - wz$d41_euro
wz$d41_stale <- rowSums(zl(Dst, "sr")); wz$d41_zmienne <- rowSums(zl(Dzm, "sr")); wz$d41_Brady <- rowSums(zl(Dbr, "sr"))
Szl <- zl(S, "kon")
for (w in WAL) wz[[paste0("stan_", w)]] <- Szl[, w]
wz$stan_razem <- rowSums(Szl)

ww <- data.frame(kwartal = QQ)
for (w in WAL) ww[[paste0("d41_", w)]] <- D[, w]
for (w in WAL) ww[[paste0("d41_stale_", w)]] <- Dst[, w]
for (w in WAL) ww[[paste0("d41_zmienne_", w)]] <- Dzm[, w]
for (w in WAL) ww[[paste0("d41_Brady_", w)]] <- Dbr[, w]
for (w in WAL) ww[[paste0("stan_", w)]] <- S[, w]

ro <- aggregate(wz[, grep("^d41_", names(wz))], list(rok = as.integer(substr(wz$kwartal, 1, 4))), sum)

# ------------------------------------------------------------------ zapis
wb <- createWorkbook()
dodaj <- function(nazwa, df, opis) {
  addWorksheet(wb, nazwa)
  writeData(wb, nazwa, opis, startRow = 1)
  writeData(wb, nazwa, df, startRow = 3)
  freezePane(wb, nazwa, firstActiveRow = 4, firstActiveCol = 2)
  setColWidths(wb, nazwa, 1:ncol(df), 13)
}
dodaj("kwartalnie_zl", wz, "D.41 od obligacji zagranicznych SP, mln zl (kurs sredni kwartalu); stan na koniec kwartalu, mln zl (kurs z konca kwartalu)")
dodaj("kwartalnie_waluty", ww, "D.41 i stan na koniec kwartalu, mln jednostek waluty")
dodaj("rocznie_zl", ro, "D.41 od obligacji zagranicznych SP, mln zl, sumy roczne")
dodaj("serie_kwartalnie", dl, "kazda seria: D.41, stan na koniec i sredni (mln waluty), stopa implikowana (% rocznie)")
dodaj("serie", serie, "lista serii z bazy MF")
dodaj("kursy_kwartalne", kq, "kursy srednie (srednia z notowan) i z konca kwartalu (ostatnie notowanie)")
saveWorkbook(wb, PLIK_WYNIK, overwrite = TRUE)

cat(sprintf("serie: %d (%s); kwartaly %s-%s; zapisano %s\n", nrow(serie),
            paste(names(table(serie$typ)), table(serie$typ), collapse = ", "), QQ[1], QQ[length(QQ)], PLIK_WYNIK))
if (length(brak_stop)) cat("UWAGA: brak stopy bazowej (kupon liczony bez stopy bazowej):", paste(brak_stop, collapse = "; "), "\n")
