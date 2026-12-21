# 03_zasil_excel.R - wpisuje dane wejsciowe do arkuszy WE_* skoroszytu D41_walutowe.xlsx
#
# Uzycie (z katalogu projektu; skoroszyt musi byc zamkniety):
#   Rscript excel_R/skrypty/03_zasil_excel.R
#
# Nie liczy niczego poza przeksztalceniem plikow zrodlowych w tabele. Czyta:
#   excel_R/wyniki_R/            wyniki 01_kursy_stopy.R i 02_obligacje_SP.R
#   pakiet2/dane_surowe/mf/      Zadluzenie_Skarbu_Panstwa.xlsx (Z2), Dlug_publiczny_3kw2026.xlsx (Z3)
#   pakiet2,4,5/dane_surowe/ebc  EBC: stopa 10-letnia strefy euro i Polski, GFS (dlug i D.41 sektora S.13)
#   pakiet5/dane_surowe/eurostat D.41 S.13 kwartalnie (kontrola)
#   pakiet3/dane_surowe/esma     rejestr FIRDS: obligacje BGK w walutach
#   pakiet1,2,3/dane_reczne ...  liczby przepisane z dokumentow; kazdy cytat jest sprawdzany w tekscie PDF
# Arkusze WE_* sa w calosci nadpisywane; pozostale arkusze (formuly, parametry) zostaja bez zmian.
# Po otwarciu w Excelu: Ctrl+Alt+F9 (pelne przeliczenie), jesli Excel nie przeliczy sam.
# Pakiety: readxl, jsonlite, openxlsx, digest, pdftools (pdftools tylko do sprawdzania cytatow).

suppressPackageStartupMessages({ library(readxl); library(jsonlite); library(openxlsx); library(digest) })
a <- commandArgs(trailingOnly = TRUE)
ROOT <- if (length(a) >= 1) a[1] else "."
XLSX <- if (length(a) >= 2) a[2] else file.path(ROOT, "excel_R", "D41_walutowe.xlsx")
W <- file.path(ROOT, "excel_R", "wyniki_R")
P <- function(...) file.path(ROOT, ...)
INFO <- data.frame(pozycja = character(), wartosc = character(), stringsAsFactors = FALSE)
info <- function(p, w) { INFO[nrow(INFO) + 1, ] <<- c(p, as.character(w)); cat(p, ":", w, "\n") }
info("przebieg 03_zasil_excel.R (UTC)", format(Sys.time(), "%Y-%m-%d %H:%M:%S", tz = "UTC"))

liczba <- function(x) suppressWarnings(as.numeric(x))       # "b.d.", "-", "ND" -> brak
okres_m <- function(x) {                                    # naglowek MF: data Excela albo "XII 2003"
  rz <- c(I = 1, II = 2, III = 3, IV = 4, V = 5, VI = 6, VII = 7, VIII = 8, IX = 9, X = 10, XI = 11, XII = 12)
  out <- rep(NA_character_, length(x)); n <- liczba(x)
  out[!is.na(n)] <- format(as.Date(n[!is.na(n)], origin = "1899-12-30"), "%Y-%m")
  t <- is.na(n) & grepl("^[IVX]+ \\d{4}$", x)
  if (any(t)) { p <- strsplit(x[t], " "); out[t] <- sapply(p, function(v) sprintf("%s-%02d", v[2], rz[[v[1]]])) }
  out
}
m2q <- function(m) paste0(substr(m, 1, 4), "Q", (as.integer(substr(m, 6, 7)) - 1) %/% 3 + 1)
arkusz <- function(f, wzorzec) {
  sh <- excel_sheets(f); s <- sh[grepl(wzorzec, sh, fixed = TRUE)][1]
  if (is.na(s)) stop("brak arkusza '", wzorzec, "' w ", f)
  as.data.frame(suppressMessages(read_excel(f, sheet = s, col_names = FALSE, col_types = "text")))
}
sprawdz_etykiete <- function(a, wiersz, kol, wzorzec) {
  e <- trimws(a[[kol]][wiersz])
  if (is.na(e) || !grepl(wzorzec, e)) stop(sprintf("arkusz MF zmienil uklad: wiersz %d ma etykiete '%s', oczekiwano '%s'", wiersz, e, wzorzec))
}
sha_zgodny <- function(kat, plik) {           # SHA-256 pliku wobec ostatniego wpisu w rejestrze pobran
  r <- readLines(P(kat, "rejestr_pobran.csv"), encoding = "UTF-8")
  r <- r[startsWith(gsub('"', "", r), paste0(plik, ","))]
  if (!length(r)) return(NA)
  oczek <- gsub('"', "", tail(strsplit(r[length(r)], ",")[[1]], 1))
  identical(digest(file = P(kat, plik), algo = "sha256"), oczek)
}
WE <- list()

# ------------------------------------------------------------------ kursy, stopy, obligacje SP (wyniki R)
czytaj <- function(f) read.csv(file.path(W, f), stringsAsFactors = FALSE, check.names = FALSE)
WE$WE_kursy_M <- czytaj("kursy_miesieczne.csv")
WE$WE_kursy_Q <- czytaj("kursy_kwartalne.csv")
WE$WE_stopy_M <- czytaj("stopy_miesieczne.csv")
WE$WE_stopy_Q <- czytaj("stopy_kwartalne.csv")
WE$WE_P1_Q <- czytaj("p1_kwartalne_waluty.csv")
WE$WE_P1_M <- czytaj("p1_stan_miesieczny.csv")
WE$WE_P1_kasa <- czytaj("p1_kasa.csv")
for (k in c("WE_kursy_M", "WE_kursy_Q")) WE[[k]]$okres_pelny <- as.integer(WE[[k]]$okres_pelny %in% c("True", "TRUE", TRUE))
for (k in c("WE_kursy_M", "WE_kursy_Q")) WE[[k]]$ostatni_dzien <- as.numeric(as.Date(WE[[k]]$ostatni_dzien) - as.Date("1899-12-30"))  # liczba seryjna Excela

# ------------------------------------------------------------------ MF: Zadluzenie Skarbu Panstwa (Z2), miesiecznie
fZ2 <- P("pakiet2", "dane_surowe", "mf", "Zadluzenie_Skarbu_Panstwa.xlsx")
info("Z2 Zadluzenie_Skarbu_Panstwa.xlsx: SHA-256 zgodny z rejestrem pakietu 2", sha_zgodny("pakiet2/dane_surowe", "mf/Zadluzenie_Skarbu_Panstwa.xlsx"))
ins <- arkusz(fZ2, "wg instrument"); pod <- arkusz(fZ2, "wg podmiot"); wal <- arkusz(fZ2, "w walutach")
z2 <- data.frame(miesiac = okres_m(unlist(ins[2, -1])), stringsAsFactors = FALSE)
WIERSZE_INS <- list(c(57, "SPW_zagr", "Zadłużenie z tytułu SPW"), c(60, "SPW_stale_EUR", "^EUR$"), c(61, "SPW_stale_USD", "^USD$"),
  c(62, "SPW_stale_CHF", "^CHF$"), c(63, "SPW_stale_JPY", "^JPY$"), c(64, "SPW_stale_GBP", "^GBP$"), c(65, "SPW_stale_CNY", "^CNY$"),
  c(67, "SPW_zm_EUR", "^EUR$"), c(68, "SPW_zm_USD", "^USD$"), c(69, "SPW_zm_CHF", "^CHF$"),
  c(56, "zagr_SP", "^II. Zadłużenie zagraniczne"), c(70, "kredyty", "Kredyty i pożyczki zagraniczne"), c(71, "stale", "stałe"),
  c(72, "stale_EUR", "^EUR$"), c(73, "stale_USD", "^USD$"), c(74, "stale_JPY", "^JPY$"), c(75, "stale_NOK", "^NOK$"),
  c(76, "stale_CHF", "^CHF$"), c(77, "zmienne", "zmienne"), c(78, "zmienne_EUR", "^EUR$"), c(79, "zmienne_USD", "^USD$"),
  c(80, "zmienne_CAD", "^CAD$"), c(49, "obl_USD_1991", "emisja 1991"), c(29, "obl_USD_2001", "emisja 2001"))
for (w in WIERSZE_INS) { i <- as.integer(w[1]); sprawdz_etykiete(ins, i, 1, w[3]); z2[[w[2]]] <- liczba(unlist(ins[i, -1])) }
mp <- okres_m(unlist(pod[2, -1]))
for (w in list(c(150, "EBI", "Inwestycyjny"), c(151, "BS", "Bank Światowy"), c(152, "CEB", "Rady Europy"),
               c(153, "EBOR", "Odbudowy"), c(154, "KP", "Klub Paryski"), c(155, "UE", "Unia Europejska"), c(156, "POZ", "pozostałe"))) {
  i <- as.integer(w[1]); sprawdz_etykiete(pod, i, 1, w[3]); z2[[w[2]]] <- liczba(unlist(pod[i, -1]))[match(z2$miesiac, mp)]
}
mw <- okres_m(unlist(wal[2, -(1:2)]))
for (w in list(c(3, "wal_PLN", "^PLN$"), c(4, "wal_EUR", "^EUR$"), c(5, "wal_USD", "^USD$"), c(6, "wal_POZ", "Pozostałe"), c(7, "wal_RAZEM", "^Razem$"))) {
  i <- as.integer(w[1]); sprawdz_etykiete(wal, i, 2, w[3]); z2[[w[2]]] <- liczba(unlist(wal[i, -(1:2)]))[match(z2$miesiac, mw)]
}
WE$WE_MF_Z2 <- z2[!is.na(z2$miesiac), ]

# ------------------------------------------------------------------ MF: Dlug publiczny (Z3), kwartalnie
fZ3 <- P("pakiet2", "dane_surowe", "mf", "Dlug_publiczny_3kw2026.xlsx")
info("Z3 Dlug_publiczny_3kw2026.xlsx: SHA-256 zgodny z rejestrem pakietu 2", sha_zgodny("pakiet2/dane_surowe", "mf/Dlug_publiczny_3kw2026.xlsx"))
wiersz_z3 <- function(a, wzorzec, ktory = 1) {
  i <- which(grepl(wzorzec, trimws(gsub("\u00a0", " ", a[[1]]))))[ktory]
  if (is.na(i)) stop("Z3: brak wiersza ", wzorzec)
  q <- okres_m(unlist(a[2, -1])); v <- liczba(unlist(a[i, -1]))
  ok <- !is.na(q); setNames(v[ok], m2q(q[ok]))
}
zi <- arkusz(fZ3, "wg instrument"); pe <- arkusz(fZ3, "PDP vs EDP")
pk <- arkusz(fZ3, "przed konsolidac"); po <- arkusz(fZ3, "po konsolidacji")
if (!grepl("miejsca emisji", zi[[1]][1])) stop("Z3: pierwsza tablica arkusza nie jest wg miejsca emisji")
ser <- list(zagr_miejsce_emisji = wiersz_z3(zi, "^Zadłużenie zagraniczne$", 1),
            zagr_rezydent = wiersz_z3(zi, "^Zadłużenie zagraniczne$", 2),
            pochodne = wiersz_z3(pe, "^instrumenty pochodne"),
            dlug_EDP_MF = wiersz_z3(pe, "^Dług sektora instytucji rządowych"),
            przed_razem = wiersz_z3(pk, "^Zadłużenie sektora finansów publicznych$"),
            przed_SP = wiersz_z3(pk, "^1\\.1\\. Skarb"),
            po_razem = wiersz_z3(po, "^Zadłużenie sektora finansów publicznych$"),
            po_SP = wiersz_z3(po, "^1\\.1\\. Skarb"))
qq <- sort(unique(unlist(lapply(ser, names))))
z3 <- data.frame(kwartal = qq, stringsAsFactors = FALSE)
for (k in names(ser)) z3[[k]] <- unname(ser[[k]][qq])
WE$WE_MF_Z3 <- z3

# ------------------------------------------------------------------ EBC: stopy 10-letnie, GFS; Eurostat
ebc <- function(f) { d <- read.csv(f, stringsAsFactors = FALSE); d$TIME_PERIOD <- gsub("-Q", "Q", d$TIME_PERIOD); d }
irs_ea <- ebc(P("pakiet2", "dane_surowe", "ebc", "IRS_M_U2_L_L40_CI_0000_EUR_N_Z.csv"))
irs_pl <- ebc(P("pakiet5", "dane_surowe", "ebc", "IRS_M.PL.L.L40.CI.0000.PLN.N.Z.csv"))
mm <- sort(unique(c(irs_ea$TIME_PERIOD, irs_pl$TIME_PERIOD)))
WE$WE_EBC_M <- data.frame(miesiac = mm, IRS10_EA = irs_ea$OBS_VALUE[match(mm, irs_ea$TIME_PERIOD)],
                          IRS10_PL = irs_pl$OBS_VALUE[match(mm, irs_pl$TIME_PERIOD)])
gA <- list(); for (k in c("_T", "X1", "XPC", "XNC"))
  gA[[paste0("dlug_S13_", sub("^_", "", k))]] <- ebc(P("pakiet4", "dane_surowe", "ebc", sprintf("GFS_A.N.PL.W0.S13.S1.C.L.LE.GD.T._Z.XDC.%s.F.V.N._T.csv", k)))
gA$D41_S13 <- ebc(P("pakiet5", "dane_surowe", "ebc", "GFS_A.N.PL.W0.S13.S1.C.D.D41._Z._Z._T.XDC._Z.S.V.N._T.csv"))
lata <- sort(unique(unlist(lapply(gA, function(d) d$TIME_PERIOD))))
WE$WE_GFS_A <- data.frame(rok = as.integer(lata))
for (k in names(gA)) WE$WE_GFS_A[[k]] <- gA[[k]]$OBS_VALUE[match(lata, gA[[k]]$TIME_PERIOD)]
gq <- ebc(P("pakiet5", "dane_surowe", "ebc", "GFS_Q.N.PL.W0.S13.S1.C.D.D41._Z._Z._T.XDC._Z.S.V.N._T.csv"))
dq <- ebc(P("pakiet5", "dane_surowe", "ebc", "GFS_Q.N.PL.W0.S13.S1.C.L.LE.GD.T._Z.XDC._T.F.V.N._T.csv"))
fes <- P("pakiet5", "dane_surowe", "eurostat", "gov_10q_ggnfa_D41PAY_S13_PL.csv")
es <- if (file.exists(fes)) ebc(fes) else data.frame(TIME_PERIOD = character(), OBS_VALUE = numeric())
qq <- sort(unique(c(gq$TIME_PERIOD, dq$TIME_PERIOD, es$TIME_PERIOD)))
WE$WE_GFS_Q <- data.frame(kwartal = qq, D41_S13 = gq$OBS_VALUE[match(qq, gq$TIME_PERIOD)],
                          D41_S13_status = gq$OBS_STATUS[match(qq, gq$TIME_PERIOD)],
                          dlug_EDP_S13 = dq$OBS_VALUE[match(qq, dq$TIME_PERIOD)],
                          D41_S13_Eurostat = es$OBS_VALUE[match(qq, es$TIME_PERIOD)], stringsAsFactors = FALSE)

# ------------------------------------------------------------------ ESMA FIRDS: obligacje BGK w walutach
fir <- fromJSON(P("pakiet3", "dane_surowe", "esma", "firds_bgk_waluty.json"))$response$docs
data_obrotu <- function(r) {   # data rozpoczecia obrotu: XLUX, GPW/BondSpot, inaczej mediana (gorna)
  d <- substr(r$mrkt_trdng_start_date, 1, 10); ok <- !is.na(d) & d != ""; d <- setNames(d[ok], r$mic[ok])
  for (m in c("XLUX", "XWAR", "WBON", "BOND", "LEUF")) if (m %in% names(d)) return(d[[m]])
  v <- sort(unname(d)); v[length(v) %/% 2 + 1]
}
WE$WE_FIRDS <- do.call(rbind, lapply(split(fir, fir$isin), function(r) {
  x <- r[order(r$valid_from_date, decreasing = TRUE), ][1, ]
  data.frame(isin = x$isin, waluta = x$gnr_notional_curr_code, nominal_mln = liczba(x$bnd_nmnl_value_total) / 1e6,
             kupon = liczba(x$bnd_fixed_rate), data_obrotu = data_obrotu(r), wykup = substr(x$bnd_maturity_date, 1, 10),
             nazwa = x$gnr_short_name, cfi = x$gnr_cfi_code, stringsAsFactors = FALSE)
}))
# daty jako liczby seryjne Excela (format daty nadaje arkusz; openxlsx po loadWorkbook psuje identyfikatory formatow)
for (k in c("data_obrotu", "wykup")) WE$WE_FIRDS[[k]] <- as.numeric(as.Date(WE$WE_FIRDS[[k]]) - as.Date("1899-12-30"))

# ------------------------------------------------------------------ dane reczne (jedna tabela w formacie dlugim)
R <- list()
rd <- function(...) read.csv(P(...), stringsAsFactors = FALSE, comment.char = "#", check.names = FALSE)
dodaj <- function(zbior, okres, pozycja, wartosc, waluta = "", plik = "", cytat = "", pdf = "")
  R[[length(R) + 1]] <<- data.frame(zbior, okres = as.character(okres), pozycja, waluta, wartosc = as.numeric(wartosc),
                                    plik, cytat, pdf, stringsAsFactors = FALSE)
tk <- rd("pakiet1", "dane_surowe", "tabela_kasowa_obligacje.csv")
for (k in c("odsetki_i_dyskonto_mln_zl", "saldo_CIRS_mln_zl", "po_CIRS"))
  dodaj("P1_tabela_kasowa", tk$rok, k, tk[[k]], plik = tk$zrodlo)
x <- rd("pakiet2", "dane_reczne", "kasa_odsetki_kredyty.csv")
dodaj("P2_kasa", x$rok, x$pozycja, x$mln_zl, plik = x$plik, cytat = x$cytat, pdf = P("pakiet2", x$plik))
x <- rd("pakiet2", "dane_reczne", "mf_udzialy_kosztow_zagr.csv")
dodaj("P2_udzialy_MF", x$rok, x$pozycja, x$wartosc, plik = x$plik, cytat = x$cytat, pdf = P("pakiet2", x$plik))
x <- rd("pakiet2", "dane_reczne", "ke_koszt_finansowania_ngeu.csv")
for (i in seq_len(nrow(x))) {                      # przedzialy kosztu NGEU rozpisane na miesiace
  mies <- format(seq(as.Date(paste0(x$od[i], "-01")), as.Date(paste0(x$do[i], "-01")), by = "month"), "%Y-%m")
  dodaj("P2_koszt_NGEU", mies, x$przedzial[i], x$koszt_proc[i], plik = "KE, COM(2026) 542")
}
for (f in c("strategia_bgk", "nik_kfd")) {
  x <- rd("pakiet3", "dane_reczne", paste0(f, ".csv"))
  dodaj(paste0("P3_", f), x$okres, x$pozycja, x$wartosc, plik = x$plik, cytat = x$cytat, pdf = P("pakiet3", "dane_surowe", x$plik))
}
x <- rd("pakiet3", "dane_reczne", "mf_przeplywy_funduszy.csv")
dodaj("P3_przeplywy_MF", x$okres, x$rodzaj, x$mld, waluta = x$waluta, plik = x$plik, cytat = x$cytat, pdf = P("pakiet3", "dane_surowe", x$plik))
R <- do.call(rbind, R)

# sprawdzenie cytatow: tekst cytatu (bez odstepow, male litery) musi wystapic w tekscie wskazanego PDF
if (requireNamespace("pdftools", quietly = TRUE)) {
  cache <- list(); norm <- function(t) tolower(gsub("[\u2212\u2013\u2011]", "-", gsub("[[:space:]\u00a0\u00ad]+", "", t)))
  R$cytat_znaleziony <- NA
  for (i in which(R$cytat != "")) {
    f <- R$pdf[i]
    if (is.null(cache[[f]])) cache[[f]] <- suppressMessages(c(   # tekst w ukladzie strony i w kolejnosci slow
      norm(paste(pdftools::pdf_text(f), collapse = " ")),
      norm(paste(unlist(lapply(pdftools::pdf_data(f), function(s) s$text)), collapse = ""))))
    R$cytat_znaleziony[i] <- any(grepl(norm(R$cytat[i]), cache[[f]], fixed = TRUE))
  }
  n <- sum(R$cytat != ""); bl <- sum(R$cytat_znaleziony %in% FALSE)
  info("cytaty z danych recznych sprawdzone w PDF", n)
  info("cytaty nieznalezione", bl)
  # w kilku biuletynach MF tekst nachodzi na wykres i ekstrakcja tekstu go miesza - te cytaty sprawdz recznie
  for (i in which(R$cytat_znaleziony %in% FALSE))
    info("  cytat nieznaleziony (sprawdz recznie)", paste(R$zbior[i], R$okres[i], R$pozycja[i], R$plik[i], shQuote(R$cytat[i])))
} else info("cytaty z danych recznych", "nie sprawdzone (brak pakietu pdftools)")
R$pdf <- NULL
WE$WE_reczne <- R

# kolumna pomocnicza "rok" na koncu tabel okresowych (do SUMIFS / AVERAGEIFS w skoroszycie)
for (k in c("WE_kursy_M", "WE_kursy_Q", "WE_stopy_M", "WE_stopy_Q", "WE_P1_Q", "WE_P1_M", "WE_MF_Z2", "WE_MF_Z3", "WE_EBC_M", "WE_GFS_Q"))
  WE[[k]]$rok <- as.integer(substr(WE[[k]][[1]], 1, 4))

# ------------------------------------------------------------------ zapis do skoroszytu
WE$WE_info <- INFO
wb <- loadWorkbook(XLSX)
for (s in names(WE)) {
  if (!(s %in% names(wb))) addWorksheet(wb, s)
  else {
    stare <- tryCatch(readWorkbook(wb, s, colNames = FALSE, skipEmptyRows = FALSE, skipEmptyCols = FALSE), error = function(e) NULL)
    if (!is.null(stare) && nrow(stare)) deleteData(wb, s, cols = 1:max(ncol(stare), 1), rows = 1:(nrow(stare) + 1), gridExpand = TRUE)
  }
  writeData(wb, s, WE[[s]], keepNA = FALSE)
  freezePane(wb, s, firstRow = TRUE)
}
saveWorkbook(wb, XLSX, overwrite = TRUE)
cat("zapisano arkusze", paste(names(WE), collapse = ", "), "do", XLSX, "\n")
