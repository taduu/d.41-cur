# 00_pobierz.R - pobranie plikow zrodlowych wszystkich pakietow, z rejestrem pobran
#
# Uzycie (z katalogu projektu):
#   Rscript excel_R/skrypty/00_pobierz.R                    # pobiera tylko brakujace pliki
#   Rscript excel_R/skrypty/00_pobierz.R --do 2027-03-31    # data koncowa kursow NBP i SOFR (domyslnie: wczoraj)
#   Rscript excel_R/skrypty/00_pobierz.R --aktualizuj       # pobiera od nowa szeregi oznaczone w zrodla.csv (aktualizuj = 1)
#   Rscript excel_R/skrypty/00_pobierz.R --odswiez          # pobiera od nowa wszystko
#   Rscript excel_R/skrypty/00_pobierz.R --sprawdz          # nic nie pobiera; porownuje SHA-256 plikow z rejestrami
#
# Lista adresow: excel_R/zrodla.csv (katalog, plik, url, aktualizuj). Kursy NBP z API (tabele A, odcinki <= 93 dni)
# skrypt dopisuje sam. Kazdy plik zapisuje dokladnie tak, jak zwrocil go serwer, i dopisuje wiersz do
# <katalog>/rejestr_pobran.csv: plik, url, czas pobrania (UTC), kod HTTP, liczba bajtow, SHA-256.
# Gdy MF opublikuje nowy plik (np. "Dlug publiczny" za kolejny kwartal), wpisz nowy adres w zrodla.csv.
# Pakiety: curl, digest.

suppressPackageStartupMessages({ library(curl); library(digest) })
a <- commandArgs(trailingOnly = TRUE)
opcja <- function(n) n %in% a
ROOT <- if (length(a) && !startsWith(a[1], "--")) a[1] else "."
KONIEC <- if ("--do" %in% a) as.Date(a[which(a == "--do") + 1]) else Sys.Date() - 1
UA <- "R-curl (D41 walutowe)"

sha <- function(f) digest(file = f, algo = "sha256")
rejestr <- function(kat) file.path(ROOT, kat, "rejestr_pobran.csv")
czytaj_rejestr <- function(kat) {
  f <- rejestr(kat)
  if (!file.exists(f)) return(data.frame())
  l <- readLines(f, encoding = "UTF-8")[-1]
  # odporne na adresy z przecinkami bez cudzyslowu: ostatnie 4 pola sa stale
  do.call(rbind, lapply(l, function(x) {
    p <- scan(text = x, what = "", sep = ",", quiet = TRUE, quote = "\"")
    n <- length(p)
    data.frame(plik = p[1], url = paste(p[2:(n - 4)], collapse = ","), sha256 = p[n], stringsAsFactors = FALSE)
  }))
}

if (opcja("--sprawdz")) {
  bledy <- 0; n <- 0
  for (kat in unique(read.csv(file.path(ROOT, "excel_R", "zrodla.csv"))$katalog)) {
    r <- czytaj_rejestr(kat); r <- r[!duplicated(r$plik, fromLast = TRUE), ]
    for (i in seq_len(nrow(r))) {
      f <- file.path(ROOT, kat, r$plik[i]); n <- n + 1
      if (!file.exists(f)) { cat("BRAK PLIKU:", f, "\n"); bledy <- bledy + 1 }
      else if (sha(f) != r$sha256[i]) { cat("INNA SUMA SHA-256:", f, "\n"); bledy <- bledy + 1 }
    }
  }
  cat(sprintf("sprawdzono %d plikow, niezgodnych lub brakujacych: %d\n", n, bledy))
  quit(status = as.integer(bledy > 0))
}

pobierz <- function(kat, plik, url, wymus = FALSE) {
  f <- file.path(ROOT, kat, plik)
  if (file.exists(f) && !wymus) return(invisible(f))
  dir.create(dirname(f), showWarnings = FALSE, recursive = TRUE)
  h <- new_handle(useragent = UA, timeout = 300, followlocation = TRUE)
  wynik <- NULL
  for (proba in 1:4) {
    wynik <- tryCatch(curl_fetch_memory(url, handle = h), error = function(e) NULL)
    ok <- !is.null(wynik) && (wynik$status_code == 200 || (wynik$status_code == 404 && grepl("api.nbp.pl", url)))
    # bip.nik.gov.pl czasem zwraca strone ochrony przed botami zamiast PDF
    if (ok && grepl("\\.pdf$", plik) && !identical(rawToChar(wynik$content[1:4]), "%PDF")) ok <- FALSE
    if (ok) break
    Sys.sleep(3 * proba)
  }
  if (!ok) {
    if (grepl("eurostat", url)) { cat("POMINIETO (niedostepny, plik opcjonalny):", url, "\n"); return(invisible(NULL)) }
    stop("nie udalo sie pobrac ", url)
  }
  writeBin(wynik$content, f)
  fr <- rejestr(kat); nowy <- !file.exists(fr)
  wiersz <- data.frame(plik = plik, url = url, pobrano_utc = format(Sys.time(), "%Y-%m-%dT%H:%M:%SZ", tz = "UTC"),
                       http = wynik$status_code, bajty = length(wynik$content), sha256 = sha(f))
  write.table(wiersz, fr, sep = ",", row.names = FALSE, col.names = nowy, append = !nowy, qmethod = "double")
  cat(wynik$status_code, length(wynik$content), url, "\n")
  invisible(f)
}

zr <- read.csv(file.path(ROOT, "excel_R", "zrodla.csv"), stringsAsFactors = FALSE)
for (i in seq_len(nrow(zr))) {
  url <- gsub("{DO}", format(KONIEC), zr$url[i], fixed = TRUE)
  pobierz(zr$katalog[i], zr$plik[i], url, wymus = opcja("--odswiez") || (opcja("--aktualizuj") && zr$aktualizuj[i] == 1))
}

# kursy NBP, tabela A, 2002 -> KONIEC: cale tabele, odcinki <= 93 dni (limit API), w obrebie roku kalendarzowego
start <- as.Date("2002-01-01")
while (start <= KONIEC) {
  kon <- min(as.Date(paste0(format(start, "%Y"), "-12-31")), start + 92, KONIEC)
  pobierz("pakiet0/dane_surowe", sprintf("nbp/tabA_%s_%s.json", start, kon),
          sprintf("https://api.nbp.pl/api/exchangerates/tables/a/%s/%s/?format=json", start, kon),
          wymus = opcja("--odswiez"))
  start <- kon + 1
}
cat("gotowe; koniec okresu:", format(KONIEC), "\n")
