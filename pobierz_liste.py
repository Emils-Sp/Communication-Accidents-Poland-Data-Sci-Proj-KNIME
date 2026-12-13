# Pobiera z SAOS LISTĘ orzeczeń (bez treści) i zapisuje ją do pliku CSV, który otwierasz w Excelu.
# Uruchomienie: python pobierz_liste.py
import csv, json, time, urllib.parse, urllib.request

# 1. KRYTERIA: to samo, co wpisujesz w wyszukiwarce SAOS
KRYTERIA = {
    "all": '"wypadku komunikacyjnego" zadośćuczynienie',  # szukane słowa (cudzysłów = dokładna fraza)
    "courtType": "COMMON",                                 # tylko sądy powszechne
    "judgmentDateFrom": "2024-01-01",                      # od kiedy
    "judgmentDateTo": "2024-12-31",                        # do kiedy
}

# 2. POBIERANIE: SAOS oddaje wyniki stronami po 100
wiersze = []
strona = 0
while True:
    adres = "https://www.saos.org.pl/api/search/judgments?" + urllib.parse.urlencode(
        dict(KRYTERIA, pageSize=100, pageNumber=strona))
    odpowiedz = json.loads(urllib.request.urlopen(adres, timeout=90).read().decode("utf-8"))
    for o in odpowiedz["items"]:
        sprawa = (o.get("courtCases") or [{}])[0]
        wydzial = o.get("division") or {}
        wiersze.append({
            "sygnatura": sprawa.get("caseNumber", ""),
            "sad": (wydzial.get("court") or {}).get("name", ""),
            "wydzial": wydzial.get("name", ""),
            "data": o.get("judgmentDate", ""),
            "rodzaj": o.get("judgmentType", ""),          # SENTENCE = wyrok, DECISION = postanowienie
            "slowa_kluczowe": " | ".join(o.get("keywords") or []),
            "link": "https://www.saos.org.pl/judgments/" + str(o.get("id")),
        })
    print("strona", strona, "- razem", len(wiersze), "z", odpowiedz["info"]["totalResults"])
    if len(odpowiedz["items"]) < 100 or strona >= 9:     # koniec wyników (SAOS nie oddaje dalej niż ok. 1000)
        break
    strona += 1
    time.sleep(1)                                          # nie męczymy serwera SAOS

# 3. ZAPIS: CSV z separatorem ";" otwiera się w polskim Excelu od razu w kolumnach
with open("lista_saos.csv", "w", encoding="utf-8-sig", newline="") as plik:
    zapis = csv.DictWriter(plik, fieldnames=list(wiersze[0]), delimiter=";")
    zapis.writeheader()
    zapis.writerows(wiersze)
print("Zapisano lista_saos.csv:", len(wiersze), "orzeczeń")
