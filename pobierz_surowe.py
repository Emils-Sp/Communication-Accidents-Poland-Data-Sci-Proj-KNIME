# Pobiera z SAOS surowe wyroki o zadośćuczynienie po wypadkach komunikacyjnych.
# Każdy wyrok zapisany bez zmian, w oryginalnym JSON-ie z API SAOS (jedna linia = jeden wyrok).
# Uruchomienie: python pobierz_surowe.py    (przerwane? uruchom ponownie, dokończy od miejsca przerwania)
import calendar, json, os, time, urllib.request, urllib.parse
from concurrent.futures import ThreadPoolExecutor
from datetime import date

# ---------------- KRYTERIA
FRAZY = [
    '"wypadku komunikacyjnego" zadośćuczynienie',
    '"zdarzenia drogowego" zadośćuczynienie',
    '"posiadaczy pojazdów mechanicznych" zadośćuczynienie',
]
SADY = "COMMON"                      # sądy powszechne
REPERTORIA = ["C", "Ca", "ACa"]      # sprawy cywilne: I instancja i apelacje
ROK_OD, ROK_DO = 2000, date.today().year

LISTA = "lista_id.json"              # znalezione id (żeby po przerwaniu nie szukać od nowa)
WYNIK = "surowe_wyroki_saos.jsonl"   # surowe wyroki


def zapytaj(sciezka, parametry=None):
    """Jedno zapytanie do API SAOS. Gdy SAOS nie odpowiada, czeka i próbuje znowu."""
    adres = "https://www.saos.org.pl/api" + sciezka + ("?" + urllib.parse.urlencode(parametry) if parametry else "")
    for proba in range(30):
        try:
            z = urllib.request.Request(adres, headers={"Accept": "application/json"})
            return json.loads(urllib.request.urlopen(z, timeout=90).read().decode("utf-8"))
        except Exception as e:
            print("   SAOS nie odpowiada (", e, "), czekam minutę...")
            time.sleep(60)
    raise SystemExit("SAOS nie działa od pół godziny. Uruchom skrypt później, dokończy od miejsca przerwania.")


def repertorium(sygnatura):
    # "I ACa 1356/11" -> "ACa"
    czesci = sygnatura.split()
    return czesci[1] if len(czesci) > 1 else ""


# ---------------- KROK 1: wyszukiwanie (miesiąc po miesiącu, bo SAOS oddaje najwyżej ok. 1000 wyników na zapytanie)
def znajdz_id():
    if os.path.exists(LISTA):
        return json.load(open(LISTA, encoding="utf-8"))
    znalezione = {}
    for fraza in FRAZY:
        for rok in range(ROK_OD, ROK_DO + 1):
            for mies in range(1, 13):
                od = date(rok, mies, 1)
                do = date(rok, mies, calendar.monthrange(rok, mies)[1])   # ostatni dzień miesiąca
                strona = 0
                while True:
                    odp = zapytaj("/search/judgments", {"all": fraza, "courtType": SADY,
                                  "judgmentDateFrom": od.isoformat(), "judgmentDateTo": do.isoformat(),
                                  "pageSize": 100, "pageNumber": strona})
                    for o in odp["items"]:
                        sygn = (o.get("courtCases") or [{}])[0].get("caseNumber", "")
                        if o.get("judgmentType") == "SENTENCE" and repertorium(sygn) in REPERTORIA:
                            znalezione[str(o["id"])] = sygn          # ten sam wyrok z kilku fraz zapisze się raz
                    if len(odp["items"]) < 100:
                        break
                    strona += 1
            print(fraza, rok, "- znalezionych wyroków razem:", len(znalezione))
    json.dump(znalezione, open(LISTA, "w", encoding="utf-8"), ensure_ascii=False)
    return znalezione


# ---------------- KROK 2: pobranie każdego wyroku w całości
def main():
    ids = znajdz_id()
    juz = set()
    if os.path.exists(WYNIK):
        for linia in open(WYNIK, encoding="utf-8"):
            try:
                juz.add(str(json.loads(linia)["data"]["id"]))
            except Exception:
                pass                                                 # ucięta linia po przerwaniu
    zostalo = [i for i in ids if i not in juz]
    print("Wyroków:", len(ids), "- już pobranych:", len(juz), "- zostało:", len(zostalo))

    with open(WYNIK, "a", encoding="utf-8") as plik:
        def pobierz(i):
            return zapytaj("/judgments/" + i)                        # cała odpowiedź SAOS, bez zmian
        with ThreadPoolExecutor(max_workers=3) as pula:              # 3 naraz, żeby nie trwało dobę
            for n, odp in enumerate(pula.map(pobierz, zostalo), 1):
                plik.write(json.dumps(odp, ensure_ascii=False) + "\n")
                if n % 100 == 0:
                    plik.flush()
                    print(time.strftime("%H:%M"), "pobrano", n, "z", len(zostalo))
    print("Gotowe:", WYNIK)


main()
