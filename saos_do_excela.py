#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
SAOS -> jeden czytelny plik do Excela (wyroki o zadośćuczynienie po wypadkach komunikacyjnych).

Co robi:
  1. Szuka w SAOS pełnotekstowo (te same zapytania co przy budowie bazy Gavelo):
     sądy powszechne, frazy o wypadku + słowo "zadośćuczynienie".
  2. Zostawia tylko WYROKI w sprawach cywilnych (repertoria C, Ca, ACa).
  3. Pobiera treść, usuwa duplikaty, wstępnie ocenia, czy to wypadek komunikacyjny ze szkodą na osobie,
     i wyciąga z sentencji kwotę zadośćuczynienia (orientacyjnie, regułami, bez modelu językowego).
  4. Zapisuje:
       <wyjscie>.csv         tabela do Excela (UTF-8 z BOM, separator ";"), jeden wiersz = jeden wyrok
       <wyjscie>.xlsx        to samo jako Excel z filtrami (tylko jeśli jest zainstalowany openpyxl)
       <wyjscie>_teksty.jsonl  pełne teksty (do dalszej pracy, np. ekstrakcji)
     Odrzucone wyroki NIE znikają: mają w kolumnie "do_odrzucenia" powód. W Excelu wystarczy filtr.

Nic nie kosztuje: SAOS jest darmowe, skrypt nie używa żadnego klucza API.
Python 3.8+, bez dodatkowych bibliotek (openpyxl opcjonalnie: pip install openpyxl).

Przykłady:
    python saos_do_excela.py --sprawdz                         # tylko ile jest wyników w SAOS (1-2 min)
    python saos_do_excela.py --limit 30                        # mała próbka na test (30 wyroków)
    python saos_do_excela.py --od 2024-01-01 --do 2026-12-31   # wszystko z tych lat
    python saos_do_excela.py --z-pliku wypadki_pelne.jsonl     # bez pobierania: zamienia już pobrane wyroki na Excel
Ctrl+C i ponowne uruchomienie = wznowienie (pobrane treści są w pliku *_teksty.jsonl).
"""
import argparse, csv, html, json, os, re, sys, time, urllib.error, urllib.parse, urllib.request
from datetime import date, timedelta

API = "https://www.saos.org.pl/api"
ZAPYTANIA = [
    '"wypadku komunikacyjnego" zadośćuczynienie',      # SAOS odmienia słowa, więc to łapie też "wypadek komunikacyjny"
    '"zdarzenia drogowego" zadośćuczynienie',
    '"posiadaczy pojazdów mechanicznych" zadośćuczynienie',
]
REPERTORIA = {"C", "Ca", "ACa"}
MAKS_OKNO = 1000      # SAOS nie oddaje dalekich stron wyników, więc dzielimy daty na mniejsze okna
PAUZA = 0.4

# ------------------------------------------------------------------ HTTP
def get(path, params=None, proby=5):
    url = API + path + ("?" + urllib.parse.urlencode(params) if params else "")
    for i in range(proby):
        try:
            req = urllib.request.Request(url, headers={"Accept": "application/json",
                                                       "User-Agent": "Mozilla/5.0 (badanie naukowe; saos_do_excela)"})
            with urllib.request.urlopen(req, timeout=90) as r:
                out = json.loads(r.read().decode("utf-8"))
            time.sleep(PAUZA)
            return out
        except (urllib.error.URLError, OSError, ValueError) as e:
            czekaj = 10 * (i + 1)
            print(f"   ! SAOS nie odpowiada ({e.__class__.__name__}), czekam {czekaj} s...", flush=True)
            time.sleep(czekaj)
    return None

def liczba(params):
    r = get("/search/judgments", dict(params, pageSize=10, pageNumber=0))
    return int(((r or {}).get("info") or {}).get("totalResults", -1))

def okna(params, od, do, n):
    out = []
    def dziel(a, b, k):
        if k <= 0:
            return
        if k <= MAKS_OKNO or a == b:
            out.append((a, b, k)); return
        s = a + (b - a) // 2
        for x, y in ((a, s), (s + timedelta(days=1), b)):
            dziel(x, y, liczba(dict(params, judgmentDateFrom=x.isoformat(), judgmentDateTo=y.isoformat())))
    dziel(od, do, n)
    return out

# ------------------------------------------------------------------ pomocnicze
def sygnatura(it):
    cc = it.get("courtCases") or []
    return ((cc[0].get("caseNumber") if cc else "") or "").strip()

def repertorium(sygn):
    m = re.match(r"^\s*[IVXL]+\s+([A-Za-zĄĆĘŁŃÓŚŹŻąćęłńóśźż\-]+)", sygn or "")
    return m.group(1) if m else ""

def czysty_tekst(t):
    t = re.sub(r"<!--.*?-->", "", t or "", flags=re.S)
    t = re.sub(r"<(br|/p|/h\d|/tr|/div|/li)[^>]*>", "\n", t, flags=re.I)
    t = re.sub(r"<[^>]+>", " ", t)
    t = html.unescape(t).replace("\xa0", " ")
    t = re.sub(r"[ \t]+", " ", t)
    return re.sub(r"\n\s*\n+", "\n", t).strip()

UZ = re.compile(r"\n\s*U\s*Z\s*A\s*S\s*A\s*D\s*N\s*I\s*E", re.I)
def podziel_tekst(t):
    m = UZ.search("\n" + t)
    return (t[:max(0, m.start() - 1)].strip(), t[m.start():].strip()) if m else (t, "")

def typ_sadu(nazwa):
    n = (nazwa or "").lower()
    return "SA" if "apelacyjny" in n else "SO" if "okręgowy" in n else "SR" if "rejonowy" in n else "?"

def norm_sygn(s):
    """'I A Ca 1356/11' i 'I ACa 1356/11' to ta sama sygnatura."""
    s = re.sub(r"\s+", " ", (s or "").strip())
    return re.sub(r"\b([A-Z])\s+(C[a-z]*)\b", r"\1\2", s)

# ------------------------------------------------------------------ ocena treści (reguły, bez modelu)
WYPADEK = re.compile(r"wypadk\w* komunikacyjn|wypadk\w* drogow|zdarzeni\w* drogow|kolizj\w* drogow|potrąc\w*|"
                     r"kieruj\w* (pojazdem|samochodem)|posiadacz\w* pojazd|ubezpieczeni\w* OC|\bOC\b|"
                     r"Ubezpieczeniowy Fundusz Gwarancyjny|\bUFG\b|motocykl|rowerzyst|pieszy|pieszej|pasażer", re.I)
SZKODA_OSOBA = re.compile(r"obraże[nń]|urazu?\b|urazów|uszczerb|zmarł|śmier[cć]|zgon|krzywd|leczeni|"
                          r"rozstr[oó]j\w* zdrowia|kalectw|niepełnospraw|cierpie[nń]", re.I)
ZADOSC = re.compile(r"zadośćuczynieni", re.I)
POJAZD_MIENIE = re.compile(r"pojazdu zastępczego|samochodu zastępczego|napraw\w* (pojazdu|samochodu)|kosztorys|"
                           r"szkod\w* całkowit|wartoś\w* (rynkow\w* )?(pojazdu|samochodu)|holowani|"
                           r"utrat\w* wartości handlowej|autocasco", re.I)
REGRES = re.compile(r"\bregres\w*|roszczeni\w* zwrotn|art\.?\s*828 k\.?c|wstąpi\w* w prawa", re.I)

KWOTA = r"(\d{1,3}(?:[ .]\d{3})+|\d+)(?:[,.](\d{2}))?\s*(?:\([^)]{0,150}\)\s*)?(?:zł|złotych|PLN)"
KWOTA_LUZNA = r"(\d{1,3}(?:[ .]\d{3})+|\d+)(?:[,.](\d{2}))?"    # po słowie "kwotę" waluta bywa daleko albo jej brak
ZADOSC_KWOTA = [
    re.compile(KWOTA + r"[^.;]{0,120}?tytułem\s+(?:częściowego\s+|dalszego\s+)?zadośćuczynieni", re.I | re.S),   # "kwotę 50.000 zł tytułem zadośćuczynienia"
    re.compile(r"tytułem\s+(?:częściowego\s+|dalszego\s+)?zadośćuczynieni\w*[^.;]{0,60}?kwot[eęy]\s*" + KWOTA_LUZNA, re.I | re.S),
    re.compile(r"zadośćuczynieni\w*[^.;]{0,60}?(?:w\s+kwocie|w\s+wysokości)\s*" + KWOTA_LUZNA, re.I | re.S),
]
ZASADZA = re.compile(r"zasądza[^;]{0,250}?kwot[eęy]\s*" + KWOTA_LUZNA + r"([^;]{0,200})", re.I | re.S)

def na_liczbe(cale, grosze):
    try:
        return float(re.sub(r"[ .]", "", cale)) + (int(grosze) / 100 if grosze else 0)
    except ValueError:
        return None

def kwoty_zadosc(sentencja):
    out = []
    for wz in ZADOSC_KWOTA:
        for m in wz.finditer(sentencja or ""):
            v = na_liczbe(m.group(1), m.group(2))
            if v and 100 <= v <= 10_000_000 and v not in out:
                out.append(v)
    return out

def zasadzone_razem(sentencja):
    """Suma kwot z punktów "zasądza ... kwotę", bez kosztów procesu i opłat. Orientacyjnie."""
    suma = 0.0
    for m in ZASADZA.finditer(sentencja or ""):
        ogon = (m.group(3) or "")[:120].lower()
        poczatek = m.group(0)[:200].lower()
        if re.search(r"koszt|opłat|wydatk|zastępstw", ogon + poczatek):
            continue
        if re.search(r"na rzecz (pozwan|skarbu)", poczatek):
            continue
        v = na_liczbe(m.group(1), m.group(2))
        if v and v < 10_000_000:
            suma += v
    return round(suma, 2) if suma else ""

def wynik_sentencji(sent, instancja):
    s = (sent or "").lower()
    if instancja == "II":
        if re.search(r"oddala apelacj", s) and not re.search(r"zmienia", s):
            return "apelacja oddalona"
        if re.search(r"zmienia", s):
            return "wyrok zmieniony"
        if re.search(r"uchyla", s):
            return "wyrok uchylony"
        return "?"
    zas, odd = bool(re.search(r"zasądza", s)), bool(re.search(r"oddala powództwo", s))
    if zas and odd:
        return "częściowo uwzględnione"
    if zas:
        return "uwzględnione"
    if odd:
        return "oddalone"
    if re.search(r"umarza", s):
        return "umorzone"
    return "?"

def ocena(sent, uzas):
    tekst = (sent or "") + "\n" + (uzas or "")
    n_wyp = len(WYPADEK.findall(tekst))
    n_osoba = len(SZKODA_OSOBA.findall(tekst))
    n_mienie = len(POJAZD_MIENIE.findall(tekst))
    if not (uzas or "").strip():
        powod = "brak uzasadnienia"
    elif n_wyp == 0:
        powod = "brak śladu wypadku komunikacyjnego"
    elif not ZADOSC.search(tekst) and n_osoba == 0:
        powod = "brak szkody na osobie"
    elif not ZADOSC.search(sent or "") and n_osoba == 0 and n_mienie >= 2:
        powod = "tylko szkoda w pojeździe/mieniu"
    elif REGRES.search(tekst[:6000]) and not ZADOSC.search(sent or ""):
        powod = "prawdopodobnie regres ubezpieczyciela"
    else:
        powod = ""
    return powod, n_wyp, n_osoba, n_mienie

# ------------------------------------------------------------------ rekord
def rekord_z_saos(d):
    tekst = czysty_tekst(d.get("textContent") or "")
    sent, uzas = podziel_tekst(tekst)
    cc = (d.get("division") or {}).get("court") or {}
    s = sygnatura(d)
    return dict(id=d.get("id"), sygnatura=s, sad=cc.get("name"), wydzial=(d.get("division") or {}).get("name"),
                data=d.get("judgmentDate"), rodzaj=d.get("judgmentType"),
                przepisy=" | ".join((r.get("text") or "") for r in d.get("referencedRegulations") or []),
                slowa_kluczowe=" | ".join(d.get("keywords") or []), sentencja=sent, uzasadnienie=uzas)

def rekord_z_pliku(r):
    """Format wypadki.jsonl / wypadki_pelne.jsonl z budowy bazy Gavelo albo plik *_teksty.jsonl z tego skryptu."""
    return dict(id=r.get("id"), sygnatura=r.get("sygnatura"), sad=r.get("sad"), wydzial=r.get("wydzial"),
                data=r.get("data"), rodzaj=r.get("rodzaj"), przepisy=r.get("przepisy_powolane", r.get("przepisy", "")),
                slowa_kluczowe=r.get("slowa_kluczowe", ""), sentencja=r.get("sentencja", ""),
                uzasadnienie=r.get("uzasadnienie", ""))

KOLUMNY = ["sygnatura", "sad", "typ_sadu", "instancja", "wydzial", "data", "rok", "rodzaj", "wynik",
           "kwota_zadoscuczynienia", "wszystkie_kwoty_zadoscuczynienia", "zasadzone_razem_bez_kosztow", "do_odrzucenia", "duplikat",
           "slady_wypadku", "slady_szkody_na_osobie", "slady_szkody_w_pojezdzie", "art_445_446_kc",
           "slowa_kluczowe_saos", "link", "id_saos"]

def wiersz(r):
    sygn = r["sygnatura"] or ""
    rep = repertorium(sygn)
    inst = "I" if rep == "C" else "II" if rep in ("Ca", "ACa") else "?"
    powod, n_wyp, n_osoba, n_mienie = ocena(r["sentencja"], r["uzasadnienie"])
    if r.get("rodzaj") and r["rodzaj"] != "SENTENCE":
        powod = powod or "to nie wyrok (" + r["rodzaj"] + ")"
    kw = kwoty_zadosc(r["sentencja"])
    pl = r.get("przepisy") or ""
    return {"sygnatura": sygn, "sad": r["sad"], "typ_sadu": typ_sadu(r["sad"]), "instancja": inst,
            "wydzial": r["wydzial"], "data": r["data"], "rok": (r["data"] or "")[:4],
            "rodzaj": "wyrok" if r.get("rodzaj") == "SENTENCE" else (r.get("rodzaj") or ""),
            "wynik": wynik_sentencji(r["sentencja"], inst),
            "kwota_zadoscuczynienia": kw[0] if kw else "",
            "wszystkie_kwoty_zadoscuczynienia": " | ".join(f"{v:.2f}".replace(".", ",") for v in kw),
            "zasadzone_razem_bez_kosztow": zasadzone_razem(r["sentencja"]) if inst == "I" else "",
            "do_odrzucenia": powod, "duplikat": "",
            "slady_wypadku": n_wyp, "slady_szkody_na_osobie": n_osoba, "slady_szkody_w_pojezdzie": n_mienie,
            "art_445_446_kc": "tak" if re.search(r"art\. 44[56]\b", pl) else "nie",
            "slowa_kluczowe_saos": r.get("slowa_kluczowe") or "",
            "link": f"https://www.saos.org.pl/judgments/{r['id']}", "id_saos": r["id"]}

def oznacz_duplikaty(wiersze):
    """Ten sam wyrok (ta sama sygnatura, sąd i data) bywa w SAOS dwa razy. Zostawiamy pierwszy, resztę oznaczamy."""
    widziane = {}
    for w in wiersze:
        k = (norm_sygn(w["sygnatura"]), w["sad"], w["data"])
        if k in widziane:
            w["duplikat"] = "duplikat " + str(widziane[k])
            w["do_odrzucenia"] = w["do_odrzucenia"] or "duplikat"
        else:
            widziane[k] = w["id_saos"]

# ------------------------------------------------------------------ zapis
def zapisz(wiersze, wyjscie):
    wiersze.sort(key=lambda w: (w["do_odrzucenia"] != "", w["data"] or ""), reverse=False)
    p_csv = wyjscie + ".csv"
    with open(p_csv, "w", encoding="utf-8-sig", newline="") as f:
        wr = csv.DictWriter(f, fieldnames=KOLUMNY, delimiter=";")
        wr.writeheader()
        for w in wiersze:
            w2 = dict(w)
            for k in ("kwota_zadoscuczynienia", "zasadzone_razem_bez_kosztow"):
                if isinstance(w2[k], float):
                    w2[k] = f"{w2[k]:.2f}".replace(".", ",")
            wr.writerow(w2)
    print(f"Zapisano {p_csv}")
    try:
        import openpyxl
        from openpyxl.styles import Font
    except ImportError:
        print("(openpyxl nie jest zainstalowany, więc bez .xlsx. CSV otworzysz w Excelu dwuklikiem.)")
        return
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = "wyroki"
    ws.append(KOLUMNY)
    for c in ws[1]:
        c.font = Font(bold=True)
    for w in wiersze:
        ws.append([w[k] for k in KOLUMNY])
        ws.cell(ws.max_row, KOLUMNY.index("link") + 1).hyperlink = w["link"]
    ws.auto_filter.ref = ws.dimensions
    ws.freeze_panes = "B2"
    szer = {"sygnatura": 18, "sad": 34, "wydzial": 22, "data": 11, "wynik": 20, "kwota_zadoscuczynienia": 14,
            "wszystkie_kwoty_zadoscuczynienia": 22, "zasadzone_razem_bez_kosztow": 14, "do_odrzucenia": 30, "slowa_kluczowe_saos": 30, "link": 40}
    for i, k in enumerate(KOLUMNY, 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = szer.get(k, 10)
        if k in ("kwota_zadoscuczynienia", "zasadzone_razem_bez_kosztow"):
            for (c,) in ws.iter_rows(min_row=2, min_col=i, max_col=i):
                c.number_format = '#,##0" zł"'
    wb.save(wyjscie + ".xlsx")
    print(f"Zapisano {wyjscie}.xlsx")

def wczytaj_jsonl(p):
    out = []
    if os.path.exists(p):
        for l in open(p, encoding="utf-8"):
            if l.strip():
                try:
                    out.append(json.loads(l))
                except json.JSONDecodeError:
                    pass
    return out

# ------------------------------------------------------------------ pobieranie
def kandydaci(od, do, limit):
    kand = {}
    for q in ZAPYTANIA:
        params = {"courtType": "COMMON", "all": q}
        n = liczba(dict(params, judgmentDateFrom=od.isoformat(), judgmentDateTo=do.isoformat()))
        print(f"  {q}: w SAOS {n}", flush=True)
        for a, b, k in okna(params, od, do, n):
            for strona in range(-(-min(k, MAKS_OKNO) // 100)):
                r = get("/search/judgments", dict(params, judgmentDateFrom=a.isoformat(), judgmentDateTo=b.isoformat(),
                                                  pageSize=100, pageNumber=strona))
                items = (r or {}).get("items", [])
                for it in items:
                    if it.get("judgmentType") == "SENTENCE" and repertorium(sygnatura(it)) in REPERTORIA:
                        kand.setdefault(str(it["id"]), q)
                        if limit and len(kand) >= limit:
                            return kand
                if len(items) < 100:
                    break
        print(f"     po tym zapytaniu wyroków cywilnych (C/Ca/ACa) razem: {len(kand)}", flush=True)
    return kand

def main():
    ap = argparse.ArgumentParser(description="SAOS -> Excel: wyroki o zadośćuczynienie po wypadkach komunikacyjnych")
    ap.add_argument("--od", default="2000-01-01")
    ap.add_argument("--do", default=date.today().isoformat())
    ap.add_argument("--limit", type=int, default=0, help="najwyżej tyle wyroków (0 = wszystkie)")
    ap.add_argument("--wyjscie", default="wyroki_wypadki")
    ap.add_argument("--z-pliku", help="nie pobieraj z SAOS, tylko przerób istniejący plik .jsonl")
    ap.add_argument("--sprawdz", action="store_true", help="tylko liczby wyników w SAOS")
    a = ap.parse_args()
    od, do = date.fromisoformat(a.od), date.fromisoformat(a.do)

    if a.sprawdz:
        for q in ZAPYTANIA:
            print(f"{q}: {liczba({'courtType': 'COMMON', 'all': q, 'judgmentDateFrom': a.od, 'judgmentDateTo': a.do})}")
        print("To liczby WSZYSTKICH orzeczeń (też postanowień, spraw karnych itd.). Zapytania częściowo się pokrywają.")
        return

    if a.z_pliku:
        rekordy = [rekord_z_pliku(r) for r in wczytaj_jsonl(a.z_pliku)]
        if a.limit:
            rekordy = rekordy[:a.limit]
    else:
        p_teksty = a.wyjscie + "_teksty.jsonl"
        juz = {str(r["id"]): r for r in wczytaj_jsonl(p_teksty)}
        print("Szukam w SAOS...", flush=True)
        kand = kandydaci(od, do, a.limit)
        zostalo = [i for i in kand if i not in juz]
        print(f"Wyroków do pobrania: {len(zostalo)} (już pobranych: {len(juz)})", flush=True)
        with open(p_teksty, "a", encoding="utf-8") as f:
            for n, i in enumerate(zostalo, 1):
                d = ((get(f"/judgments/{i}") or {}).get("data")) or {}
                if not d:
                    print(f"   ! {i}: brak danych, spróbuję przy następnym uruchomieniu"); continue
                r = rekord_z_saos(d); r["zapytanie"] = kand[i]
                f.write(json.dumps(r, ensure_ascii=False) + "\n"); f.flush()
                juz[i] = r
                if n % 25 == 0 or n == len(zostalo):
                    print(f"   {n}/{len(zostalo)}  {r['sygnatura']}  {r['data']}", flush=True)
        rekordy = [rekord_z_pliku(juz[i]) for i in kand if i in juz]

    wiersze = [wiersz(r) for r in rekordy]
    oznacz_duplikaty(wiersze)
    zapisz(wiersze, a.wyjscie)
    dobre = [w for w in wiersze if not w["do_odrzucenia"]]
    from collections import Counter
    print(f"\nWyroków: {len(wiersze)}, do analizy: {len(dobre)}, z kwotą zadośćuczynienia w sentencji: "
          f"{sum(1 for w in dobre if w['kwota_zadoscuczynienia'] != '')}")
    for k, v in Counter(w["do_odrzucenia"] for w in wiersze if w["do_odrzucenia"]).most_common():
        print(f"   odrzucone: {k}: {v}")

if __name__ == "__main__":
    main()
