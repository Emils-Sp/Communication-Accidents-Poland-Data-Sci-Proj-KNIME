# Robi "surową" bazę: tylko to, co przyszło z SAOS przy pobieraniu, bez niczego, co dodaliśmy później
# (bez filtra, ocen modelu, kwot, waloryzacji). Układ pól jak w odpowiedzi API SAOS (/api/judgments/{id}).
# Uruchomienie: python surowa_baza.py
import json

WEJSCIE = r"..\gavelo_ekstrakcja\wypadki_pelne.jsonl"   # wszystkie 13 344 wyroki z pobrania
WYJSCIE = "surowa_baza_saos.json"

licznik = 0
with open(WEJSCIE, encoding="utf-8") as we, open(WYJSCIE, "w", encoding="utf-8") as wy:
    wy.write("[\n")
    for linia in we:
        if not linia.strip():
            continue
        r = json.loads(linia)
        wyrok = {
            "id": r["id"],
            "href": r["url"],
            "courtType": "COMMON",
            "courtCases": [{"caseNumber": r["sygnatura"]}],
            "judgmentType": r["rodzaj"],
            "judgmentDate": r["data"],
            "division": {"name": r["wydzial"], "court": {"name": r["sad"]}},
            "keywords": [k for k in (r.get("slowa_kluczowe") or "").split(" | ") if k],
            "referencedRegulations": [{"text": t} for t in (r.get("przepisy_powolane") or "").split(" | ") if t],
            "textContent": (r.get("sentencja") or "") + "\n" + (r.get("uzasadnienie") or ""),
        }
        wy.write(("" if licznik == 0 else ",\n") + json.dumps(wyrok, ensure_ascii=False))
        licznik += 1
    wy.write("\n]\n")
print("Zapisano", WYJSCIE, "-", licznik, "wyroków")
