

# Karate Verseny Ütemező – Felhasználói kézikönyv

**v2.0 · 2025** 

Ez a dokumentum a Karate Verseny Ütemező Streamlit-alkalmazás teljes leírását tartalmazza, részletezve az ütemezési logikát, a paramétereket és a bemeneti fájl követelményeit.

---

## 1. Áttekintés

A Karate Verseny Ütemező egy böngészőalapú eszköz, amely automatikusan generál optimalizált versenymenetrendet.

**A rendszer folyamata:**

* Beolvassa a kategória-fájlt (`kategoria_k.xlsx`).


* Megbecsüli a kategóriák időigényét beépített szabályok alapján.


* Lehetővé teszi a szervező számára az időbecslések felülírását, kategóriák összevonását vagy kizárását.


* Optimalizált ütemtervet készít a rendelkezésre álló tatamikra.


* Az eredményt letölthető Excel-fájlba exportálja (Lista, Menetrend, Összesítő lapok).



> 💡 Az alkalmazás nem helyettesíti a szakmai döntéshozatalt — az időbecslések kiindulópontok.
> 
> 

---

## 2. Kategóriák és Korcsoportok

2.1 Fegyvernemek és szintek 

| Típus | Szint | Leírás |
| --- | --- | --- |
| **Kata** | C-Kata | Kezdő szint (8–10 kyu), nagy létszámú csoportok.

 |
|  | B-Kata | Középhaladó szint (5–7 kyu).

 |
|  | A-Kata | Haladó szint (barna/fekete öv), leghosszabb időigény.

 |
|  | Shikodachi / Technik | 5–7 évesek bemutató kategóriája, C-szintként kezelve.

 |
|  | TEAM kata | Csapatkata, külön időzítési táblázat alapján.

 |
| **Kumite** | C-Kumite | Kezdő szint, 1 perces mérkőzések.

 |
|  | B-Kumite | Középhaladó, 1–1,5 perces mérkőzések.

 |
|  | A-Kumite | Haladó szint, WKF-szabványú idők.

 |
|  | Szivacs kumite | Gyermek mérkőzések, alacsony per-főnkénti idő.

 |
|  | Technik kumite | Technikai szintű kumite kezdőknek.

 |

2.2 Korcsoportok 

A rendszer a 05 (4–5 évesek) korcsoporttól a FELNŐTT és 35+ (masters) szintekig mindent felismer . Az ütemező "youngest-first" elvet követ, tehát a legfiatalabbakkal kezd.

---

3. Bemeneti fájl formátuma 

A fájlnak (`kategoria_k.xlsx`) az alábbi fejléc-struktúrát kell tartalmaznia:

* 
**FIÚ / FÉRFI KATA** 


* 
**FIÚ / FÉRFI KUMITE** 


* 
**LÁNY / NŐI KATA** 


* 
**LÁNY / NŐI KUMITE** 



Minden blokkban két oszlop van: a kategória neve és az "EDDIG NEVEZETTEK SZÁMA" oszlop. Csak a 0-nál nagyobb létszámú kategóriák kerülnek feldolgozásra.

---

4. Időzítési Logika 

4.1 Kata időzítés (Egyéni) 

* 
**C-Kata:** 1–16 főig táblázat alapján (pl. 4 fő = 7 perc, 16 fő = 45 perc). 16 fő felett: $45 + (\text{fő} - 16) \times 3,3$ perc.


* 
**B-Kata:** Táblázatból indul, de slot minimum érvényesül. 16 fő felett 2,3 perc/fő.


* 
**A-Kata:** Hasonló a B-katához, de saját slot minimummal dolgozik.



4.2 Kumite időzítés 

Az idő a korcsoport és a versenyzőszám alapján dől el:

* 
**05–09 évesek (C):** 3,5 perc/meccs.


* 
**Kadet (14-15):** 5,0 perc/meccs.


* 
**Felnőtt (18+):** 6,0 perc/meccs.



> 💡 A "slot minimum" minden esetben érvényesül, ha a számított érték alacsonyabb lenne.
> 
> 

---

5. Ütemezési Szabályok 

* 
**Bracket split:** Ha a létszám meghaladja a maximumot (alapértelmezett: 16 fő), a rendszer párhuzamos csoportokra bontja a kategóriát.


* 
**Kata → Kumite sorrend:** Egy korcsoportban a kumite csak akkor kezdődhet, ha az összes kata kategória befejeződött.


* 
**Tatami-hozzárendelés:** Earliest-free-first algoritmus (a leghamarabb szabad tatamira oszt be).


* 
**Szünet:** Az ebédszünet alatt egyetlen tatamin sem indulhat kategória.



---

6. Kategória-kezelés a felületen 

1. 
**Időbecslés felülírása:** Az "Idő (perc)" oszlop közvetlenül szerkeszthető.


2. 
**Kizárás:** Ha az idő értéke 0, a kategória kikerül az ütemezésből.


3. 
**Összevonás:** Az "Összevon" oszlopba azonos azonosítót írva több kategória egyetlen blokként futtatható. A rendszer ilyenkor összeadja a létszámot és újraszámolja az időt.



---

7. Telepítés és Indítás 

**Helyi futtatás:**

1. Python 3.9+ telepítése.


2. 
`pip install -r requirements.txt`.


3. 
`streamlit run app.py`.



**Szükséges csomagok:** `streamlit`, `pandas`, `openpyxl`.

---

Szeretné, hogy a fenti dokumentációból készítsek egy rövidebb, "Puskát" a versenybírók számára?