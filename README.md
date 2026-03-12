# 🥋 Karate Verseny Ütemező

Streamlit-alapú versenymenetrend-generáló karate versenyekhez.

## Telepítés és indítás

```bash
# 1. Függőségek telepítése
pip install -r requirements.txt

# 2. App indítása
streamlit run app.py
```

A böngésző automatikusan megnyílik: http://localhost:8501

## Használat

1. **Feltöltés** — töltsd fel a `kategoria_k.xlsx` fájlt (EDDIG NEVEZETTEK SZÁMA oszlopokkal)
2. **Időzítés áttekintése** — a táblázatban módosíthatod az időbecsléseket, 0-ra állítva kihagyod a kategóriát
3. **Generálás** — kattints az "Ütemezés generálása" gombra
4. **Letöltés** — töltsd le a kész `karate_menetrend.xlsx` fájlt

## Konfigurálható paraméterek (bal oldalsáv)

| Paraméter | Leírás | Alapértelmezett |
|---|---|---|
| Tatamik száma | Párhuzamos tatamik | 7 |
| Kezdés | Verseny kezdete | 09:00 |
| Szünet | Szünet ideje | 12:00–12:15 |
| Puffer | Szünet kategóriák között | 5 perc |
| Max fő/tatami | Bracket-split határ | 16 |
| B-kata minimum | B szintű kata minimum idő | 35 perc |
| A-kata minimum | A szintű kata minimum idő | 20 perc |
| Kumite minimum | Kumite minimum idő (kis mezőny) | 15 perc |
| Nagy C-kata ráta | Perc/fő >16 főnél | 3.3 |

## Output Excel (3 lap)

- **Lista** — összes slot időrendben, tatami szerinti szűréssel
- **Menetrend** — Gantt-szerű vizuális ütemterv, minden tatami egy oszlop
- **Összesítő** — tatami terhelés, korcsoport timeline

## Bemeneti fájl formátuma

Az Excel fájlnak az alábbi fejléceket kell tartalmaznia:

| FIÚ / FÉRFI KATA | EDDIG NEVEZETTEK SZÁMA | FIÚ / FÉRFI KUMITE | EDDIG NEVEZETTEK SZÁMA | LÁNY / NŐI KATA | EDDIG NEVEZETTEK SZÁMA | LÁNY / NŐI KUMITE | EDDIG NEVEZETTEK SZÁMA |
