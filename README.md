# Fördermitteldatenbank Crawler

Die Readme ist über KI entworfen und wird beizeiten angepasst.
Lädt Förderprogramme von [foerderdatenbank.de](https://www.foerderdatenbank.de) herunter und exportiert sie in ein frei wählbares Format.

## Voraussetzungen

```bash
pip install requests beautifulsoup4 openpyxl
pip install odfpy   # nur für ODS-Export
```

Python 3.10 oder neuer wird empfohlen.

## Verwendung

```bash
python foerdermitteldatenbankcrawler.py
```

Ein Konfigurationsfenster öffnet sich mit drei Auswahlmöglichkeiten:

1. **Suchanfrage** – welche Förderprogramme abgerufen werden sollen
2. **Exportformat** – in welchem Dateiformat das Ergebnis gespeichert wird
3. **Speicherordner** – wohin die Datei geschrieben wird

Nach dem Klick auf *Crawlen starten* läuft das Programm im Terminal und gibt den Fortschritt aus.

## Exportformate

| Format | Datei | Hinweis |
|--------|-------|---------|
| Excel | `Foerdermittel.xlsx` | Zellen mit Timeout-Fehlern werden rot markiert |
| ODS | `Foerdermittel.ods` | Benötigt `pip install odfpy` |
| SQLite | `Foerdermittel.db` | Öffenbar mit [DB Browser for SQLite](https://sqlitebrowser.org/) oder Python |
| CSV | `Foerdermittel.csv` | UTF-8 mit BOM, direkt in Excel öffenbar |

## Suchanfragen anpassen

Die verfügbaren Suchanfragen sind oben in der Datei im Dict `SUCHKONFIGURATIONEN` definiert. Eine neue Suchanfrage lässt sich durch einen weiteren Eintrag ergänzen:

```python
SUCHKONFIGURATIONEN = {
    "Mein Filter": {
        "seite1": "https://www.foerderdatenbank.de/...erste Seite...",
        "seiteN": "https://www.foerderdatenbank.de/...Seite {i}...",
        "beschreibung": "Kurze Erklärung für die UI",
    },
    # bestehende Einträge …
}
```

**Woher kommen die URLs?**

- `seite1`: Die URL, die im Browser nach dem Setzen der gewünschten Filter erscheint.
- `seiteN`: Die URL der *zweiten* Ergebnisseite. Der Teil `list%253D2` wird zu `list%253D{i}` geändert — `{i}` wird zur Laufzeit durch die jeweilige Seitenzahl ersetzt.

## Bekannte Einschränkungen

### Spaltenausrichtung
Die Website liefert für manche Förderprogramme unterschiedlich viele Metadaten-Felder. Die Funktion `bereinige_felder()` korrigiert typische Verschiebungen anhand von Indikatoren (z. B. ein `@`-Zeichen an der falschen Stelle). Diese Logik ist auf die aktuelle HTML-Struktur der Website zugeschnitten und kann bei einer Website-Überarbeitung falsche Ergebnisse liefern. Robuster wäre das gezielte Parsen der `<dt>`-Labels, die zu jedem Wert gehören.

### Laufzeit
Jedes Förderprogramm erfordert bis zu vier einzelne HTTP-Anfragen (Metadaten, Tabs, Ansprechpartner, externe Links). Bei mehreren hundert Programmen kann das viele Minuten dauern. Das Fenster reagiert während des Crawlens nicht.

---

## Mögliche Erweiterungen

### Parallelisierung
Mit `concurrent.futures.ThreadPoolExecutor` könnten mehrere Programme gleichzeitig abgerufen werden. Das würde die Laufzeit je nach Netzwerk um den Faktor 5–10 senken. Dabei sollte eine angemessene Wartezeit zwischen Anfragen eingehalten werden, um den Server nicht zu überlasten.

### Fortschrittsanzeige
Da das Crawling aktuell im UI-Hauptthread läuft, friert das Fenster ein. Eine saubere Lösung wäre, den Crawl in einem `threading.Thread` auszuführen und den Fortschritt über eine `queue.Queue` an eine `ttk.Progressbar` in der UI zurückzumelden.

### Request-Cache
Mit der Bibliothek [`requests-cache`](https://requests-cache.readthedocs.io/) werden HTTP-Antworten lokal zwischengespeichert. Bei einem Absturz oder Neustart muss nicht alles erneut abgerufen werden. Besonders nützlich bei der Suche nach „Alle Fördermittel" mit vielen hundert Seiten.

### Externe Konfigurationsdatei
`SUCHKONFIGURATIONEN` könnte aus einer `suchen.json` geladen werden. Damit können Nutzer ohne Python-Kenntnisse neue Suchanfragen hinzufügen.

### SQLite für mehrere Crawl-Läufe
SQLite ermöglicht spätere Abfragen wie:
```sql
SELECT * FROM foerdermittel WHERE "Fördergebiet" LIKE '%NRW%';
```
Wenn mehrere Crawl-Läufe in dieselbe Datenbank geschrieben werden (mit einem Timestamp als zusätzliche Spalte), lassen sich Änderungen im Förderprogramm-Angebot über die Zeit verfolgen.
