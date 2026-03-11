#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Fördermitteldatenbank Crawler
Lädt Fördermitteldaten von foerderdatenbank.de und exportiert sie
wahlweise als Excel, ODS, SQLite oder CSV.

Abhängigkeiten:
    pip install requests beautifulsoup4 openpyxl
    pip install odfpy          # nur für ODS-Export
"""

import csv
import os
import sqlite3

import requests
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.styles import PatternFill


# ── Suchkonfigurationen ───────────────────────────────────────────────────────
# Neue Suchanfragen einfach hier als weiteren Dict-Eintrag hinzufügen.
# Pflichtfelder je Eintrag:
#   seite1  – URL der ersten Ergebnisseite
#   seiteN  – URL-Template für Folgeseiten; {i} wird durch die Seitenzahl ersetzt
# Optional:
#   beschreibung – wird im Tooltip der UI angezeigt

SUCHKONFIGURATIONEN = {
    "NRW – Bildungseinrichtungen": {
        "seite1": (
            "https://www.foerderdatenbank.de/SiteGlobals/FDB/Forms/Suche/"
            "Expertensuche_Formular.html?"
            "cl2Processes_Foerdergebiet=nordrhein_westfalen"
            "&submit=Suchen"
            "&cl2Processes_Foerderberechtigte=bildungseinrichtung"
            "&filterCategories=FundingProgram"
        ),
        "seiteN": (
            "https://www.foerderdatenbank.de/SiteGlobals/FDB/Forms/Suche/"
            "Expertensuche_Formular.html?"
            "gtp=%2526816beae2-d57e-4bdc-b55d-392bc1e17027_list%253D{i}"
            "&cl2Processes_Foerdergebiet=nordrhein_westfalen"
            "&submit=Suchen"
            "&cl2Processes_Foerderberechtigte=bildungseinrichtung"
            "&filterCategories=FundingProgram"
        ),
        "beschreibung": "Filter: Fördergebiet NRW, Förderberechtigte Bildungseinrichtungen",
    },
    "Alle Fördermittel": {
        "seite1": (
            "https://www.foerderdatenbank.de/SiteGlobals/FDB/Forms/Suche/"
            "Foederprogrammsuche_Formular.html?"
            "resourceId=0065e6ec-5c0a-4678-b503-b7e7ec435dfd"
            "&input_=23adddb0-dcf7-4e32-96f5-93aec5db2716"
            "&pageLocale=de&filterCategories=FundingProgram"
            "&templateQueryString=&submit=Suchen"
        ),
        "seiteN": (
            "https://www.foerderdatenbank.de/SiteGlobals/FDB/Forms/Suche/"
            "Foederprogrammsuche_Formular.html?"
            "input_=23adddb0-dcf7-4e32-96f5-93aec5db2716"
            "&gtp=%2526816beae2-d57e-4bdc-b55d-392bc1e17027_list%253D{i}"
            "&submit=Suchen"
            "&resourceId=0065e6ec-5c0a-4678-b503-b7e7ec435dfd"
            "&filterCategories=FundingProgram&pageLocale=de"
        ),
        "beschreibung": "Alle Förderprogramme ohne Filtereinschränkung (kann sehr viele Seiten sein)",
    },
    # ── Weitere Suchanfragen hier ergänzen ───────────────────────────────────
    # "Mein Filter": {
    #     "seite1": "https://www.foerderdatenbank.de/...",
    #     "seiteN": "https://www.foerderdatenbank.de/...{i}...",
    #     "beschreibung": "Kurze Erklärung",
    # },
}

# Spaltennamen in der richtigen Reihenfolge (A–P)
SPALTEN = [
    "Fördermittelname",               # A
    "Link",                            # B
    "Ansprechpartner",                 # C
    "Förderart",                       # D
    "Förderbereich",                   # E
    "Fördergebiet",                    # F
    "Förderberechtigte",               # G
    "Fördergeber",                     # H
    "Ansprechpartner (Kontakt)",       # I
    "weiterführende Links (Programm)", # J
    "Kurztext",                        # K
    "Volltext",                        # L
    "Fristen",                         # M
    "rechtliche Voraussetzungen",      # N
    "Rechtsgrundlage",                 # O
    "weiterführende Links (extern)",   # P
]

EXPORTFORMATE = ["Excel (.xlsx)", "ODS (.ods)", "SQLite (.db)", "CSV (.csv)"]


# ── UI ────────────────────────────────────────────────────────────────────────

def zeige_startdialog() -> dict:
    """
    Zeigt das Konfigurationsfenster.
    Gibt ein Dict mit den Schlüsseln 'suche', 'format', 'ordner' zurück
    oder ein leeres Dict wenn der Nutzer abbricht.
    """
    ergebnis = {}

    win = tk.Tk()
    win.title("Fördermittel-Crawler – Einstellungen")
    win.resizable(False, False)
    win.columnconfigure(0, weight=1)

    # ── Suchanfrage ──────────────────────────────────────────────────────────
    frame_suche = ttk.LabelFrame(win, text="Suchanfrage", padding=8)
    frame_suche.grid(row=0, column=0, sticky="ew", padx=12, pady=(12, 4))

    such_var = tk.StringVar(value=list(SUCHKONFIGURATIONEN.keys())[0])
    beschreibung_label = tk.Label(frame_suche, text="", fg="gray", wraplength=380, justify="left")

    def aktualisiere_beschreibung(*_):
        name = such_var.get()
        beschr = SUCHKONFIGURATIONEN[name].get("beschreibung", "")
        beschreibung_label.config(text=beschr)

    for name in SUCHKONFIGURATIONEN:
        ttk.Radiobutton(
            frame_suche, text=name, variable=such_var, value=name,
            command=aktualisiere_beschreibung,
        ).pack(anchor="w")

    beschreibung_label.pack(anchor="w", pady=(4, 0))
    aktualisiere_beschreibung()

    # ── Exportformat ─────────────────────────────────────────────────────────
    frame_export = ttk.LabelFrame(win, text="Exportformat", padding=8)
    frame_export.grid(row=1, column=0, sticky="ew", padx=12, pady=4)

    format_var = tk.StringVar(value=EXPORTFORMATE[0])
    format_combo = ttk.Combobox(
        frame_export, textvariable=format_var,
        values=EXPORTFORMATE, state="readonly", width=22,
    )
    format_combo.pack(anchor="w")

    # ── Speicherordner ───────────────────────────────────────────────────────
    frame_ordner = ttk.LabelFrame(win, text="Speicherordner", padding=8)
    frame_ordner.grid(row=2, column=0, sticky="ew", padx=12, pady=4)

    ordner_var = tk.StringVar()
    ordner_label = tk.Label(frame_ordner, text="(noch kein Ordner gewählt)", fg="gray", anchor="w")
    ordner_label.pack(fill="x")

    def ordner_waehlen():
        ordner = filedialog.askdirectory(title="Speicherordner wählen")
        if ordner:
            ordner_var.set(ordner)
            ordner_label.config(text=ordner, fg="black")

    ttk.Button(frame_ordner, text="Ordner wählen …", command=ordner_waehlen).pack(anchor="w", pady=(4, 0))

    # ── Starten ──────────────────────────────────────────────────────────────
    def starten():
        if not ordner_var.get():
            messagebox.showwarning("Kein Ordner", "Bitte zuerst einen Speicherordner auswählen.")
            return
        ergebnis["suche"] = such_var.get()
        ergebnis["format"] = format_var.get()
        ergebnis["ordner"] = ordner_var.get()
        win.destroy()

    def abbrechen():
        win.destroy()

    frame_buttons = tk.Frame(win)
    frame_buttons.grid(row=3, column=0, sticky="e", padx=12, pady=12)
    ttk.Button(frame_buttons, text="Abbrechen", command=abbrechen).pack(side="left", padx=(0, 8))
    tk.Button(
        frame_buttons, text="Crawlen starten",
        command=starten, bg="#2e7d32", fg="white",
        font=("", 10, "bold"), padx=10, pady=4,
    ).pack(side="left")

    win.mainloop()
    return ergebnis


# ── Hilfsfunktionen ───────────────────────────────────────────────────────────

def get_seitenanzahl(url: str) -> int:
    """
    Gibt die Gesamtzahl der Ergebnisseiten zurück (0 = nur eine Seite).
    Dazu wird der letzte numerische <a>-Tag im Pagination-Div gelesen.
    """
    page = requests.get(url, timeout=10)
    soup = BeautifulSoup(page.content, "html.parser")
    pagination = soup.find("div", attrs={"class": "pagination"})
    if pagination:
        a_tags = pagination.find_all("a")
        if len(a_tags) > 1:
            try:
                return int(a_tags[-2].get_text(strip=True))
            except ValueError:
                print("Warnung: Seitenzahl konnte nicht gelesen werden.")
    return 0


def get_column_letter(index: int) -> str:
    """Konvertiert einen 0-basierten Index in einen Excel-Spaltenbuchstaben (A, B, …, Z, AA, …)."""
    column = ""
    while index >= 0:
        column = chr(index % 26 + 65) + column
        index = index // 26 - 1
    return column


# ── Scraping-Funktionen ───────────────────────────────────────────────────────

def get_ansprechpartner(url: str) -> str:
    try:
        page = requests.get(url, timeout=5)
        soup = BeautifulSoup(page.content, "html.parser")
        tags = soup.find_all("dd", attrs={"class": "card"})
        infos = [t.get_text(strip=True) for t in tags]
        return ", ".join(infos) if infos else "Keine Ansprechpartner gefunden"
    except Exception:
        return "Timeout – Keine Informationen verfügbar"


def get_gedoens(url: str) -> list[str]:
    """Liefert die Metadaten-Felder: Förderart, Förderbereich, Fördergebiet, …"""
    try:
        page = requests.get(url, timeout=5)
        soup = BeautifulSoup(page.content, "html.parser")
        container = soup.find_all("dl", attrs={"class": "grid-modul--two-elements"})
        elements = container[0].find_all("dd")
        return [t.get_text(strip=True) for t in elements]
    except requests.exceptions.Timeout:
        return ["Timeout – Keine Informationen verfügbar"]
    except Exception as e:
        return [f"Fehler beim Abrufen der Metadaten: {e}"]


def get_tab_contents(url: str) -> list[str]:
    """Liefert die Inhalte der Tabs (Kurztext, Volltext, Fristen, …)."""
    try:
        page = requests.get(url, timeout=5)
        soup = BeautifulSoup(page.content, "html.parser")
        tags = soup.find_all("div", attrs={"class": "rich--text"})
        texts = [t.get_text(strip=True) for t in tags]
        # Das erste rich--text-Element ist der Container aller anderen → entfernen
        if texts:
            texts.pop(0)
        return texts
    except requests.exceptions.Timeout:
        return ["Timeout – Keine Informationen verfügbar"]
    except Exception as e:
        return [f"Fehler beim Abrufen der Tabs: {e}"]


def get_weiterfuehrende_links(url: str) -> str:
    """Liefert externe Links des Programms als ' | '-getrennten String."""
    try:
        page = requests.get(url, timeout=5)
        soup = BeautifulSoup(page.content, "html.parser")
        links = soup.find_all("a", attrs={"class": "link-external"})
        hrefs = [a["href"] for a in links if a.get("href")]
        return " | ".join(hrefs)
    except requests.exceptions.Timeout:
        return "Timeout – Keine Informationen verfügbar"
    except Exception as e:
        return f"Fehler beim Abrufen der Links: {e}"


# ── Datenbereinigung ──────────────────────────────────────────────────────────

def bereinige_felder(felder: list) -> list:
    """
    Korrigiert Verschiebungen im gescrapten Datenfeld-Array.
    Die Website liefert für manche Programme zusätzliche oder fehlende Felder,
    was die Spaltenausrichtung stört. Diese Funktion erkennt typische Indikatoren
    und schiebt Einträge an die richtige Position.

    Index-Referenz (felder[0] entspricht Excel-Spalte D):
        0 = D Förderart
        1 = E Förderbereich
        2 = F Fördergebiet
        3 = G Förderberechtigte
        4 = H Fördergeber
        5 = I Ansprechpartner (Kontakt)
        6 = J weiterführende Links (Programm)
        7 = K Kurztext
        …
        9 = M Fristen
    """
    f = list(felder)

    # Fördergeber-Slot (Index 4) enthält eine E-Mail → eigentlich Kontakt
    if len(f) > 4 and "@" in str(f[4]):
        f.insert(4, "")

    # weiterführende Links-Slot (Index 6) enthält „Kurztext" → Tab ist verrutscht
    if len(f) > 6 and str(f[6]).startswith("Kurztext"):
        f.insert(6, "")

    # Fristen-Slot (Index 9) enthält „rechtliche Voraussetzungen" → verrutscht
    if len(f) > 9 and str(f[9]).startswith("rechtliche Voraussetzungen"):
        f.insert(9, "")

    return f


# ── Daten sammeln ─────────────────────────────────────────────────────────────

def sammle_seite(url: str) -> list[dict]:
    """Gibt eine Liste von Datensätzen (je ein Dict pro Förderprogramm) zurück."""
    page = requests.get(url, timeout=10)
    soup = BeautifulSoup(page.content, "html.parser")
    programm_tags = soup.find_all("p", attrs={"class": "card--title"})
    rows = []

    for tag in programm_tags:
        try:
            name = tag.get_text(strip=True)
            link = (
                "https://www.foerderdatenbank.de/" + tag.find("a", href=True)["href"]
                if tag.find("a", href=True) else ""
            )
            ansprechpartner = get_ansprechpartner(link)
            gedoens = get_gedoens(link)
            tabs = get_tab_contents(link)
            weiter_links = get_weiterfuehrende_links(link)

            felder = bereinige_felder(gedoens + tabs)

            rows.append({
                "name": name,
                "link": link,
                "ansprechpartner": ansprechpartner,
                "felder": felder,
                "weiter_links": weiter_links,
            })
        except Exception as e:
            print(f"  Fehler bei Programm '{tag.get_text(strip=True)[:40]}': {e}")

    return rows


def sammle_alle_seiten(config: dict) -> list[dict]:
    """Crawlt alle Seiten einer Suchkonfiguration und gibt alle Datensätze zurück."""
    seite1_url = config["seite1"]
    seiteN_template = config["seiteN"]

    seitenzahl = get_seitenanzahl(seite1_url)
    gesamt = seitenzahl + 1
    print(f"  Gefundene Seiten: {gesamt}")

    print(f"  Lade Seite 1 …")
    alle = sammle_seite(seite1_url)

    for i in range(2, seitenzahl + 2):
        print(f"  Lade Seite {i}/{gesamt} …")
        url = seiteN_template.format(i=i)
        alle.extend(sammle_seite(url))

    return alle


# ── Export-Funktionen ─────────────────────────────────────────────────────────

def _als_zeilen(rows: list[dict]) -> list[list]:
    """Konvertiert die Datensätze in flache Listen für den Tabellenexport."""
    ergebnis = []
    for r in rows:
        felder = list(r["felder"])
        # Auf 12 Felder (D–O) normieren
        while len(felder) < 12:
            felder.append("")
        zeile = [r["name"], r["link"], r["ansprechpartner"]] + felder[:12] + [r["weiter_links"]]
        ergebnis.append(zeile)
    return ergebnis


def export_xlsx(rows: list[dict], pfad: str) -> None:
    wb = Workbook()
    ws = wb.active
    ws.append(SPALTEN)
    rot = PatternFill(start_color="FF0000", end_color="FF0000", fill_type="solid")
    for zeile in _als_zeilen(rows):
        ws.append(zeile)
        row_idx = ws.max_row
        for col_idx, wert in enumerate(zeile, start=1):
            if isinstance(wert, str) and "Timeout" in wert:
                ws.cell(row=row_idx, column=col_idx).fill = rot
    wb.save(pfad)


def export_ods(rows: list[dict], pfad: str) -> None:
    try:
        from odf.opendocument import OpenDocumentSpreadsheet
        from odf.table import Table, TableRow, TableCell
        from odf.text import P
    except ImportError:
        raise ImportError(
            "Für den ODS-Export wird 'odfpy' benötigt.\n"
            "Bitte installieren: pip install odfpy"
        )

    doc = OpenDocumentSpreadsheet()
    table = Table(name="Fördermittel")
    doc.spreadsheet.addElement(table)

    def add_row(values):
        tr = TableRow()
        for v in values:
            tc = TableCell(valuetype="string")
            tc.addElement(P(text=str(v) if v is not None else ""))
            tr.addElement(tc)
        table.addElement(tr)

    add_row(SPALTEN)
    for zeile in _als_zeilen(rows):
        add_row(zeile)

    doc.save(pfad)


def export_sqlite(rows: list[dict], pfad: str) -> None:
    con = sqlite3.connect(pfad)
    cur = con.cursor()
    col_defs = ", ".join(f'"{s}" TEXT' for s in SPALTEN)
    cur.execute(f"CREATE TABLE IF NOT EXISTS foerdermittel ({col_defs})")
    placeholders = ", ".join("?" * len(SPALTEN))
    for zeile in _als_zeilen(rows):
        while len(zeile) < len(SPALTEN):
            zeile.append(None)
        cur.execute(
            f"INSERT INTO foerdermittel VALUES ({placeholders})",
            zeile[: len(SPALTEN)],
        )
    con.commit()
    con.close()


def export_csv(rows: list[dict], pfad: str) -> None:
    # utf-8-sig sorgt dafür, dass Excel die Datei direkt korrekt öffnet (BOM)
    with open(pfad, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.writer(f)
        writer.writerow(SPALTEN)
        writer.writerows(_als_zeilen(rows))


EXPORT_FUNKTIONEN = {
    "Excel (.xlsx)": (".xlsx", export_xlsx),
    "ODS (.ods)":    (".ods",  export_ods),
    "SQLite (.db)":  (".db",   export_sqlite),
    "CSV (.csv)":    (".csv",  export_csv),
}


# ── Hauptprogramm ─────────────────────────────────────────────────────────────

def main():
    einstellungen = zeige_startdialog()
    if not einstellungen:
        print("Abgebrochen.")
        return

    suche_name = einstellungen["suche"]
    format_name = einstellungen["format"]
    ordner = einstellungen["ordner"]

    config = SUCHKONFIGURATIONEN[suche_name]
    endung, export_fn = EXPORT_FUNKTIONEN[format_name]
    zielpfad = os.path.join(ordner, f"Foerdermittel{endung}")

    print(f"\nStarte: {suche_name}")
    print(f"Exportformat: {format_name}")
    print(f"Zieldatei: {zielpfad}\n")

    rows = sammle_alle_seiten(config)
    print(f"\n{len(rows)} Förderprogramme gefunden.")
    print(f"Exportiere …")

    try:
        export_fn(rows, zielpfad)
        print(f"Fertig: {zielpfad}")
    except ImportError as e:
        print(f"Fehler: {e}")
    except Exception as e:
        print(f"Exportfehler: {e}")


if __name__ == "__main__":
    main()
