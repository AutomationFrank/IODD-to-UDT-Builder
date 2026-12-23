# ARCHITECTURE FREEZE – IODD to UDT Builder

| | |
|---|---|
| Gültig ab | V3.2 (14.10.2026), ergänzt V3.4 (02.12.2026), V3.5 (18.12.2026), V3.6 (23.12.2026) |
| Codebasis | `IODD_to_UDT_Builder_V36.py` (einzige Quelle) |
| Ergänzende Doku | Modulkopf der Python-Datei (KI_ARCHITECTURE), `KI_ARCHITECTURE_V36.md`, `CODE_REVIEW_V36.md` |
| Zweck | Legt fest, was sich bei Weiterentwicklungen **nicht** ohne ausdrückliche Entscheidung des Nutzers ändern darf |

Diese Datei richtet sich an Menschen und an KI-Assistenten, die das Tool weiterentwickeln. **Vor jeder Änderung vollständig lesen.**

---

## 1. Änderungsprozess

1. **Arbeitsbasis:** Jede Änderung startet von der zuletzt freigegebenen Version (hochgeladenes ZIP). Ältere Stände oder Rekonstruktionen aus dem Gedächtnis dürfen **nie** als Basis dienen. *(Grund: V2.4 wurde auf V2.2 aufgebaut, dadurch ging der Bulk-Dialog aus V2.3 verloren.)*
2. **Neue Version:** `build_vNN.py` erzeugt die neue Datei aus der Vorversion, `APP_VERSION` wird erhöht.
3. **Eingefrorene Punkte (Abschnitt 2):** Änderungen nur nach ausdrücklicher Freigabe durch den Nutzer. Danach wird diese Datei angepasst (Version und Eintrag in Abschnitt 6).
4. **Tests:** Kern- und GUI-Tests müssen vor der Übergabe vollständig bestanden sein. Jede neue Funktion bekommt mindestens einen Test. Teststubs verwenden die echten Standardwerte des Codes (`BitLayoutApp.DEFAULT_CONFIG`), nie eigene Annahmen.
5. **Übergabe:** Als ZIP mit Code, Tests, Testergebnis, KI_ARCHITECTURE, CODE_REVIEW, dieser Datei und den Build-Skripten. Der Nutzer lädt es sofort herunter.

---

## 2. Eingefrorene Verträge

### 2.1 UDT-Ausgabeformat (TIA Portal, S7-1500)
Der von TIA importierte Quelltext ist eine externe Schnittstelle. Bestehende Kunden-UDTs müssen beim Neuexport identisch bleiben.

```
TYPE "<Typname>"
VERSION : 0.1
 // Kopfkommentare (Device, Vendor, Family, Richtung)
 STRUCT
  <Feld> { ExternalAccessible := '…'; ExternalVisible := '…'; ExternalWritable := '…'} : <TYP>; // <Kommentar>
 END_STRUCT;
END_TYPE
```
- Dateiendung `.udt`, Kodierung UTF-8 mit BOM (`utf-8-sig`).
- Kommentare einzeilig, Zeilenumbrüche werden durch Leerzeichen ersetzt.
- Lücken werden mit `NotUsedByte<n>` bzw. `NotUsedByte<n>Bit<b>` gefüllt.
- Feldnamen sind innerhalb eines UDT eindeutig, ohne Unterscheidung nach Groß-/Kleinschreibung; Dubletten erhalten `_2`, `_3` …

### 2.2 Bitkoordinaten
```
logical_start = total_bits - bitOffset - bitLength      (IODD zählt von hinten)
mirrored      = Bitposition innerhalb des Bytes gespiegelt = UDT-Bitposition
```
Jede Änderung hier verschiebt alle Bits in allen exportierten UDTs.

### 2.3 Fachregeln
| Regel | Festlegung |
|---|---|
| PQI | Nur ProcessData IN. Bit 0..7 = Reserved0, Reserved1, NewPar, SubstDev, PortActive, DevCom, DevErr, PQ. Lage (V3.5): letztes Eingangsbyte des im TIA Portal gewählten Submoduls, Quelle ausschließlich `_pqi_byte_no`. Vorrang: GSDML-Auswahl je Gerät, dann `pqi_input_mode` (`auto`, `device`, `fixed`). Gerätedaten stehen immer vorne, leere Bytes dahinter werden aufgefüllt (ARRAY nur ab geradem Byte, gerade Länge). Der Hinweis, die PQI-Position zu prüfen, gehört in Einstellungen, Tabelle und Exportmeldung. Darstellung als 8 × BOOL oder 1 × BYTE. Modi: ohne / mit / beide. Die PQI-Variante trägt `_<n>I+PQI`. |
| Mehrbit-Regel | BYTE-Darstellung wird **nur** durch ein zusammenhängendes Feld mit 2..7 Bits ausgelöst. Einzelne BOOL-Felder lösen sie nie aus. Das ganze betroffene Byte wird `ProcessDataByte<n> : BYTE`, der Kommentar dokumentiert Bit 0..7. Ein Feld über eine Bytegrenze markiert beide Bytes. |
| Skalierung | Gradient/Offset aus `RecordItemRef`; die nicht-triviale Skalierung wird bevorzugt, bei mehreren die mit `unitCode`. Nur Kommentar, keine Typänderung. Kommentarbaustein `scaling` ist seit V3.2 **Standardbaustein** (siehe 2.5). |
| Sprache der UDT-Inhalte | **Alle** generierten Kommentartexte (Skalierung, Bitbelegung gruppierter Bytes, PQI als Bits und als BYTE) folgen der **Exportsprache** der IODD (`_export_lang()`): Deutsch nur bei `de`, sonst immer Englisch. Die GUI-Sprache hat darauf keinen Einfluss; `current_ui_language` darf in der UDT-Erzeugung nicht verwendet werden (per Test geprüft). |
| Gesperrte Fälle | Mehrere ProcessData-Varianten, skalare ProcessData und verschachtelte/referenzierte RecordItems führen zu einem Fehler statt einer stillen Fehlinterpretation. Eine Freigabe erfordert eine echte Implementierung inklusive Tests. |

### 2.4 Datei- und Typname
```
<Präfix>[Hersteller]<Sep1>[Sensor]PdIn|PdOut[_<n>I+PQI]<Sep2>[Sprache]
```
- `Sep1` (Hersteller | Sensor) und `Sep2` (Sensor | Sprache) getrennt einstellbar, nur `A–Z a–z 0–9 _`, max. 3 Zeichen, leer erlaubt, Standard jeweils `_`.
- `PdIn`/`PdOut` hängt immer direkt am Sensornamen. Jede PQI-Variante trägt `_<n>I+PQI` (V3.5, vom Nutzer vorgegeben; `<n>` = Eingangslänge des Submoduls, z. B. `_24I+PQI`). Das `+` ist die einzige Ausnahme von A–Z, 0–9, _; der Typname steht im UDT deshalb immer in Anführungszeichen. Bis V3.4 hieß der Zusatz `_PQI`.
- Hersteller: `vendorName` vor `VendorText`, URL → Domainname, Rechtsformen entfernt. Produktcodes mit Ziffern bleiben in Großbuchstaben (`PG1704`).
- Exportziel: der Download-Ordner des Benutzers.

### 2.5 Konfigurationsdatei `bitlayout_comment_config.json`
Liegt neben der Python-Datei. **Abwärtskompatibilität ist Pflicht.**

| Gruppe | Schlüssel |
|---|---|
| Kommentar | `parts`, `separators`, `unit_with_brackets` |
| TIA | `external_accessible`, `external_visible`, `external_writable` |
| Oberfläche | `ui_language`, `naming_style`, `use_type_prefix` |
| Export | `with_pqi` (intern), `pqi_export_mode`, `pqi_format`, `pqi_input_mode`, `pqi_input_length`, `gsdml_files`, `multibit_byte_mode` |
| Name | `filename_prefix`, `filename_separator`, `filename_separator_lang`, `filename_vendor`, `filename_sensor`, `filename_language` |

Kommentarbausteine in `parts`: `unit`, `original_name`, `original_name_bit`, `description`, `range`, `values`, `data_type`, `export_name`, `scaling`.

**Standardkonfiguration (V3.2, vom Nutzer vorgegeben, eingefroren).** Einzige Quelle ist `BitLayoutApp.DEFAULT_CONFIG`; `_normalize_comment_config({})` liefert exakt diese Werte (per Test geprüft):

```json
{
  "parts": ["unit", "description", "range", "values", "data_type", "scaling"],
  "separators": [" ", " | ", " | ", " | ", " | "],
  "unit_with_brackets": true,
  "external_accessible": false, "external_visible": false, "external_writable": false,
  "ui_language": "de", "naming_style": "PascalCase", "use_type_prefix": false,
  "with_pqi": false, "pqi_export_mode": "both", "pqi_format": "bits",
  "pqi_input_mode": "auto", "pqi_input_length": 8, "gsdml_files": [], "multibit_byte_mode": "bits",
  "filename_prefix": "type_", "filename_separator": "_", "filename_separator_lang": "_",
  "filename_vendor": true, "filename_sensor": true, "filename_language": true
}
```
Gilt beim ersten Start bzw. ohne Konfigurationsdatei und als Rückfallwert bei ungültigen Einzelwerten. Eine vorhandene `bitlayout_comment_config.json` hat Vorrang. Standardwerte nirgends sonst im Code fest eintragen (per Test geprüft).

Regeln:
- Schlüssel **nie** umbenennen oder entfernen. Neue Schlüssel nur mit Standardwert und Validierung in `_normalize_comment_config`.
- Ungültige Werte fallen auf den Standardwert zurück, statt einen Fehler auszulösen.
- Fehlt ein neuer Schlüssel in einer alten Datei, wird der Wert sinnvoll übernommen (Beispiel: `filename_separator_lang` übernimmt `filename_separator`).
- Jede persistente Einstellung wird an vier Stellen gepflegt: tk-Variable in `__init__`, `_normalize_comment_config`, **beide** Zweige von `_load_comment_config`, `_save_comment_config` (für Export-Einstellungen zusätzlich `_snapshot_export_settings`).

### 2.6 Ladepfade – genau drei
1. XML lokal: Haupt-XML + optional Übersetzung `*-xx.xml` → `_load_xml_selection`.
2. ZIP lokal (1..n) → `_handle_zip_files`.
3. ZIP-Download aus dem IODDfinder → `_handle_zip_files`.

Pfad 2 und 3 laufen **immer** über `_discover_zip_package` → `_select_bulk_languages` (Matrix Hersteller/Produkt/IO-Link × Sprache mit eingebetteten Export-Einstellungen). Ein zusätzlicher ZIP-Pfad an diesem Dialog vorbei ist nicht zulässig.

### 2.7 GUI-Grundstruktur
```
Zeile 1:  IODDfinder | Dateiauswahl (XML / ZIP)        | UI language + Info (getrennt)
Zeile 2:  builder_row
          ├ UDT-Kommentar (2/3)              ├ TIA Attribute (oben)
          │  Elemente, Listen 1-4 / 5-8      └ Export (darunter, 1/3)
          │  Trennzeichen 1-5 / 5-8             Feldnamenstil + Live-Beispiel
          │  Vorschau (+ Unit in Klammern)      CSV | Excel | STEP 7 Symbole
          │                                     [UDT-Export-Einstellungen]  (AccentOutline)
          │                                     Kurzinfo der Einstellungen
          │                                     [   UDT exportieren   ]     (Accent)
Zeile 3:  Geräteinfo (bei Bulk: Ergebnisliste aller IODDs)
Zeile 4:  Tabs ProcessData IN/OUT, Bitmaps, Kollisionen
```
Export-Einstellungen gibt es nur in `_build_export_settings_panel`; dieselbe Methode dient dem Dialog „UDT-Export-Einstellungen“ und dem Bulk-Fenster. „Abbrechen“ stellt die vorherigen Werte wieder her.

### 2.8 UI-Regeln
- Jedes Popup ist `transient(root)` und wird mit `_center_window` mittig über dem Hauptfenster positioniert.
- Meldungen gehen ausschließlich über `_mb.show…` (setzt `parent=root`); Dateidialoge erhalten `parent=self.root`. Direkte `messagebox.show…`-Aufrufe sind verboten (per Test geprüft).
- Programmname in der GUI nur aus `APP_NAME = 'IODD to UDT Builder'` (ohne Unterstriche).
- Alle sichtbaren Texte sind zweisprachig (de/en) – auch Statuszeile, Meldungen und Dialogtitel.
- Variablen-Traces in Dialogen werden beim Schließen entfernt.
- Farben: `Accent.TButton` (orange gefüllt) nur für Hauptaktionen; `AccentOutline.TButton` (orange Rahmen/Schrift) für wichtige Nebenaktionen; übrige Buttons blau (moneo Design, V3.5).

### 2.9 Laufzeitverhalten
- Kein blockierendes Warten: keine `root.update()`- oder `time.sleep`-Schleifen. Polling über `root.after`. *(Grund: verschachtelte Warteschleifen erzeugten mehrfache Popups.)*
- Die Download-Überwachung ist ein Umschalter mit genau einer aktiven Instanz (`self._download_wait`).

### 2.10 Abhängigkeiten
Nur die Python-Standardbibliothek (3.9+). `openpyxl` ist optional und wird erst beim Excel-Export importiert. Fehlt es, erscheint ein Hinweis; CSV bleibt verfügbar. Neue Pflicht-Abhängigkeiten brauchen eine Freigabe.

---

## 3. Frei änderbar (nicht eingefroren)

- Farbwerte der Palette `IFM`, Abstände, Schriftgrößen, Fenstergrößen.
- Texte und Übersetzungen, solange beide Sprachen gepflegt werden.
- Neue Kommentarbausteine (neuer Schlüssel in `parts`; Aufnahme in `DEFAULT_CONFIG` nur mit Freigabe).
- Neue Excel-Tabs; neue Spalten **am Ende** bestehender Tabs.
- Neue Export-Optionen, solange der Standardwert das bisherige Ergebnis unverändert lässt (Standardwert in `DEFAULT_CONFIG`).
- Interne Umstrukturierungen ohne Änderung der Verträge in Abschnitt 2.

---

## 4. Checkliste vor jeder Übergabe

- [ ] Basis ist die zuletzt freigegebene Version, nicht ein älterer Stand.
- [ ] Kein Punkt aus Abschnitt 2 ohne Freigabe geändert.
- [ ] Mit Standardeinstellungen erzeugte UDTs sind identisch zur Vorversion (sofern nicht ausdrücklich gewollt).
- [ ] Alte Konfigurationsdatei wird ohne Fehler geladen; `_normalize_comment_config({})` == `DEFAULT_CONFIG`.
- [ ] Neue Popups zentriert, neue Texte zweisprachig, keine direkten `messagebox`-Aufrufe.
- [ ] Alle generierten UDT-Texte (inkl. PQI) folgen der Exportsprache (`_export_lang()`).
- [ ] Kern- und GUI-Tests bestanden, neue Tests ergänzt, Stubs nutzen echte Standardwerte (`DEFAULT_CONFIG`).
- [ ] Modulkopf, KI_ARCHITECTURE, CODE_REVIEW und diese Datei aktualisiert.
- [ ] Vollständiges ZIP übergeben.

---

## 5. Bekannte offene Punkte (keine Freeze-Entscheidung)

- Exportordner wählbar machen, Rückfrage vor dem Überschreiben.
- Gradient/Offset zusätzlich in CSV und als GUI-Tabellenspalte.
- `displayFormat` (Nachkommastellen) in den Skalierungskommentar.
- Visuelle Prüfung unter Windows, Import- und Offsetprüfung im TIA Portal, Test mit echten IODD-Paketen.
- PQI-Position (V3.5): PQI-Byte am realen Master (z. B. AL1602) und UDT-Import im TIA Portal prüfen.
- STEP 7 Symbolexport (V3.4): Einfügen aus Excel und SDF-Import im SIMATIC Manager V5.7 noch nicht real geprüft.

---

## 6. Änderungsvermerke

| Version | Datum | Änderung an dieser Datei |
|---|---|---|
| V2.9 | 14.10.2026 | Erstfassung |
| V3.0 | 14.10.2026 | Gegen den Code abgeglichen. Neu: Sprache der UDT-Inhalte = Exportsprache (PQI-Ausnahme dokumentiert), `scaling` ausdrücklich kein Standardbaustein, `DEFAULT_COMMENT_PARTS`, Button „UDT-Export-Einstellungen“ mit `AccentOutline.TButton`, Verbot direkter `messagebox`-Aufrufe, Teststubs mit echten Standardwerten. |
| V3.1 | 14.10.2026 | Vom Nutzer freigegebene Änderung an 2.3: PQI-Kommentare folgen ebenfalls der Exportsprache. Ausnahme entfernt, offene Abstimmung geschlossen. |
| V3.4 | 02.12.2026 | Auf Wunsch des Nutzers: dritter Button „STEP 7 Symbole“ in der Exportzeile (2.7). Neuer Export einer Symboltabelle für SIMATIC Manager V5.7 (Excel mit Startadressen in B1/B2 und Skalierungsspalten + SDF), im Paket-/Sprachfenster als eigener Button „STEP 7 Symbole exportieren (SIMATIC Manager)“ neben dem UDT-Export (2.6 unverändert; Mnemonik nach gewählter Sprache, DE = E/A, sonst I/Q); Tooltips topmost mit Umbruch; Adressen = Startbyte + UDT-Position (2.2), Feldnamen/PQI wie im UDT. Keine neuen Konfigurationsschlüssel, UDT-Ausgabe unverändert. |
| V3.5 | 18.12.2026 | Vom Nutzer freigegeben: PQI-Lage nach Submodul-Eingangslänge statt direkt hinter den Gerätedaten (2.3), Namenszusatz `_<n>I+PQI` statt `_PQI` bei jeder PQI-Variante (2.4), neue Schlüssel `pqi_input_mode`, `pqi_input_length`, `gsdml_files` (2.5), GSDML-Import mit Tabelle Master/Submodul je Gerät aus `_build_export_settings_panel` (2.7). Standard `auto`: Der UDT-Inhalt ändert sich nur bei Geräten, deren Länge es als Submodul nicht gibt. |
| V3.6 | 23.12.2026 | Vom Nutzer freigegeben: Einheitentabelle `UnitMapper.UNIT_MAP` nach `IODD-StandardUnitDefinitions1.1.xml` (V1.1.9) korrigiert. Bis dahin waren die Codes ab 1419 fast alle verschoben; Einheiten in UDT-Kommentaren, CSV und Excel ändern sich für diese Codes. Datentypen und Bitlage unverändert. |
| V3.2 | 14.10.2026 | Vom Nutzer vorgegebene Standardkonfiguration eingefroren (`DEFAULT_CONFIG`): `scaling` jetzt Standardbaustein, 5 Trennzeichen, PQI-Modus „mit und ohne“, Präfix `type_`. Regel „scaling kein Standard“ aufgehoben. |
