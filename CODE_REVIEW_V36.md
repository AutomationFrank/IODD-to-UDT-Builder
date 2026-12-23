# CODE_REVIEW: IODD to UDT Builder V3.6

## V3.6 – umgesetzt (23.12.2026)
1. **Fehler behoben: Einheitentabelle.** `UnitMapper.UNIT_MAP` ist jetzt nach der offiziellen `IODD-StandardUnitDefinitions1.1.xml` (V1.1.9) aufgebaut, 688 Codes. In V3.5 waren 219 Einheiten falsch (ab Code 1419 fast alle verschoben), 52 fehlten, 33 Codes gab es offiziell nicht. Beispiele: 1552 = µS/cm, 1634 = hl/min, 1635 = hl/h.
2. **Auswirkung:** Bei diesen Codes ändern sich die Einheitentexte in UDT-Kommentaren, CSV, Excel und STEP 7 Symbolen. Datentypen, Bitlage, Feld-, Typ- und Dateinamen sowie die Konfiguration sind unverändert.
3. **Nicht vergebene Codes** erscheinen weiterhin als `Unit_<Code>`.
4. Neue Tests: `test_unit_codes_match_official_list`, `test_unassigned_unit_codes_stay_visible`. **96 Kerntests + 41 GUI-Tests bestanden.**
5. V3.5 und V3.6 an 3 echten IODDs (0004A6, 000667, 0007A3) in allen Sprachen verglichen: 39 UDTs identisch, diese Geräte nutzen in den Prozessdaten keinen der korrigierten Codes. EXE unter Windows gestartet, Fenster erscheint.

**Nicht geprüft:** Import der V3.6-Ausgabe im TIA Portal. Die offenen Punkte zu V3.5 (PQI-Byte am realen Master, `+` im Typnamen) gelten weiter.

## V3.5 – umgesetzt (18.12.2026)
1. **Fehler behoben: Lage des PQI-Bytes.** PQI ist das letzte Eingangsbyte des im TIA Portal angelegten Submoduls. Bis V3.4 stand es immer direkt hinter den Gerätedaten; bei größerem Submodul (z. B. VVB001: 20 Byte Daten, 24-Byte-Submodul) lasen UDT und STEP 7 Symbole das falsche Byte. Einzige Quelle ist jetzt `_pqi_byte_no`.
2. **Einstellung „PQI-Position“** (`pqi_input_mode`, `pqi_input_length`): Automatisch (kleinste passende Länge aus 1, 2, 4, 6, 8, 10, 12, 14, 16, 18, 24, 32), Direkt nach Gerätedaten (Verhalten bis V3.4), Fest (Liste oder 1–255). Zu kleine oder ungültige Längen brechen vor dem ersten Schreiben mit Meldung ab.
3. **Auffüllen:** `_append_pqi_padding` nutzt `ARRAY OF BYTE` nur ab geradem Byte und mit gerader Länge, sonst einzelne `BYTE`. Nur dann kommt eine Kommentarzeile hinzu. Ohne leere Bytes sind die Felder identisch zu V3.4.
   - **Name:** Jede PQI-Variante trägt jetzt `_<n>I+PQI` statt `_PQI`, z. B. `type_Ifm_VVB001PdIn_24I+PQI_en`. Damit ändern sich Datei- und Typnamen aller PQI-UDTs gegenüber V3.4.
4. **GSDML-Import** (XML oder ZIP, nur im Speicher gelesen): Serie aus dem Dateinamen, Master aus den DeviceAccessPoints, Submodule mit PQI inkl. Byteposition. Ältere ifm-GSDML nennen das Byte „Port Status“; es wird über „+ PQI“ im Submodulnamen erkannt. Nicht angeboten werden Submodule ohne PQI, reine Ausgangs-Submodule und solche mit PQI vor den Daten.
5. **Tabelle** „Master / Submodul je Gerät“: je Gerät Serie/Master und Submodul, „Master für alle Geräte“, nur passende Submodule, kleinstes vorgewählt. Auswahl gilt für die Sitzung und hat Vorrang; die GSDML-Pfade merkt sich die Konfiguration (`gsdml_files`).
6. **Prüfhinweis** zur PQI-Position in Einstellungen, Tabelle, Exportmeldung (mit Byte je Gerät), Info-Blatt der STEP 7 Excel und als Kommentar im UDT bei leeren Bytes.
7. **Oberfläche im moneo Design** (Vorlage: `moneo.css` des Nutzers): Seite #333333, Gruppen als Karten #414141 mit Titelleiste #555555, Buttons blau mit orangem Hover, Hauptaktionen orange mit dunkler Schrift, Schrift Roboto (Ersatz Segoe UI). Palette in `IFM`, Kartenstil und Titelleisten über `_apply_card_styles`. Datentabelle im Hauptfenster gleich hoch wie in V3.4.
8. **Feste Länge:** Eine eingetippte Länge schaltet jetzt selbst auf „Fest“; vorher wirkte nur die Auswahl aus der Liste. Die Exportmeldung nennt je Gerät die Zahl der leeren Bytes.
9. Geprüft: 94 Kerntests + 41 GUI-Tests. Byte-Offsets für alle Längen 1–32 in Submodulen bis 40 Byte nach den S7-Standardregeln nachgerechnet. GSDML AL16xx, AL1x0x (2 Stände), AL1300–1303, AL1900 eingelesen. V3.4 und V3.5 an 7 echten IODDs verglichen: Felder bei 5 identisch, 2 (VVB001) auf Byte 24 korrigiert. Ablauf ZIP → GSDML → Tabelle → Export im echten Fenster durchgespielt.

**Nicht geprüft:** Import im TIA Portal (auch das `+` im Typnamen) und PQI-Byte am realen Master. Die Gerätedaten stehen im größeren Submodul immer vorne (vom Nutzer bestätigt, 18.12.2026), die leeren Bytes dahinter.

**Bekannt:** Die älteren AL1300–AL1303/AL1900 bieten nur 1, 2, 4, 8, 16, 32 Byte. Dort feste Länge oder GSDML wählen, „Automatisch“ kann eine Länge wählen, die es nicht gibt.

## V3.4 – umgesetzt (02.12.2026)
1. **Export „STEP 7 Symbole“** (Nutzerwunsch) für SIMATIC Manager V5.7, dritter Button neben CSV und Excel. Ein Dialog fragt Startbyte Eingänge/Ausgänge, Mnemonik (Deutsch E/A oder Englisch I/Q) und ein optionales Symbol-Präfix. Erzeugt im Download-Ordner:
   - `<Basis>_S7_Symbole.xlsx`, Tabelle „Symbole“: Startadresse Eingänge in **B1**, Ausgänge in **B2** (gelbe Eingabezellen, 0..65535). Ab Zeile 5 Symbol, Adresse, Datentyp, Kommentar – die Adresse ist eine Formel (z. B. `="EW "&($B$1+0)`) und rechnet bei geänderter Startadresse neu. Dahinter **Skalierung** (z. B. `Wert * 0.1 = mm/s`, mit Offset `Wert * 0.01 - 5 = mm/s`, ohne Gradient `Wert = °C`), Gradient, Offset und Einheit als eigene Spalten; nur für Werte, nicht für BOOL/Bitteile. Für die Symboltabelle nur A–D ab Zeile 5 kopieren. Tabelle „Info“ mit den Einstellungen.
   - `<Basis>_S7_Symbole.sdf`: dieselben Zeilen im SDF-Format (Feldbreiten 24/12/10/80, cp1252, CRLF) für Tabelle > Importieren, mit den Startadressen aus dem Dialog fest eingetragen.
   - **Paket-/Sprachfenster** (ZIP, IODDfinder): eigener Button „STEP 7 Symbole exportieren (SIMATIC Manager)“ (AccentOutline) neben „Ausgewählte UDTs exportieren“, aktiv nur bei mindestens einer gewählten Kombination. Er erzeugt je Kombination nur Excel und SDF (keine UDTs) mit Startadresse 0 (in der Excel über B1/B2 einstellbar); die Mnemonik folgt der gewählten Sprache (DE = E/A, sonst I/Q). Gleiche Basisnamen erhalten `_2` … Keine Checkbox, keine Sitzungsoption.
   - **Tooltips:** `_ToolTip` bleibt jetzt über modalen Dialogen sichtbar (topmost), bricht lange Texte um, bleibt am Bildschirmrand und verschwindet beim Klick. Neue zweisprachige Tooltips auf Sprach-Buttons, Alles/Nichts, beiden Export-Buttons im Paketfenster und dem STEP 7 Button im Hauptfenster.
2. **Adressen** = Startbyte + Position im UDT (`_expand_udt_fields`, Freeze 2.2). Symbolnamen wie die UDT-Feldnamen (Namensstil, Typpräfix, Mehrbit-Regel), max. 24 Zeichen, eindeutig ohne Groß-/Kleinschreibung (`_2`, `_3` …). Kommentar wie im UDT, max. 80 Zeichen, `"` wird zu `'`. NotUsed-Lücken bekommen kein Symbol.
3. **Datentypen STEP 7 V5.x:** BOOL, BYTE (auch SINT/USINT), INT, WORD (UINT), DINT, DWORD (UDINT), REAL. Was V5.x nicht kennt (64 Bit, Strings, Arrays), wird als BYTE auf dem Startbyte abgelegt; der Kommentar beginnt mit „[n Byte ab hier, Typ]“.
4. **PQI** wie im UDT nach dem letzten PD-IN-Byte, wenn der PQI-Modus nicht „ohne“ ist: als BYTE oder als 6 BOOL (NewPar … PQ, reservierte Bits ohne Symbol).
5. Einstellungen des Dialogs gelten nur für die laufende Sitzung – bewusst keine neuen Schlüssel in `bitlayout_comment_config.json` (Freeze 2.5). UDT-, CSV- und Analyse-Excel-Ausgabe unverändert.
6. Tests: 11 Kerntests (`test_s7_*`: Adressen mit Startbyte, Bitposition = UDT-Position, Typzuordnung, nicht unterstützte Typen, Ausgänge, PQI, Namen 24 Zeichen/eindeutig/Präfix, Kommentarlänge, Adressbereich, SDF-Feldbreiten, Dateien) und 4 GUI-Tests (Button, Dialog zentriert und Export, ungültige Startadresse, ohne IODD). Dazu `test_s7_address_formula`, `test_s7_entries_relative_and_scaling`, `test_s7_scaling_only_for_values`, `test_s7_bulk_action_mnemonic_by_language`, `test_s7_bulk_udt_export_without_symbols` und GUI `test_s7_button_in_bulk_popup` (Text, Stil, Tooltips, Kopplung an die Auswahl, keine Checkbox). **80 Kerntests + 35 GUI-Tests bestanden.**

**Nicht geprüft:** Einfügen aus Excel und SDF-Import im echten SIMATIC Manager V5.7. Das SDF-Format folgt dem bekannten Aufbau (Felder in Anführungszeichen, feste Breiten); die genaue Schreibweise der Adresse im SDF (`EW 256` linksbündig) ist nicht gegen einen Export aus V5.7 abgeglichen.

## V3.3 – umgesetzt (27.11.2026)
1. **Disclaimer mit zwei Buttons** (Nutzerwunsch): Haken und OK entfallen. „Gelesen und verstanden / Read and understood“ bestätigt und schließt nur den Disclaimer, das Tool bleibt offen. „Beenden / Quit“, das Fenster-X und Esc beenden das Tool. Bestätigung wie bisher einmal je Version in `disclaimer_ok.txt` – nach dem Update auf 3.3 erscheint der Disclaimer also einmal neu.
2. Versionssprung auf 3.3, alle Dateien als `_V33`. Enthält die Review-Fixes 1–4 unten (im Repo seit dem ersten Commit, aber ohne EXE-Release).
3. Tests: `test_disclaimer_has_ack_and_quit_buttons`, `test_disclaimer_ack_button_closes_only_dialog`, `test_disclaimer_quit_button_closes_tool`, `test_disclaimer_window_close_quits_tool`. **64 Kerntests + 30 GUI-Tests bestanden.**

## Review 27.11.2026 (vor GitHub-Veröffentlichung) – behoben
| # | Befund | Behebung |
|---|---|---|
| 1 | `_format_enum_numeric_value` behandelte jeden Text mit „e“ als Exponentialzahl: `Yes` → `YE+s`, `ENABLE` → `0E+NABLE`, `Level` → `LE+vel` (betrifft Wertelisten im UDT-Kommentar, GUI, CSV, Excel). | Umformatierung nur noch bei echter Exponentialzahl (Regex). Zahlen unverändert. |
| 2 | In der EXE (PyInstaller) lag `bitlayout_comment_config.json` im temporären Entpackordner (`__file__`), der beim Beenden gelöscht wird – Einstellungen gingen bei jedem Neustart verloren. | `_app_base_dir()`: bei EXE der Ordner der EXE, sonst wie bisher der Ordner der .py-Datei (Freeze 2.5 sinngemäß). |
| 3 | `load_translations` setzte den Namespace bei einer defekten Übersetzungsdatei nicht zurück. | `finally` |

| 4 | Haftungsausschluss wie im AL15 Flow Builder (Nutzerwunsch): „kein offizielles ifm-Produkt“, nicht signiert, Nutzung auf eigenes Risiko. | `DISCLAIMER_DE`/`DISCLAIMER_EN` vor dem bisherigen Hinweis, Titel „Haftungsausschluss / Disclaimer“, Button „Beenden / Quit“ (auch beim Schließen des Fensters ohne Haken). (In V3.3 durch zwei Buttons ersetzt, siehe oben.) Erscheint einmal je Version; Bestätigung in `disclaimer_ok.txt` neben der Konfigurationsdatei. Steht auch in der Info und im README. |

Neue Tests: `test_numeric_format_keeps_text_values`, `test_config_path_next_to_exe_when_frozen`, `test_load_translations_restores_namespace_on_error`, `test_disclaimer_text_like_al15`, `test_disclaimer_accepted_once_per_version`, GUI `test_disclaimer_in_startup_and_info`. **64 Kerntests + 26 GUI-Tests bestanden.**

## Review 27.11.2026 – Hinweise (nicht geändert, Freeze 2.1/2.3 betroffen)
| # | Hinweis |
|---|---|
| A | Standard-Zugriff (nicht optimiert) in TIA: INT/UINT/REAL/DINT u. ä. beginnen immer auf einer geraden Byteadresse, ein STRUCT belegt immer eine gerade Byteanzahl. Liegt ein 16/32-Bit-Feld in der IODD auf einer ungeraden Byteadresse, fügt TIA ein Füllbyte ein und die UDT-Offsets passen nicht mehr zum Prozessabbild. Das Tool prüft das nicht. Vorschlag: Warnung oder Aufteilung in BYTEs. |
| B | `DataTypeMapper` bildet `StringT`/`OctetStringT` mit 16/32/64 Bit auf INT/DINT/LINT ab (statt BYTE-Array). |
| C | Im Bulk-Export mit einem gewählten Paket, aber einem ungültigen weiteren ZIP, wird die Bulk-Übersicht statt der Detailansicht gezeigt. |
| D | `Downloads/IODDfinderCache` wird nie aufgeräumt. |

## V3.2 – umgesetzt
1. **Standardkonfiguration des Nutzers** als `BitLayoutApp.DEFAULT_CONFIG` – einzige Quelle aller Defaults. Abweichungen zu vorher: `scaling` als 6. Standardbaustein, 5 Trennzeichen, PQI-Modus `both`, Präfix `type_`.
2. **Fest eingetragene Altwerte entfernt:** `'type'` stand an fünf Stellen, `'without'` an drei. Alle lesen jetzt aus `DEFAULT_CONFIG` (Test verhindert Rückfall).
3. **Vorhandene Konfigurationsdatei hat Vorrang.** Wer bereits eine `bitlayout_comment_config.json` hat, behält seine Werte. Für die neuen Standards die Datei löschen oder das Tool einmal mit diesen Werten speichern.

**Auswirkung auf Exporte (bei Standardwerten):** Dateinamen beginnen mit `type_` (z. B. `type_Ifm_SM6420PdIn_PQI_en.udt`), pro IN-Richtung entstehen zwei Dateien (mit und ohne PQI), Kommentare enden mit der Skalierung, wenn die IODD eine liefert.

## V3.1 – umgesetzt
1. **PQI-Kommentare folgen der Exportsprache** (freigegebene Freeze-Änderung). Gilt für die 8 BOOL-Kommentare und den BYTE-Kommentar. Im Bulk-Export bekommt jede Datei die Sprache ihrer IODD. Exportsprachen außer `de` ergeben Englisch (bisher fiel eine unbekannte Sprache auf Deutsch zurück).
2. Neuer Test stellt sicher, dass die UDT-Erzeugung (`_append_pqi_fields`, `_byte_layout_comment`) die GUI-Sprache nicht mehr verwendet.

**Hinweis:** Wer bisher mit deutscher Oberfläche eine nicht-deutsche IODD exportiert hat, bekommt die PQI-Kommentare jetzt auf Englisch. Feldnamen und Struktur sind unverändert.

## V3.0 – umgesetzt
1. **Skalierungskommentar in der Exportsprache:** Bisher richtete er sich nach der GUI-Sprache und war deshalb bei deutscher Oberfläche immer deutsch. Jetzt: `Scaling: value × …`, außer die Exportsprache ist Deutsch (`Skalierung: Wert × …`). Im Bulk-Export erhält jede Datei ihre eigene Sprache.
2. **Gleiche Regel für die Bitbelegung gruppierter Bytes** („Not used“ / „Nicht verwendet“), damit ein UDT nicht gemischtsprachig ist.
3. **Button „UDT-Export-Einstellungen“:** umbenannt, eigene Zeile direkt über „UDT exportieren“, neuer Stil `AccentOutline.TButton` (orange Rahmen und Schrift, beim Hover orange gefüllt). Dialogtitel angepasst.
4. **Architektur-Freeze** im Code verankert (Modulkopf verweist auf `ARCHITECTURE_FREEZE_V30.md`).

## Prüfrunde – gefunden und behoben
| # | Befund | Behebung |
|---|---|---|
| 1 | Test „scaling ist Standardbaustein“ prüfte nur den Teststub; der echte Code hatte `scaling` nie als Standard. Die Doku behauptete das Gegenteil. | `DEFAULT_COMMENT_PARTS` als Klassenkonstante, Stub nutzt sie. Festgelegt: `scaling` ist wählbar, nicht Standard (Freeze-Regel „Standardergebnis unverändert“). |
| 2 | Sprachabfrage-Dialog nur Englisch | zweisprachig |
| 3 | Statuszeile, Excel-, CSV- und Parse-Meldungen teils nur Deutsch, teils fest „Fehler“ als Titel | zweisprachig über `tr()` bzw. de/en |
| 4 | Geräteinfo „Kollisionen gesamt“ nur Deutsch | zweisprachig |
| 5 | `_detect_embedded_languages_for_file` setzte den Namespace bei Fehlern nicht zurück | `finally` |
| 6 | openpyxl-Hinweis nannte `pip` statt `py -m pip` | korrigiert, zweisprachig |
| 7 | CODE_REVIEW_V29 enthielt die Abschnitte V2.8/V2.9 nicht mehr, KI_ARCHITECTURE_V29 hatte falsche Versionsangaben (z. B. „seit V2.9 kein load“, richtig V2.7) | Doku neu und bereinigt |
| 8 | Veralteter Kommentar „Architecture and audit: KI_ARCHITECTURE.md …“ im Code | ersetzt durch Verweis auf die V3.0-Doku |

## Offene Vorschläge
| Priorität | Vorschlag |
|---|---|
| Hoch | Exportordner wählbar, Rückfrage vor dem Überschreiben |
| Mittel | Gradient/Offset im CSV und als GUI-Spalte |
| Mittel | `displayFormat` in den Skalierungskommentar |

## Prüfung
- **V3.2: 59 Kerntests + 25 GUI-Tests bestanden.** Neu: `DEFAULT_CONFIG` == Vorgabe, `_normalize_comment_config({})` == Vorgabe, gespeicherte Datei == Vorgabe, Rückfall ungültiger Werte, vorhandene Konfiguration hat Vorrang, Standard-Dateinamen, Standardkommentar mit Skalierung und 5 Trennzeichen, keine fest eingetragenen Altwerte, GUI startet mit Vorgabe.
- Stand V3.1:
- **V3.1: 51 Kerntests + 24 GUI-Tests bestanden.** Neu: PQI-Bits und PQI-Byte in Exportsprache unabhängig von der GUI-Sprache, andere Exportsprachen ergeben Englisch, Bulk mit en und de in einem Lauf, keine GUI-Sprache in der UDT-Erzeugung.
- Stand V3.0:
- **46 Kerntests + 24 GUI-Tests bestanden.**
- Neu: Skalierung Englisch bei Exportsprache en/fr/zh/ohne trotz deutscher GUI, Deutsch nur bei de (auch bei englischer GUI), Bulk mit en und de in einem Lauf, Bitbelegung in Exportsprache, `scaling` wählbar aber kein Standard, keine direkten `messagebox`-Aufrufe, Freeze-Verweis im Modul, Button-Stil/-Position/-Texte, Dialogtitel, zweisprachige Sprachabfrage.
- **Nicht geprüft:** Aussehen unter Windows, TIA-Import, echte IODD-Pakete.
