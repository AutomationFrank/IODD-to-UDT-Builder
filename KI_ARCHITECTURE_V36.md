# KI_ARCHITECTURE: IODD to UDT Builder V3.6

Revision 23.12.2026. **Verbindlich ist `ARCHITECTURE_FREEZE_V36.md`.** Die vollständige technische Beschreibung steht im Modulkopf von `IODD_to_UDT_Builder_V36.py`. Diese Datei fasst die Entwicklung zusammen.

## Zweck
Tkinter-Werkzeug (Windows, Python 3.9+): IODD als XML oder ein bzw. mehrere ZIPs laden, ProcessData IN/OUT analysieren, TIA-UDTs (`.udt`, S7-1500), CSV und Excel-Analysen exportieren.

## Wichtige Bausteine
| Baustein | Aufgabe |
|---|---|
| `IFM`, `apply_ifm_theme` | Palette und Styles: moneo Design (V3.5); `TButton` blau, `Accent.TButton` (Hauptaktion), `AccentOutline.TButton` (wichtige Nebenaktion) |
| `UnitMapper` | IODD-unitCode → Einheit, Tabelle nach `IODD-StandardUnitDefinitions1.1.xml` (V3.6) |
| `_mb` | Meldungen immer mittig über dem Hauptfenster |
| `_center_window` | Zentriert jedes Popup |
| `_export_lang()` | Sprache aller generierten UDT-Texte inkl. PQI: `de` nur bei deutscher Exportsprache, sonst `en` |
| `DEFAULT_CONFIG` | Einzige Quelle aller Standardwerte (V3.2, vom Nutzer vorgegeben); `DEFAULT_COMMENT_PARTS` und `DEFAULT_PREFIX` leiten sich daraus ab |
| `_build_export_settings_panel` | Einziger Ort der Export-Einstellungen (Dialog + Bulk-Fenster) |
| `_pqi_byte_no(layout)` | Einzige Quelle der PQI-Position (UDT, Dateiname, STEP 7 Symbole); Vorrang GSDML-Auswahl vor `pqi_input_mode` |
| `parse_gsdml` / `load_gsdml_file` | GSDML (XML/ZIP) → Master und Submodule mit PQI-Byteposition |
| `show_pqi_master_table` | Tabelle Gerät × Master-Serie × Submodul, gemeinsam für Dialog und Bulk-Fenster |
| `_handle_zip_files` / `_select_bulk_languages` | Bulk-Ablauf für alle ZIPs |
| `_poll_download` | Download-Überwachung per `root.after` |

## Versionsverlauf (Kurzfassung)
| Version | Kern der Änderung |
|---|---|
| V2.2 | ifm Dark Theme, PQI-Option, Code-Review mit Schutzprüfungen |
| V2.3 | Name IODD_to_UDT_Builder, ZIP/Bulk, Export-Einstellungen |
| V2.4 | Mehrbit-Regel (2..7 Bits), Herstellername aus IODD |
| V2.5 | Zusammenführung aller Stände, Bulk-Dialog zurück, Excel-Export, Theme überarbeitet |
| V2.6 | Popups mittig, Hersteller/Produkt/IO-Link im Bulk, Skalierung, Trennzeichen |
| V2.7 | „In GUI laden“ entfernt, Einstellungen im Bulk-Fenster, zwei Trennzeichen |
| V2.8 | Download-Umschalter ohne Mehrfach-Popup, zwei XML, Name ohne Unterstriche, KI-Beschreibung im Code |
| V2.9 | TIA Attribute und Export als eigene Gruppen |
| V3.0 | Architektur-Freeze, UDT-Texte in Exportsprache, Button „UDT-Export-Einstellungen“, Prüfrunde |
| V3.1 | PQI-Kommentare folgen der Exportsprache (Freeze-Änderung freigegeben) |
| V3.2 | Standardkonfiguration des Nutzers als `DEFAULT_CONFIG` eingefroren |
| V3.3 | Review-Fixes vor GitHub, Haftungsausschluss mit Buttons „Gelesen und verstanden“ und „Beenden / Quit“ |
| V3.4 | Export „STEP 7 Symbole“: Symboltabelle für SIMATIC Manager V5.7 als Excel (kopieren/einfügen) und SDF (Import) |
| V3.5 | PQI-Position nach Submodul-Eingangslänge (auto/direkt/fest), Auffüllen leerer Bytes, GSDML-Import mit Master-/Submodul-Tabelle, Prüfhinweis, Oberfläche im moneo Design |
| V3.6 | Einheitentabelle nach offizieller IODD-Einheitenliste korrigiert (688 Codes) |
