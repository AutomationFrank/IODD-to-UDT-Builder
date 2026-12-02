# KI_ARCHITECTURE: IODD to UDT Builder V3.4

Revision 14.10.2026. **Verbindlich ist `ARCHITECTURE_FREEZE_V34.md`.** Die vollständige technische Beschreibung steht im Modulkopf von `IODD_to_UDT_Builder_V34.py`. Diese Datei fasst die Entwicklung zusammen.

## Zweck
Tkinter-Werkzeug (Windows, Python 3.9+): IODD als XML oder ein bzw. mehrere ZIPs laden, ProcessData IN/OUT analysieren, TIA-UDTs (`.udt`, S7-1500), CSV und Excel-Analysen exportieren.

## Wichtige Bausteine
| Baustein | Aufgabe |
|---|---|
| `IFM`, `apply_ifm_theme` | Palette und Styles: `TButton` neutral, `Accent.TButton` (Hauptaktion), `AccentOutline.TButton` (wichtige Nebenaktion) |
| `_mb` | Meldungen immer mittig über dem Hauptfenster |
| `_center_window` | Zentriert jedes Popup |
| `_export_lang()` | Sprache aller generierten UDT-Texte inkl. PQI: `de` nur bei deutscher Exportsprache, sonst `en` |
| `DEFAULT_CONFIG` | Einzige Quelle aller Standardwerte (V3.2, vom Nutzer vorgegeben); `DEFAULT_COMMENT_PARTS` und `DEFAULT_PREFIX` leiten sich daraus ab |
| `_build_export_settings_panel` | Einziger Ort der Export-Einstellungen (Dialog + Bulk-Fenster) |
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
