# IODD to UDT Builder

> **Haftungsausschluss:** Diese Software ist kein offizielles ifm-Produkt. Sie wird ausschließlich zu Demonstrations- und Evaluierungszwecken bereitgestellt und wurde als internes Werkzeug / Prototyp entwickelt. Sie wird von ifm weder freigegeben noch unterstützt oder gepflegt und ist nicht nach offiziellen Produkt-, Qualitäts- oder Sicherheitsstandards getestet. Die Anwendung ist nicht digital signiert; Betriebssystem oder Virenschutz können beim Start warnen. Die Nutzung erfolgt vollständig auf eigenes Risiko.
>
> **Disclaimer:** This software is not an official ifm product. It is provided for demonstration and evaluation purposes only and has been developed as an internal/prototype tool. It is not released, supported, or maintained by ifm and is not tested according to official product quality or security standards. The application is not digitally signed, so your operating system or antivirus software may display a warning when starting it. Use of this tool is entirely at your own risk.

Tkinter-Werkzeug für Windows: liest eine IO-Link-IODD (XML oder ZIP, auch mehrere ZIPs im Bulk), analysiert ProcessData IN/OUT und erzeugt PLC-Datentypen (`.udt`) für TIA Portal (S7-1500) sowie CSV- und Excel-Analysen.

## Funktionen
- IODD laden als XML (Haupt-XML + optionale Übersetzung `*-xx.xml`) oder ZIP; Direktdownload über den IODDfinder
- Bitlayout (raw / logisch / gespiegelt) mit Kollisionsprüfung
- UDT-Export mit optionalem PQI-Byte (Port Qualifier Information), Mehrbit-Felder als BOOLs oder BYTE
- PQI-Position nach Eingangslänge des Submoduls im TIA Portal: automatisch, fest oder je Gerät aus der GSDML des IO-Link Masters (Tabelle Master-Serie / Submodul); leere Bytes werden aufgefüllt, die Länge steht im Namen (z. B. `_24I+PQI`). **Die Lage des PQI-Bytes muss im Projekt immer geprüft werden.**
- Kommentarbausteine (Einheit, Beschreibung, Bereich, Werte, Datentyp, Skalierung) frei konfigurierbar
- Oberfläche Deutsch/Englisch; UDT-Kommentare folgen der Sprache der IODD
- Symboltabelle für SIMATIC Manager V5.7 (STEP 7 classic): Excel zum Kopieren in den Symbol-Editor (Startadressen in der Datei änderbar, Skalierung „Wert * Gradient = Einheit“) und SDF zum Importieren, Mnemonik E/A oder I/Q; im Paket-/Sprachfenster eigener Button „STEP 7 Symbole exportieren (SIMATIC Manager)“ für alle gewählten Kombinationen (Mnemonik nach Sprache: DE = E/A, sonst I/Q)
- Export in den Download-Ordner des Benutzers

## Starten
Voraussetzung: Python 3.9+ (nur Standardbibliothek). Für den Excel-Export optional `openpyxl`.

```powershell
py IODD_to_UDT_Builder_V36.py
```

```powershell
py -m pip install openpyxl
```

Eine fertige Windows-EXE (ohne Python-Installation lauffähig, openpyxl enthalten) gibt es unter [Releases](../../releases/latest) – aktuell [IODD_to_UDT_Builder_V36.exe](../../releases/download/v3.6/IODD_to_UDT_Builder_V36.exe).

## Tests
```powershell
py test_IODD_to_UDT_Builder_V36.py
```

```powershell
py test_gui_smoke_V36.py
```

## Weiterentwicklung
Vor jeder Änderung `ARCHITECTURE_FREEZE_V36.md` lesen – dort sind die eingefrorenen Verträge (UDT-Format, Bitkoordinaten, Fachregeln, Dateinamen, Konfiguration) festgelegt. Ergänzend: `KI_ARCHITECTURE_V36.md`, `CODE_REVIEW_V36.md`.

## Grenzen
Kein TIA-Compiler- oder Hardwaretest. Mehrere ProcessData-Varianten, skalare ProcessData und verschachtelte RecordItems werden bewusst mit Fehler abgelehnt.

## Lizenz / License
Apache License 2.0 – siehe [LICENSE](LICENSE) und [NOTICE](NOTICE). / See [LICENSE](LICENSE) and [NOTICE](NOTICE).
