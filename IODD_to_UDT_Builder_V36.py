#!/usr/bin/env python3
"""IODD to UDT Builder V3.6  (Datei: IODD_to_UDT_Builder_V36.py)

=====================================================================================
KI_ARCHITECTURE – Beschreibung fuer KI-Assistenten, die dieses Tool weiterentwickeln
=====================================================================================
Diese Datei ist die EINZIGE Codebasis. Sie ist selbsterklaerend: Lies diesen Kopf vollstaendig,
bevor du etwas aenderst. Externe Doku (KI_ARCHITECTURE_Vxx.md, CODE_REVIEW_Vxx.md) ist nur ergaenzend.

ZWECK
  Tkinter-Desktop-Tool (Windows, Python 3.9+). Liest IO-Link-IODD-Dateien (XML oder ZIP-Pakete,
  einzeln oder als Bulk), analysiert ProcessData IN/OUT und erzeugt Siemens-TIA-Portal-UDTs
  (SCL-Quelltext *.udt, S7-1500), CSV- und Excel-Analysen, STEP 7 V5.x Symboltabelle (Excel + SDF). Zielgruppe: ifm-Vertrieb/Applikation.

ABHAENGIGKEITEN
  Nur Standardbibliothek. Optional openpyxl (nur Excel-Export, wird lazy importiert).

ARCHITEKTUR (oben nach unten in dieser Datei)
  IFM / apply_ifm_theme   moneo Farbpalette (V3.5) + ttk-Styles. TButton blau, Accent.TButton (orange) nur fuer
                          Hauptaktionen, Hint.TLabel/Dim.TLabel fuer Hinweise.
  _apply_card_styles      Gruppen (LabelFrame) als Karten: Kartenfarbe fuer Kinder, Titelleiste. Laeuft nach setup_ui,
                          Sprachwechsel und in _center_window (Popups); neue Widgets brauchen keinen eigenen Stil.
  _ParentedMessageBox _mb Wrapper um tkinter.messagebox, setzt parent=root -> Meldungen mittig.
  _ToolTip                Minimaler Tooltip.
  UnitMapper              IODD-unitCode -> Einheitentext. Tabelle nach IODD-StandardUnitDefinitions1.1.xml (V3.6),
                          Codes nur gegen diese offizielle Liste aendern.
  DataTypeMapper          IODD-Datentyp + Bitlaenge -> S7-Typ.
  parse_gsdml / load_gsdml_file (V3.5)  GSDML (XML/ZIP) -> Master + IO-Link-Submodule mit PQI-Byteposition.
  FieldInfo               Ein ProcessData-Feld inkl. raw/logical/mirrored-Bitpositionen, gradient, offset.
  TelegramLayout          Alle Felder einer Richtung + Bitkarten + Kollisionen.
  BitLayoutBuilder        Koordinatenberechnung:
                            logical_start = total_bits - bitOffset - bitLength   (IODD zaehlt von hinten)
                            mirrored      = Bit innerhalb des Bytes gespiegelt     (= UDT-Bitposition)
  BitLayoutApp            GUI + Parser + Konfiguration + Export (eine grosse Klasse).

DATENFLUSS
  XML/ZIP -> parse_iodd_file -> parse_process_data_section -> FieldInfo -> BitLayoutBuilder.build_layout
  -> layout_in / layout_out -> Tabellen/Bitmaps/Kollisionen -> generate_udt_code / CSV / Excel.
  STEP 7 Symbole (V3.4): _s7_symbol_rows nutzt _expand_udt_fields -> Adresse = Startbyte + UDT-Position,
  Symbole und UDT treffen also dasselbe Byte/Bit. Startadressen/Mnemonik/Praefix nur fuer die Sitzung (keine Konfig).

LADEPFADE (es gibt genau diese drei, keine weiteren anlegen)
  1. XML lokal:  browse_files -> Haupt-XML (ohne Sprachsuffix) + optional Uebersetzung *-xx.xml.
                 Explizit gewaehlte Uebersetzung wird verwendet (V2.8). Mehrere -> Sprachabfrage.
  2. ZIP lokal (1..n) und 3. ZIP-Download aus IODDfinder: beide -> _handle_zip_files
                 -> _discover_zip_package (+ _package_identity) -> _select_bulk_languages
                 (Matrix Hersteller/Produkt/IO-Link x Sprache + eingebettete Export-Einstellungen)
                 -> Export. Genau 1 Kombination: Geraet bleibt in der GUI. Mehrere: _show_bulk_result.

DOWNLOAD-UEBERWACHUNG (V2.8)
  wait_for_ioddfinder_download ist ein UMSCHALTER. Polling ausschliesslich ueber root.after
  (_poll_download), Zustand in self._download_wait (None = inaktiv). KEINE Schleifen mit
  root.update()/time.sleep – das fuehrte zu verschachtelten Warteschleifen und mehrfachen Popups.

GUI-AUFBAU (V2.9)
  Zeile 2 des Hauptfensters ist builder_row mit drei gleichrangigen Gruppen:
    links (Gewicht 2): LabelFrame 'UDT-Kommentar' = Elemente, Listen 1-4/5-8, Trennzeichen 1-5/5-8, Vorschau
    rechts (Gewicht 1): LabelFrame 'TIA Attribute' (oben) und LabelFrame 'Export' (darunter, fuellt Rest)
  separator_editor_frame (im UDT-Kommentar) hat nur 2 Spalten; seine Kinder ausser preview_frame
  werden in _refresh_comment_builder_ui neu aufgebaut.

ARCHITECTURE FREEZE (ab V3.0)
  ARCHITECTURE_FREEZE_V36.md im selben Ordner ist VERBINDLICH. Eingefrorene Vertraege (UDT-Format,
  Bitkoordinaten, Fachregeln, Dateinamen, Konfigurationsschluessel, Ladepfade, GUI-Grundstruktur,
  UI-Regeln, Laufzeitverhalten, Abhaengigkeiten) nur nach ausdruecklicher Freigabe des Nutzers aendern.
  Immer von der zuletzt freigegebenen Version ausgehen, nie von aelteren Staenden.

SPRACHE DER UDT-INHALTE (V3.0, PQI ab V3.1)
  Alle generierten Kommentartexte im UDT (Skalierung, Bitbelegung gruppierter Bytes, PQI) folgen der
  EXPORTSPRACHE (current_language_code der geladenen IODD): Deutsch nur bei 'de', sonst Englisch.
  Methode: _export_lang(). Die GUI-Sprache (current_ui_language) steuert nur die Oberflaeche.
  Keine Ausnahmen (PQI seit V3.1 ebenfalls Exportsprache).

STANDARDKONFIGURATION (V3.2)
  BitLayoutApp.DEFAULT_CONFIG ist die EINZIGE Quelle aller Standardwerte (vom Nutzer vorgegeben).
  _normalize_comment_config({}) liefert exakt DEFAULT_CONFIG. Gilt beim ersten Start bzw. ohne
  bitlayout_comment_config.json und als Rueckfallwert bei ungueltigen Einzelwerten.

REGELN FUER AENDERUNGEN
  - Jedes neue Toplevel: transient(root) + self._center_window(dialog[, w, h]).
  - Meldungen immer ueber _mb.showinfo/showwarning/showerror, Dateidialoge mit parent=self.root.
  - Programmname in der GUI nur ueber APP_NAME ('IODD to UDT Builder', ohne Unterstriche).
  - Alle sichtbaren Texte zweisprachig (self.current_ui_language 'de'/'en', ui_texts + self.tr()).
  - Neue persistente Einstellung: tk-Variable in __init__, Schluessel in _normalize_comment_config
    (mit Default + Validierung), Laden in BEIDEN Zweigen von _load_comment_config, Speichern in
    _save_comment_config, ggf. in _snapshot_export_settings aufnehmen.
  - Export-Einstellungen nur in _build_export_settings_panel pflegen (wird im Dialog UND im
    Bulk-Fenster verwendet). Variablen-Traces dort registrieren und in cleanup() entfernen.
  - Variablen-Traces in Dialogen immer wieder entfernen (sonst wachsen sie bei jedem Oeffnen).
  - Exportnamen: _build_export_basename = <Praefix>[Hersteller]<Sep1>[Sensor]PdIn|PdOut[_<n>I+PQI]<Sep2>[Sprache].
    <n> = Eingangslaenge des Submoduls (_pqi_byte_no), steht bei jeder PQI-Variante. Das + verlangt in TIA Anfuehrungszeichen.
  - Feldnamen: _format_udt_field_name (Stil + optionaler Typpraefix x, i, ui, r ...).

FACHREGELN
  - PQI (Port Qualifier) nur an ProcessData IN, Bit 0..7 = Reserved0, Reserved1, NewPar, SubstDev,
    PortActive, DevCom, DevErr, PQ; wahlweise 8 BOOL oder 1 BYTE; Modus ohne/mit/beide (Name: _<n>I+PQI).
  - PQI-Position (V3.5): PQI = letztes Eingangsbyte des im TIA Portal gewaehlten Submoduls, NICHT zwingend direkt
    hinter den Geraetedaten. Einzige Quelle: _pqi_byte_no(layout) (UDT und STEP 7 Symbole). Vorrang: Auswahl je
    Geraet aus der GSDML-Tabelle (pqi_submodule_choice) > Einstellung pqi_input_mode (auto / device / fixed).
    Leere Bytes: _append_pqi_padding. Arrays nur ab geradem Byte und mit gerader Laenge (S7-Standardlayout).
  - Mehrbit-Regel: Nur ein zusammenhaengendes Feld mit 2..7 Bits loest (optional) die BYTE-Darstellung
    des ganzen betroffenen Bytes aus; einzelne BOOLs nie. Kommentar dokumentiert Bit 0..7.
  - Skalierung: gradient/offset aus RecordItemRef (nicht-triviale bevorzugt), Kommentarbaustein 'scaling'.
  - Gesperrt (ValueError): mehrere ProcessData-Varianten, skalare ProcessData, verschachtelte RecordItems.

KONFIGURATION
  bitlayout_comment_config.json neben dieser Datei. Schluessel siehe _normalize_comment_config.

TESTS (gleicher Ordner)
  test_IODD_to_UDT_Builder_Vxx.py  Kernlogik ohne Bildschirm (BitLayoutApp.__new__ + Var-Stubs).
  test_gui_smoke_Vxx.py            GUI-Verdrahtung mit MagicMock-Widgets: Aufbau, Zentrierung aller
                                   Popups, Layout-Positionen, Download-Umschalter.
  Nach jeder Aenderung beide ausfuehren. Visuelle Pruefung unter Windows bleibt manuell.

GRENZEN
  Kein TIA-Compiler- oder Hardwaretest. Physisches Speicherlayout in optimierten DBs nicht garantiert.
"""
import csv

# Doku im selben Ordner: ARCHITECTURE_FREEZE_V36.md (verbindlich), KI_ARCHITECTURE_V36.md, CODE_REVIEW_V36.md.
import json
import unicodedata
import os
import re
import time
import zipfile
import webbrowser
from decimal import Decimal, InvalidOperation
from pathlib import Path
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import xml.etree.ElementTree as ET
from dataclasses import dataclass, field
from typing import List, Dict, Optional, Tuple
import sys


def _app_base_dir() -> Path:
    """Ordner fuer die Konfigurationsdatei: neben der .py-Datei bzw. neben der EXE.
    Bei einer PyInstaller-EXE zeigt __file__ in einen temporaeren Ordner, der beim Beenden geloescht wird."""
    if getattr(sys, 'frozen', False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent

# moneo Design (V3.5): zentrale Farbpalette, Werte aus moneo.css des Nutzers
IFM = {
    # Flaechen: page = Fenster, panel = Gruppen (Karten), tile = Titelleisten, marked = Hover/Auswahl, field = Eingaben
    "bg": "#333333", "bg_alt": "#414141", "bg_input": "#2C2C2C",
    "bg_hover": "#555555", "bg_select": "#707070",
    # Text
    "fg": "#FFFFFF", "fg_dim": "#C2C2C2", "fg_on_accent": "#333333",
    # Orange fuer Hauptaktionen, Hover und Akzente; Blau fuer uebrige Buttons
    "accent": "#FF9900", "accent_dk": "#D98200", "accent_lt": "#FFB84D",
    "blue": "#596B81", "blue_border": "#7295C2",
    # Status
    "ok": "#6BC149", "warn": "#FDCD33", "err": "#E0493B",
    "border": "#555555", "field_line": "#6C6C6C", "row_line": "#222222",
}


def _ui_font_family(root) -> str:
    """Roboto wie im moneo Design, sonst Segoe UI."""
    try:
        from tkinter import font as tkfont
        return 'Roboto' if 'Roboto' in tkfont.families(root) else 'Segoe UI'
    except Exception:
        return 'Segoe UI'


def apply_ifm_theme(root):
    """Theme vor dem Aufbau der UI setzen, auch fuer neue Dialog-Widgets."""
    root.configure(background=IFM['bg'])
    family = _ui_font_family(root)
    try:
        from tkinter import font as tkfont
        for name in ('TkDefaultFont', 'TkTextFont', 'TkMenuFont', 'TkHeadingFont'):
            tkfont.nametofont(name, root=root).configure(family=family, size=9)
    except Exception:
        pass
    # Tk-Widgets und Combobox-Popdowns, einschliesslich spaeterer Dialoge.
    for pattern, value in {
        '*Toplevel.background': IFM['bg'],
        '*Text.background': IFM['bg_input'],
        '*Text.relief': 'flat', '*Text.borderWidth': 0, '*Text.highlightThickness': 1,
        '*Listbox.relief': 'flat', '*Listbox.borderWidth': 0, '*Listbox.highlightThickness': 1,
        '*Text.foreground': IFM['fg'],
        '*Text.insertBackground': IFM['accent'],
        '*Text.selectBackground': IFM['bg_select'],
        '*Text.selectForeground': IFM['fg'],
        '*Text.highlightBackground': IFM['field_line'],
        '*Text.highlightColor': IFM['accent'],
        '*Listbox.background': IFM['bg_input'],
        '*Listbox.foreground': IFM['fg'],
        '*Listbox.selectBackground': IFM['bg_select'],
        '*Listbox.selectForeground': IFM['fg'],
        '*Listbox.highlightBackground': IFM['field_line'],
        '*Listbox.highlightColor': IFM['accent'],
    }.items():
        root.option_add(pattern, value, 80)
    style = ttk.Style(root)
    style.theme_use('clam')
    style.configure('.', background=IFM['bg'], foreground=IFM['fg'],
                    bordercolor=IFM['border'], lightcolor=IFM['border'],
                    darkcolor=IFM['border'], focuscolor=IFM['accent'])
    style.configure('TFrame', background=IFM['bg'])
    # Gruppen als Karten mit Titelleiste
    style.configure('TLabelframe', background=IFM['bg_alt'], bordercolor=IFM['border'], lightcolor=IFM['bg_alt'],
                    darkcolor=IFM['bg_alt'], labeloutside=True, labelmargins=(0, 4, 0, 4))
    style.configure('TLabelframe.Label', background=IFM['bg_alt'], foreground=IFM['fg'], font=(family, 10))
    style.configure('CardTitle.TLabel', background=IFM['bg_hover'], foreground=IFM['fg'], font=(family, 10), padding=(10, 0))
    # Buttons: blau mit blauem Rahmen, Hover orange
    style.configure('TButton', background=IFM['blue'], foreground=IFM['fg'], padding=(10, 5),
                    bordercolor=IFM['blue_border'], lightcolor=IFM['blue'], darkcolor=IFM['blue'], focuscolor=IFM['blue'])
    hover = [('disabled', IFM['bg_alt']), ('pressed', IFM['accent_dk']), ('active', IFM['accent'])]
    hover_text = [('disabled', IFM['fg_dim']), ('pressed', IFM['fg_on_accent']), ('active', IFM['fg_on_accent'])]
    hover_line = [('disabled', IFM['border']), ('active', IFM['accent']), ('focus', IFM['accent'])]
    hover_edge = [('disabled', IFM['bg_alt']), ('pressed', IFM['accent_dk']), ('active', IFM['accent'])]
    style.map('TButton', background=hover, foreground=hover_text, bordercolor=hover_line,
              lightcolor=hover_edge, darkcolor=hover_edge, focuscolor=hover_edge)
    # Primaere Aktionen (Laden, UDT-Export, Bulk-Export): orange gefuellt, dunkle Schrift
    style.configure('Accent.TButton', background=IFM['accent'], foreground=IFM['fg_on_accent'],
                    bordercolor=IFM['accent'], lightcolor=IFM['accent'], darkcolor=IFM['accent'],
                    focuscolor=IFM['accent'], font=(family, 10, 'bold'))
    light_edge = [('disabled', IFM['bg_alt']), ('pressed', IFM['accent_dk']), ('active', IFM['accent_lt'])]
    style.map('Accent.TButton', background=light_edge, lightcolor=light_edge, darkcolor=light_edge, focuscolor=light_edge,
              foreground=[('disabled', IFM['fg_dim'])], bordercolor=[('disabled', IFM['border']), ('focus', IFM['fg'])])
    # Wichtige Neben-Aktion (UDT-Export-Einstellungen): orange Rahmen + Schrift, beim Hover orange gefuellt
    style.configure('AccentOutline.TButton', background=IFM['bg_input'], foreground=IFM['accent'],
                    bordercolor=IFM['accent'], lightcolor=IFM['bg_input'], darkcolor=IFM['bg_input'],
                    focuscolor=IFM['bg_input'], padding=(10, 6), font=(family, 10, 'bold'))
    style.map('AccentOutline.TButton', background=hover, foreground=hover_text, bordercolor=hover_line,
              lightcolor=hover_edge, darkcolor=hover_edge, focuscolor=hover_edge)
    # Beschriftungen und Schalter: Grundstil auf der Seite, 'Card.*' innerhalb einer Gruppe (siehe _apply_card_styles)
    style.configure('Card.TFrame', background=IFM['bg_alt'])
    for prefix, background in (('', IFM['bg']), ('Card.', IFM['bg_alt'])):
        style.configure(f'{prefix}TLabel', background=background, foreground=IFM['fg'])
        style.configure(f'{prefix}Dim.TLabel', background=background, foreground=IFM['fg_dim'])
        style.configure(f'{prefix}Warn.TLabel', background=background, foreground=IFM['warn'])
        style.configure(f'{prefix}Hint.TLabel', background=background, foreground=IFM['fg_dim'], font=(family, 9))
        for name in ('TCheckbutton', 'TRadiobutton'):
            style.configure(prefix + name, background=background, foreground=IFM['fg'],
                            indicatorbackground=IFM['bg_input'], indicatorforeground=IFM['accent'],
                            upperbordercolor=IFM['field_line'], lowerbordercolor=IFM['field_line'])
            style.map(prefix + name, background=[('active', background)],
                      foreground=[('disabled', IFM['fg_dim']), ('active', IFM['accent_lt'])],
                      indicatorbackground=[('disabled', IFM['bg_alt']), ('selected', IFM['accent'])])
    for name in ('TEntry', 'TCombobox'):
        style.configure(name, fieldbackground=IFM['bg_input'], background=IFM['bg_input'],
                        foreground=IFM['fg'], insertcolor=IFM['accent'], bordercolor=IFM['field_line'],
                        lightcolor=IFM['bg_input'], darkcolor=IFM['bg_input'],
                        arrowcolor=IFM['fg'], selectbackground=IFM['bg_select'], selectforeground=IFM['fg'])
        style.map(name,
                  fieldbackground=[('disabled', IFM['bg_alt']), ('readonly', IFM['bg_input'])],
                  foreground=[('disabled', IFM['fg_dim']), ('readonly', IFM['fg'])],
                  background=[('active', IFM['bg_hover']), ('readonly', IFM['bg_input'])],
                  arrowcolor=[('disabled', IFM['field_line']), ('active', IFM['accent'])],
                  bordercolor=[('focus', IFM['accent'])])
    style.configure('TNotebook', background=IFM['bg'], bordercolor=IFM['border'])
    style.configure('TNotebook.Tab', background=IFM['bg'], foreground=IFM['fg_dim'], padding=(14, 6),
                    bordercolor=IFM['border'], lightcolor=IFM['bg'])
    style.map('TNotebook.Tab', background=[('selected', IFM['bg_alt']), ('active', IFM['bg_hover'])],
              foreground=[('selected', IFM['fg']), ('active', IFM['fg'])],
              lightcolor=[('selected', IFM['accent'])], bordercolor=[('selected', IFM['accent'])],
              padding=[('selected', (14, 8))])
    style.configure('Treeview', background=IFM['bg_input'], fieldbackground=IFM['bg_input'],
                    foreground=IFM['fg'], bordercolor=IFM['border'], rowheight=25)
    style.map('Treeview', background=[('selected', IFM['bg_select'])],
              foreground=[('selected', IFM['fg'])])
    style.configure('Treeview.Heading', background=IFM['bg_hover'], foreground=IFM['fg'], relief='flat')
    style.map('Treeview.Heading', background=[('active', IFM['bg_select'])])
    for name in ('Vertical.TScrollbar', 'Horizontal.TScrollbar'):
        style.configure(name, background=IFM['bg_hover'], troughcolor=IFM['bg_input'],
                        arrowcolor=IFM['fg_dim'], bordercolor=IFM['border'],
                        lightcolor=IFM['bg_hover'], darkcolor=IFM['bg_hover'])
        style.map(name, background=[('disabled', IFM['bg_alt']), ('pressed', IFM['accent']), ('active', IFM['bg_select'])])
    root.option_add('*TCombobox*Listbox.background', IFM['bg_hover'], 80)
    root.option_add('*TCombobox*Listbox.foreground', IFM['fg'], 80)
    root.option_add('*TCombobox*Listbox.selectBackground', IFM['bg_select'], 80)
    return style


CARD_STYLES = ('TFrame', 'TLabel', 'Dim.TLabel', 'Warn.TLabel', 'Hint.TLabel', 'TCheckbutton', 'TRadiobutton')


def _apply_card_styles(widget, inside: bool = False):
    """Widgets innerhalb einer Gruppe (LabelFrame) auf die Kartenfarbe stellen. Nach jedem Aufbau aufrufen;
    neue Widgets brauchen dadurch keinen eigenen Stil."""
    for child in widget.winfo_children():
        kind = child.winfo_class()
        if inside:
            name = str(child.cget('style')) or kind if kind in ('TFrame', 'TLabel', 'TCheckbutton', 'TRadiobutton') else ''
            if name in CARD_STYLES:
                child.configure(style='Card.' + name)
        if kind == 'TLabelframe':
            _place_card_title(child)
        _apply_card_styles(child, inside or kind == 'TLabelframe')


def _place_card_title(frame):
    """Titelleiste ueber die ganze Breite der Gruppe. Text kommt immer vom LabelFrame (Sprachumschaltung);
    place() veraendert die angeforderte Groesse der Gruppe nicht."""
    bar = getattr(frame, 'card_title', None)
    if bar is None or not bar.winfo_exists():
        bar = frame.card_title = ttk.Label(frame, style='CardTitle.TLabel')
        from tkinter import font as tkfont
        font = tkfont.Font(root=frame, font=ttk.Style(frame).lookup('CardTitle.TLabel', 'font'))
        bar.place(x=0, y=0, relwidth=1, height=font.metrics('linespace') + 8, bordermode='outside')
    bar.configure(text=frame.cget('text'))


class _ParentedMessageBox:
    """Leitet Meldungen an tkinter.messagebox weiter und setzt das Hauptfenster als parent.
    Dadurch erscheinen alle Meldungen mittig ueber dem Hauptfenster."""
    root = None

    def __getattr__(self, name):
        def _call(*args, **kwargs):
            if self.root is not None:
                kwargs.setdefault('parent', self.root)
            return getattr(messagebox, name)(*args, **kwargs)
        return _call


_mb = _ParentedMessageBox()


class _ToolTip:
    """Minimaler Tooltip fuer Tk/ttk-Widgets."""

    WRAP = 420

    def __init__(self, widget, text: str):
        self.widget, self.text, self.tip = widget, text, None
        widget.bind('<Enter>', self._show, add='+')
        widget.bind('<Leave>', self._hide, add='+')
        widget.bind('<ButtonPress>', self._hide, add='+')

    def _show(self, _event=None):
        if self.tip or not self.text:
            return
        self.tip = tk.Toplevel(self.widget)
        self.tip.wm_overrideredirect(True)
        try:
            self.tip.wm_attributes('-topmost', True)   # sonst hinter modalen Dialogen (grab_set) verdeckt
        except Exception:
            pass
        tk.Label(self.tip, text=self.text, background=IFM['bg_hover'], foreground=IFM['fg'], justify='left',
                 wraplength=self.WRAP, relief='solid', borderwidth=1, padx=6, pady=3).pack()
        x = self.widget.winfo_rootx() + 12
        y = self.widget.winfo_rooty() + self.widget.winfo_height() + 4
        try:
            screen_w = int(self.widget.winfo_screenwidth())
            x = max(0, min(x, screen_w - self.WRAP - 20))
        except Exception:
            pass
        self.tip.wm_geometry(f'+{x}+{y}')

    def _hide(self, _event=None):
        if self.tip is not None:
            self.tip.destroy()
            self.tip = None


APP_NAME = 'IODD to UDT Builder'
APP_VERSION = '3.6'

IODD_NS = {'iodd': 'http://www.io-link.com/IODD/2010/10'}
SUPPORTED_IODD_NAMESPACES = (
    'http://www.io-link.com/IODD/2009/11',
    'http://www.io-link.com/IODD/2010/10',
    'http://www.io-link.com/IODD/2019/01',
)
XSI_TYPE = '{http://www.w3.org/2001/XMLSchema-instance}type'
XML_LANG = '{http://www.w3.org/XML/1998/namespace}lang'
# Haftungsausschluss (wie AL15 Flow Builder): erscheint beim ersten Start jeder Version und steht in der Info.
DISCLAIMER_DE = (
    'Haftungsausschluss:\n'
    f'Diese Software ist kein offizielles ifm-Produkt. Der {APP_NAME} wird ausschließlich zu Demonstrations- '
    'und Evaluierungszwecken bereitgestellt. Er wurde als internes Werkzeug / Prototyp entwickelt, um '
    'die Aufbereitung von IODD-Prozessdaten für die SPS-Programmierung zu vereinfachen.\n\n'
    'Diese Software wird von ifm weder freigegeben noch unterstützt oder gepflegt. Sie ist nicht nach '
    'offiziellen Produkt-, Qualitäts- oder Sicherheitsstandards getestet. Die Anwendung ist nicht digital '
    'signiert; Betriebssystem oder Virenschutz können daher beim Start eine Warnung anzeigen. Die Nutzung '
    'erfolgt vollständig auf eigenes Risiko.')
DISCLAIMER_EN = (
    'Disclaimer:\n'
    f'This software is not an official ifm product. The {APP_NAME} is provided for demonstration and '
    'evaluation purposes only. It has been developed as an internal/prototype tool to simplify preparing '
    'IODD process data for PLC programming.\n\n'
    'This software is not released, supported, or maintained by ifm. It is not tested according to official '
    'product quality or security standards. The application is not digitally signed, which means your '
    'operating system or antivirus software may display a warning when starting it. Use of this tool is '
    'entirely at your own risk.')

LANG_SUFFIX_RE = re.compile(r'-(?P<lang>[a-z]{2}(?:-[A-Z]{2})?)\.xml$', re.IGNORECASE)


class UnitMapper:
    """Mapped IODD Unit IDs zu Einheit-Text.

    Quelle: IODD-StandardUnitDefinitions1.1.xml, V1.1.9 (2025-07-03), IO-Link Community.
    Nicht vergebene Codes (1418, 1521-1550, 1565, 1571) fehlen absichtlich.
    """

    UNIT_MAP = {
        "1000": "K", "1001": "°C", "1002": "°F", "1003": "°R",
        "1004": "㎭", "1005": "°", "1006": "'", "1007": '\"',
        "1008": "gon", "1009": "r", "1010": "m", "1011": "km",
        "1012": "cm", "1013": "mm", "1014": "µm", "1015": "nm",
        "1016": "pm", "1017": "Å", "1018": "ft", "1019": "in",
        "1020": "yd", "1021": "mile", "1022": "nautical mile",
        "1023": "m²", "1024": "km²", "1025": "cm²", "1026": "dm²",
        "1027": "mm²", "1028": "a", "1029": "ha", "1030": "in²",
        "1031": "ft²", "1032": "yd²", "1033": "mile²",
        "1034": "m³", "1035": "dm³", "1036": "cm³", "1037": "mm³",
        "1038": "L", "1039": "cl", "1040": "ml", "1041": "hl",
        "1042": "in³", "1043": "ft³", "1044": "yd³", "1045": "mile³",
        "1046": "pint", "1047": "quart", "1048": "gal",
        "1049": "Imp.gal", "1050": "bushel", "1051": "bbl",
        "1052": "bbl (liq)", "1053": "ft³ std.",
        "1054": "s", "1055": "ks", "1056": "ms", "1057": "µs",
        "1058": "min", "1059": "h", "1060": "d",
        "1061": "m/s", "1062": "mm/s", "1063": "m/h", "1064": "km/h",
        "1065": "knot", "1066": "in/s", "1067": "ft/s", "1068": "yd/s",
        "1069": "in/min", "1070": "ft/min", "1071": "yd/min",
        "1072": "in/h", "1073": "ft/h", "1074": "yd/h", "1075": "mi/h",
        "1076": "m/s²", "1077": "Hz", "1078": "THz", "1079": "GHz",
        "1080": "MHz", "1081": "kHz", "1082": "1/s", "1083": "1/min",
        "1084": "r/s", "1085": "rpm", "1086": "㎭/s", "1087": "1/s²",
        "1088": "kg", "1089": "g", "1090": "mg", "1091": "Mg",
        "1092": "t", "1093": "oz", "1094": "lb",
        "1095": "tn. sh.", "1096": "tn. l.",
        "1097": "kg/m³", "1098": "Mg/m³", "1099": "kg/dm³",
        "1100": "g/cm³", "1101": "g/m³", "1102": "t/m³",
        "1103": "kg/L", "1104": "g/ml", "1105": "g/L",
        "1106": "lb/in³", "1107": "lb/ft³", "1108": "lb/gal",
        "1109": "tn. sh./yd³", "1110": "°Twad",
        "1111": "°Baum (hv)", "1112": "°Baum (lt)",
        "1113": "°API", "1114": "SGU",
        "1115": "kg/m", "1116": "mg/m", "1117": "tex",
        "1118": "kg·m²", "1119": "kg·m/s",
        "1120": "N", "1121": "MN", "1122": "kN", "1123": "mN", "1124": "µN",
        "1125": "kg·m²/s", "1126": "N·m", "1127": "MN·m",
        "1128": "kN·m", "1129": "mN·m",
        "1130": "Pa", "1131": "GPa", "1132": "MPa", "1133": "kPa",
        "1134": "mPa", "1135": "µPa", "1136": "hPa",
        "1137": "bar", "1138": "mbar", "1139": "torr",
        "1140": "atm", "1141": "psi", "1142": "psia", "1143": "psig",
        "1144": "gf/cm²", "1145": "kgf/cm²",
        "1146": "inH2O", "1147": "inH2O (4 °C)", "1148": "inH2O (68 °F)",
        "1149": "mmH2O", "1150": "mmH2O (4 °C)", "1151": "mmH2O (68 °F)",
        "1152": "ftH2O", "1153": "ftH2O (4 °C)", "1154": "ftH2O (68 °F)",
        "1155": "inHg", "1156": "inHg (0 °C)",
        "1157": "mmHg", "1158": "mmHg (0 °C)",
        "1159": "Pa·s", "1160": "m²/s", "1161": "P", "1162": "cP",
        "1163": "St", "1164": "cSt",
        "1165": "N/m", "1166": "mN/m",
        "1167": "J", "1168": "EJ", "1169": "PJ", "1170": "TJ",
        "1171": "GJ", "1172": "MJ", "1173": "kJ", "1174": "mJ",
        "1175": "W·h", "1176": "TW·h", "1177": "GW·h",
        "1178": "MW·h", "1179": "kW·h",
        "1180": "cal", "1181": "kcal", "1182": "Mcal", "1183": "Btu",
        "1184": "datherm", "1185": "ft·lbf",
        "1186": "W", "1187": "TW", "1188": "GW", "1189": "MW",
        "1190": "kW", "1191": "mW", "1192": "µW", "1193": "nW", "1194": "pW",
        "1195": "Mcal/h", "1196": "MJ/h", "1197": "Btu/h",
        "1198": "hp",
        "1199": "W/(m·K)", "1200": "W/(m²·K)", "1201": "m²·K/W",
        "1202": "J/K", "1203": "kJ/K",
        "1204": "J/(kg·K)", "1205": "kJ/(kg·K)",
        "1206": "J/kg", "1207": "MJ/kg", "1208": "kJ/kg",
        "1209": "A", "1210": "kA", "1211": "mA", "1212": "µA",
        "1213": "nA", "1214": "pA",
        "1215": "C", "1216": "MC", "1217": "kC", "1218": "µC",
        "1219": "nC", "1220": "pC", "1221": "A·h",
        "1222": "C/m³", "1223": "C/mm³", "1224": "C/cm³",
        "1225": "kC/m³", "1226": "mC/m³", "1227": "µC/m³",
        "1228": "C/m²", "1229": "C/mm²", "1230": "C/cm²",
        "1231": "kC/m²", "1232": "mC/m²", "1233": "µC/m²",
        "1234": "V/m", "1235": "MV/m", "1236": "kV/m",
        "1237": "V/cm", "1238": "mV/m", "1239": "µV/m",
        "1240": "V", "1241": "MV", "1242": "kV",
        "1243": "mV", "1244": "µV",
        "1245": "F", "1246": "mF", "1247": "µF", "1248": "nF", "1249": "pF",
        "1250": "F/m", "1251": "µF/m", "1252": "nF/m", "1253": "pF/m",
        "1254": "C·m",
        "1255": "A/m²", "1256": "MA/m²", "1257": "A/cm²", "1258": "kA/m²",
        "1259": "A/m", "1260": "kA/m", "1261": "A/cm",
        "1262": "T", "1263": "mT", "1264": "µT", "1265": "nT",
        "1266": "Wb", "1267": "mWb", "1268": "Wb/m", "1269": "kWb/m",
        "1270": "H", "1271": "mH", "1272": "µH", "1273": "nH", "1274": "pH",
        "1275": "H/m", "1276": "µH/m", "1277": "nH/m",
        "1278": "A·m²", "1279": "N·m²/A", "1280": "Wb·m",
        "1281": "Ω", "1282": "GΩ", "1283": "MΩ", "1284": "kΩ",
        "1285": "mΩ", "1286": "µΩ",
        "1287": "S", "1288": "kS", "1289": "mS", "1290": "µS",
        "1291": "Ω·m", "1292": "GΩ·m", "1293": "MΩ·m", "1294": "kΩ·m",
        "1295": "Ω·cm", "1296": "mΩ·m", "1297": "µΩ·m", "1298": "nΩ·m",
        "1299": "S/m", "1300": "MS/m", "1301": "kS/m",
        "1302": "mS/cm", "1303": "µS/mm",
        "1304": "1/H",
        "1305": "sr", "1306": "W/sr", "1307": "W/(sr·m²)", "1308": "W/m²",
        "1309": "lm", "1310": "lm·s", "1311": "lm·h",
        "1312": "lm/m²", "1313": "lm/W",
        "1314": "lx", "1315": "lx·s",
        "1316": "cd", "1317": "cd/m²",
        "1318": "g/s", "1319": "g/min", "1320": "g/h", "1321": "g/d",
        "1322": "kg/s", "1323": "kg/min", "1324": "kg/h", "1325": "kg/d",
        "1326": "t/s", "1327": "t/min", "1328": "t/h", "1329": "t/d",
        "1330": "lb/s", "1331": "lb/min", "1332": "lb/h", "1333": "lb/d",
        "1334": "tn. sh./s", "1335": "tn. sh./min",
        "1336": "tn. sh./h", "1337": "tn. sh./d",
        "1338": "tn. l./s", "1339": "tn. l./min",
        "1340": "tn. l./h", "1341": "tn. l./d",
        "1342": "%", "1343": "% sol/wt", "1344": "% sol/vol",
        "1345": "% stm qual", "1346": "°Plato",
        "1347": "m³/s", "1348": "m³/min", "1349": "m³/h", "1350": "m³/d",
        "1351": "L/s", "1352": "L/min", "1353": "L/h", "1354": "L/d",
        "1355": "Ml/d",
        "1356": "ft³/s", "1357": "ft³/min", "1358": "ft³/h", "1359": "ft³/d",
        "1360": "ft³/min std.", "1361": "ft³/h std.",
        "1362": "gal/s", "1363": "gal/min", "1364": "gal/h", "1365": "gal/d",
        "1366": "Mgal/d",
        "1367": "Imp.gal/s", "1368": "Imp.gal/min",
        "1369": "Imp.gal/h", "1370": "Imp.gal/d",
        "1371": "bbl/s", "1372": "bbl/min", "1373": "bbl/h", "1374": "bbl/d",
        "1375": "kW/m²", "1376": "mW/m²", "1377": "µW/m²", "1378": "pW/m²",
        "1379": "Pa·s/m³", "1380": "N·s/m", "1381": "Pa·s/m",
        "1382": "B", "1383": "dB",
        "1384": "mol", "1385": "kmol", "1386": "mmol", "1387": "µmol",
        "1388": "kg/mol", "1389": "g/mol",
        "1390": "m³/mol", "1391": "dm³/mol", "1392": "cm³/mol", "1393": "L/mol",
        "1394": "J/mol", "1395": "kJ/mol", "1396": "J/(mol·K)",
        "1397": "mol/m³", "1398": "mol/dm³", "1399": "mol/L",
        "1400": "mol/kg", "1401": "mmol/kg",
        "1402": "Bq", "1403": "MBq", "1404": "kBq",
        "1405": "Bq/kg", "1406": "kBq/kg", "1407": "MBq/kg",
        "1408": "Gy", "1409": "mGy", "1410": "rad",
        "1411": "Sv", "1412": "mSv", "1413": "rem",
        "1414": "C/kg", "1415": "mC/kg", "1416": "R",
        "1417": "1/J·m³", "1419": "m³/C", "1420": "V/K", "1421": "mV/K", "1422": "pH", "1423": "ppm",
        "1424": "ppb", "1425": "ppth", "1426": "°Brix", "1427": "°Ball", "1428": "proof/vol",
        "1429": "proof/mass", "1430": "lb/Imp.gal", "1431": "kcal/s", "1432": "kcal/min", "1433": "kcal/h",
        "1434": "kcal/d", "1435": "Mcal/s", "1436": "Mcal/min", "1437": "Mcal/d", "1438": "kJ/s",
        "1439": "kJ/min", "1440": "kJ/h", "1441": "kJ/d", "1442": "MJ/s", "1443": "MJ/min", "1444": "MJ/d",
        "1445": "Btu/s", "1446": "Btu/min", "1447": "Btu/d", "1448": "µgal/s", "1449": "mgal/s",
        "1450": "kgal/s", "1451": "Mgal/s", "1452": "µgal/min", "1453": "mgal/min", "1454": "kgal/min",
        "1455": "Mgal/min", "1456": "µgal/h", "1457": "mgal/h", "1458": "kgal/h", "1459": "Mgal/h",
        "1460": "µgal/d", "1461": "mgal/d", "1462": "kgal/d", "1463": "µImp.gal/s", "1464": "mImp.gal/s",
        "1465": "kImp.gal/s", "1466": "MImp.gal/s", "1467": "µImp.gal/min", "1468": "mImp.gal/min",
        "1469": "kImp.gal/min", "1470": "MImp.gal/min", "1471": "µImp.gal/h", "1472": "mImp.gal/h",
        "1473": "kImp.gal/h", "1474": "MImp.gal/h", "1475": "µImp.gal/d", "1476": "mImp.gal/d",
        "1477": "kImp.gal/d", "1478": "MImp.gal/d", "1479": "µbbl/s", "1480": "mbbl/s", "1481": "kbbl/s",
        "1482": "Mbbl/s", "1483": "µbbl/min", "1484": "mbbl/min", "1485": "kbbl/min", "1486": "Mbbl/min",
        "1487": "µbbl/h", "1488": "mbbl/h", "1489": "kbbl/h", "1490": "Mbbl/h", "1491": "µbbl/d",
        "1492": "mbbl/d", "1493": "kbbl/d", "1494": "Mbbl/d", "1495": "µm³/s", "1496": "mm³/s",
        "1497": "km³/s", "1498": "Mm³/s", "1499": "µm³/min", "1500": "mm³/min", "1501": "km³/min",
        "1502": "Mm³/min", "1503": "µm³/h", "1504": "mm³/h", "1505": "km³/h", "1506": "Mm³/h",
        "1507": "µm³/d", "1508": "mm³/d", "1509": "km³/d", "1510": "Mm³/d", "1511": "cm³/s",
        "1512": "cm³/min", "1513": "cm³/h", "1514": "cm³/d", "1515": "kcal/kg", "1516": "Btu/lb",
        "1517": "kl", "1518": "kl/min", "1519": "kl/h", "1520": "kl/d", "1551": "S/cm", "1552": "µS/cm",
        "1553": "mS/m", "1554": "µS/m", "1555": "MΩ·cm", "1556": "kΩ·cm", "1557": "wt%", "1558": "mg/L",
        "1559": "µg/L", "1560": "% sat", "1561": "vpm", "1562": "%vol", "1563": "ml/min", "1564": "mg/dm³",
        "1566": "mg/m³", "1567": "ct", "1568": "lb (tr)", "1569": "oz (tr)", "1570": "fl oz (U.S.)",
        "1572": "af", "1573": "m³ normal", "1574": "L normal", "1575": "m³ std.", "1576": "L std.",
        "1577": "ml/s", "1578": "ml/h", "1579": "ml/d", "1580": "af/s", "1581": "af/min", "1582": "af/h",
        "1583": "af/d", "1584": "fl oz (U.S.)/s", "1585": "fl oz (U.S.)/min", "1586": "fl oz (U.S.)/h",
        "1587": "fl oz (U.S.)/d", "1588": "m³/s normal", "1589": "m³/min normal", "1590": "m³/h normal",
        "1591": "m³/d normal", "1592": "L/s normal", "1593": "L/min normal", "1594": "L/h normal",
        "1595": "L/d normal", "1596": "m³/s std.", "1597": "m³/min std.", "1598": "m³/h std.",
        "1599": "m³/d std.", "1600": "L/s std.", "1601": "L/min std.", "1602": "L/h std.",
        "1603": "L/d std.", "1604": "ft³/s std.", "1605": "ft³/d std.", "1606": "oz/s", "1607": "oz/min",
        "1608": "oz/h", "1609": "oz/d", "1610": "Paa", "1611": "Pag", "1612": "GPaa", "1613": "GPag",
        "1614": "MPaa", "1615": "MPag", "1616": "kPaa", "1617": "kPag", "1618": "mPaa", "1619": "mPag",
        "1620": "µPaa", "1621": "µPag", "1622": "hPaa", "1623": "hPag", "1624": "gf/cm²a",
        "1625": "gf/cm²g", "1626": "kgf/cm²a", "1627": "kgf/cm²g", "1628": "SD4 °C", "1629": "SD15 °C",
        "1630": "SD20 °C", "1631": "PS", "1632": "ppt", "1633": "hl/s", "1634": "hl/min", "1635": "hl/h",
        "1636": "hl/d", "1637": "bbl (liq)/s", "1638": "bbl (liq)/min", "1639": "bbl (liq)/h",
        "1640": "bbl (liq)/d", "1641": "bbl (fed)", "1642": "bbl (fed)/s", "1643": "bbl (fed)/min",
        "1644": "bbl (fed)/h", "1645": "bbl (fed)/d", "1646": "var", "1647": "kvar", "1648": "Mvar",
        "1649": "var·h", "1650": "kvar·h", "1651": "Mvar·h", "1652": "VA", "1653": "kVA", "1654": "MVA",
        "1655": "VA·h", "1656": "kVA·h", "1657": "MVA·h", "1658": "g", "1659": "mg", "1660": "µg",
        "1661": "B", "1662": "kB", "1663": "MB", "1664": "GB", "1665": "TB", "1666": "KiB", "1667": "MiB",
        "1668": "GiB", "1669": "TiB", "1670": "m/s³", "1671": "nS/m", "1672": "mH2O", "1673": "mH2O (4 °C)",
        "1674": "mH2O (68 °F)", "1675": "B/s", "1676": "kB/s", "1677": "MB/s", "1678": "GB/s",
        "1679": "TB/s", "1680": "KiB/s", "1681": "MiB/s", "1682": "GiB/s", "1683": "TiB/s", "1684": "bit/s",
        "1685": "kbit/s", "1686": "Mbit/s", "1687": "Gbit/s", "1688": "Tbit/s", "1689": "dBm",
        "1690": "dBµV", "1691": "°/s", "1692": "°/s²", "1693": "㎭/s²", "1694": "bit", "1695": "kbit",
        "1696": "Mbit", "1697": "Gbit", "1698": "µm/m", "1699": "mV/V", "1700": "g·cm²", "1701": "°/s³",
        "1702": "mm/s²", "1703": "%/K", "1704": "°Ctd", "1705": "m/(s·K)", "1706": "kg/L normal",
        "1707": "1/K", "1708": "1/K²", "1709": "kg/m³ normal", "1710": "r/s²", "1711": "r/s³",
        "1712": "㎭/s³", "1713": "% Abs", "1714": "% T", "1715": "AU", "1716": "FAU", "1717": "EBC",
        "1718": "FNU", "1719": "nS/cm", "1997": "",
    }

    @staticmethod
    def get_unit(unit_id: Optional[str]) -> str:
        if unit_id is None or unit_id == "":
            return "N/A"
        return UnitMapper.UNIT_MAP.get(str(unit_id), f"Unit_{unit_id}")

class DataTypeMapper:
    @staticmethod
    def map_iodd_to_s7(datatype: str, bitlength: int):
        datatype = datatype or 'Unknown'
        dt_lower = datatype.lower()
        if bitlength == 1 or 'bool' in dt_lower:
            return 'BOOL', 1, False, None
        if bitlength == 8:
            if 'unsigned' in dt_lower or dt_lower.startswith('u'):
                return 'USINT', 8, False, None
            return 'SINT', 8, False, None
        if bitlength == 16:
            if 'unsigned' in dt_lower or dt_lower.startswith('u'):
                return 'UINT', 16, False, None
            return 'INT', 16, False, None
        if bitlength == 32:
            if 'float' in dt_lower or 'real' in dt_lower:
                return 'REAL', 32, False, None
            if 'unsigned' in dt_lower or dt_lower.startswith('u'):
                return 'UDINT', 32, False, None
            return 'DINT', 32, False, None
        if bitlength == 64:
            if 'float' in dt_lower or 'real' in dt_lower or 'double' in dt_lower:
                return 'LREAL', 64, False, None
            if 'unsigned' in dt_lower or dt_lower.startswith('u'):
                return 'ULINT', 64, False, None
            return 'LINT', 64, False, None
        if bitlength > 8 and bitlength % 8 == 0:
            nbytes = bitlength // 8
            return 'BYTE', 8, True, (nbytes, 'BYTE')
        return 'BYTE', 8, False, None


@dataclass
class EnumValueInfo:
    value: str
    name: str
    description: str = ''


@dataclass
class FieldInfo:
    direction: str
    name: str
    description: str
    data_type: str
    unit: str
    subindex: int
    bit_offset_raw: int
    bit_length: int
    telegram_bits: int
    lower_value: str = 'N/A'
    upper_value: str = 'N/A'
    enum_values: List[EnumValueInfo] = field(default_factory=list)
    value_list_text: str = 'N/A'
    logical_start: int = 0
    logical_positions: List[int] = field(default_factory=list)
    mirrored_positions: List[int] = field(default_factory=list)
    raw_positions: List[int] = field(default_factory=list)
    byte_range_raw: str = ''
    gradient: str = ''
    offset: str = ''


@dataclass
class CollisionInfo:
    map_name: str
    bit_position: int
    labels: List[str]


@dataclass
class TelegramLayout:
    direction: str
    total_bits: int
    fields: List[FieldInfo] = field(default_factory=list)
    raw_map: List[str] = field(default_factory=list)
    logical_map: List[str] = field(default_factory=list)
    mirrored_map: List[str] = field(default_factory=list)
    collisions: List[CollisionInfo] = field(default_factory=list)


class BitLayoutBuilder:
    @staticmethod
    def normalize_start(total_bits: int, raw_offset: int, bit_length: int) -> int:
        return max(0, total_bits - raw_offset - bit_length)

    @staticmethod
    def mirror_bit_in_byte(bit_pos: int) -> int:
        return (bit_pos // 8) * 8 + (7 - (bit_pos % 8))

    @classmethod
    def enrich_field(cls, field: FieldInfo) -> FieldInfo:
        field.logical_start = cls.normalize_start(field.telegram_bits, field.bit_offset_raw, field.bit_length)
        field.raw_positions = list(range(field.bit_offset_raw, field.bit_offset_raw + field.bit_length))
        field.logical_positions = list(range(field.logical_start, field.logical_start + field.bit_length))
        field.mirrored_positions = [cls.mirror_bit_in_byte(p) for p in field.logical_positions]
        start_byte = field.bit_offset_raw // 8
        end_byte = (field.bit_offset_raw + field.bit_length - 1) // 8 if field.bit_length else start_byte
        field.byte_range_raw = str(start_byte) if start_byte == end_byte else f'{start_byte}-{end_byte}'
        return field

    @staticmethod
    def _field_key(field: FieldInfo) -> str:
        return (''.join(ch for ch in field.name if ch.isalnum()) or 'Field')[:18]

    @staticmethod
    def _collect_collisions(map_name: str, owners: Dict[int, List[str]]) -> List[CollisionInfo]:
        collisions = []
        for bit_position, labels in sorted(owners.items()):
            unique_labels = list(dict.fromkeys(labels))
            if len(unique_labels) > 1:
                collisions.append(CollisionInfo(map_name=map_name, bit_position=bit_position, labels=unique_labels))
        return collisions

    @classmethod
    def build_layout(cls, direction: str, total_bits: int, fields: List[FieldInfo]) -> TelegramLayout:
        enriched = [cls.enrich_field(f) for f in fields]
        layout = TelegramLayout(
            direction=direction,
            total_bits=total_bits,
            fields=enriched,
            raw_map=['.'] * total_bits,
            logical_map=['.'] * total_bits,
            mirrored_map=['.'] * total_bits,
            collisions=[],
        )
        raw_owners: Dict[int, List[str]] = {}
        logical_owners: Dict[int, List[str]] = {}
        mirrored_owners: Dict[int, List[str]] = {}

        for field in enriched:
            label_base = cls._field_key(field)
            for idx, p in enumerate(field.raw_positions):
                if 0 <= p < total_bits:
                    label = f'{label_base}:{idx}'
                    if layout.raw_map[p] == '.':
                        layout.raw_map[p] = label
                    raw_owners.setdefault(p, []).append(label)
            for idx, p in enumerate(field.logical_positions):
                if 0 <= p < total_bits:
                    label = f'{label_base}:{idx}'
                    if layout.logical_map[p] == '.':
                        layout.logical_map[p] = label
                    logical_owners.setdefault(p, []).append(label)
            for idx, p in enumerate(field.mirrored_positions):
                if 0 <= p < total_bits:
                    label = f'{label_base}:{idx}'
                    if layout.mirrored_map[p] == '.':
                        layout.mirrored_map[p] = label
                    mirrored_owners.setdefault(p, []).append(label)

        layout.collisions.extend(cls._collect_collisions('raw', raw_owners))
        layout.collisions.extend(cls._collect_collisions('logical', logical_owners))
        layout.collisions.extend(cls._collect_collisions('mirrored', mirrored_owners))
        layout.fields.sort(key=lambda f: (f.logical_start, f.subindex, f.name.lower()))
        return layout

    @staticmethod
    def format_positions(positions: List[int], limit: int = 32) -> str:
        if not positions:
            return ''
        text = ', '.join(str(p) for p in positions[:limit])
        if len(positions) > limit:
            text += ', ...'
        return text

    @staticmethod
    def format_map(bit_map: List[str]) -> str:
        lines = []
        for base in range(0, len(bit_map), 8):
            slice_ = bit_map[base:base + 8]
            labels = ' | '.join(f'{base + i:>3}:{slice_[i]}' for i in range(len(slice_)))
            lines.append(labels)
        return '\n'.join(lines)


# ------------------------------------------------------------ GSDML (V3.5)
GSDML_TYPE_BYTES = {'Integer8': 1, 'Unsigned8': 1, 'Boolean': 1, 'Integer16': 2, 'Unsigned16': 2, 'Integer32': 4,
                    'Unsigned32': 4, 'Float32': 4, 'Integer64': 8, 'Unsigned64': 8, 'Float64': 8}


def _gsdml_tag(elem) -> str:
    return elem.tag.rsplit('}', 1)[-1] if isinstance(elem.tag, str) else ''


def _gsdml_children(elem, *tags):
    return [c for c in elem if _gsdml_tag(c) in tags] if elem is not None else []


def _gsdml_items(io_data, direction: str, texts: Dict[str, str]):
    """[(Bytes, Text)] je DataItem; None, wenn ein Datentyp nicht bestimmbar ist (z. B. PROFIsafe)."""
    items = []
    for part in _gsdml_children(io_data, direction):
        for item in _gsdml_children(part, 'DataItem'):
            size = GSDML_TYPE_BYTES.get(item.get('DataType', ''))
            if size is None and (item.get('Length') or '').isdigit():
                size = int(item.get('Length'))
            if size is None:
                return None
            items.append((size, texts.get(item.get('TextId', ''), item.get('TextId', ''))))
    return items


def _gsdml_family(file_name: str, masters: list) -> str:
    """Serie aus dem genormten Dateinamen GSDML-V2.43-ifm-AL16xx-20260714.xml -> AL16xx."""
    match = re.match(r'(?i)GSDML-V[\d.]+-(.+?)-(.+)-\d{8}(?:-\d+)?$', Path(file_name).stem)
    return match.group(2) if match else (masters[0] if masters else Path(file_name).stem)


def parse_gsdml(data: bytes, file_name: str) -> dict:
    """Liest Master (DeviceAccessPoints) und ihre IO-Link-Submodule mit PQI.
    Rueckgabe: {'family', 'file', 'masters': {Name: [Submodul, ...]}}; Submodul = {'name', 'input', 'output', 'pqi_byte'}.
    input = Nutzdatenbytes vor dem PQI-Byte. Submodule, bei denen das PQI-Byte vor den Daten liegt, werden ausgelassen."""
    root = ET.fromstring(data)
    texts, by_id = {}, {}
    for elem in root.iter():
        tag = _gsdml_tag(elem)
        if tag == 'PrimaryLanguage':
            texts = {t.get('TextId', ''): t.get('Value', '') for t in elem}
        elif tag in ('ModuleItem', 'SubmoduleItem') and elem.get('ID'):
            by_id[(tag, elem.get('ID'))] = elem

    def _name(elem) -> str:
        for info in _gsdml_children(elem, 'ModuleInfo'):
            for name in _gsdml_children(info, 'Name'):
                return ' '.join(texts.get(name.get('TextId', ''), '').split())
        return ''

    def _submodule(elem, fallback_name=''):
        name = _name(elem)
        if 'PQI' not in name.upper() and fallback_name:
            name = fallback_name
        io_data = next(iter(_gsdml_children(elem, 'IOData')), None)
        inputs, outputs = _gsdml_items(io_data, 'Input', texts), _gsdml_items(io_data, 'Output', texts)
        if not inputs or outputs is None:
            return None
        pqi = [i for i, (size, text) in enumerate(inputs)
               if size == 1 and ('PQI' in text.upper() or 'PORT QUALIFIER' in text.upper())]
        if not pqi and 'PQI' in name.upper() and inputs[-1][0] == 1:
            pqi = [len(inputs) - 1]      # aeltere ifm-GSDML: Item heisst 'Port Status', Submodul '... + PQI'
        if not pqi or pqi[-1] == 0:
            return None                  # kein PQI bzw. keine Prozessdaten davor
        pqi_byte = sum(size for size, _text in inputs[:pqi[-1]])
        return {'name': name or elem.get('ID', ''), 'input': pqi_byte, 'output': sum(size for size, _t in outputs),
                'pqi_byte': pqi_byte}

    masters = {}
    for dap in root.iter():
        if _gsdml_tag(dap) != 'DeviceAccessPointItem':
            continue
        found = {}
        for use in _gsdml_children(dap, 'UseableModules'):
            for ref in _gsdml_children(use, 'ModuleItemRef'):
                module = by_id.get(('ModuleItem', ref.get('ModuleItemTarget', '')))
                if module is None:
                    continue
                candidates = [(by_id.get(('SubmoduleItem', r.get('SubmoduleItemTarget', ''))), '')
                              for u in _gsdml_children(module, 'UseableSubmodules') for r in _gsdml_children(u, 'SubmoduleItemRef')]
                candidates += [(v, _name(module)) for lst in _gsdml_children(module, 'VirtualSubmoduleList')
                               for v in _gsdml_children(lst, 'VirtualSubmoduleItem')]
                for elem, fallback in candidates:
                    submodule = _submodule(elem, fallback) if elem is not None else None
                    if submodule:
                        found.setdefault((submodule['name'], submodule['input'], submodule['output']), submodule)
        if found:
            name = _name(dap) or dap.get('DNS_CompatibleName') or dap.get('ID', '')
            masters[name] = sorted(found.values(), key=lambda x: (x['input'], x['output'], x['name']))
    if not masters:
        raise ValueError(f'{Path(file_name).name}: keine IO-Link Submodule mit PQI gefunden / no IO-Link submodules with PQI found')
    return {'family': _gsdml_family(file_name, sorted(masters)), 'file': Path(file_name).name, 'masters': masters}


def load_gsdml_file(path) -> List[dict]:
    """GSDML-XML oder ZIP mit GSDML-XML(s). ZIP-Inhalte werden nur im Speicher gelesen, nicht entpackt."""
    path = Path(path)
    if path.suffix.lower() != '.zip':
        return [parse_gsdml(path.read_bytes(), path.name)]
    result, errors = [], []
    with zipfile.ZipFile(path) as archive:
        names = sorted(n for n in archive.namelist() if Path(n).name.lower().startswith('gsdml') and n.lower().endswith('.xml'))
        for name in names:
            try:
                result.append(parse_gsdml(archive.read(name), Path(name).name))
            except (ValueError, ET.ParseError) as exc:
                errors.append(str(exc))
    if not result:
        raise ValueError('; '.join(errors) or f'{path.name}: keine GSDML-XML enthalten / contains no GSDML XML')
    return result


class BitLayoutApp:
    # Standardbausteine fuer neue Konfigurationen (eingefroren). 'scaling' ist optional waehlbar.
    # V3.2: Standardkonfiguration – einzige Quelle aller Defaults (vom Nutzer vorgegeben, eingefroren)
    DEFAULT_CONFIG = {
        'parts': ['unit', 'description', 'range', 'values', 'data_type', 'scaling'],
        'separators': [' ', ' | ', ' | ', ' | ', ' | '],
        'unit_with_brackets': True,
        'external_accessible': False,
        'external_visible': False,
        'external_writable': False,
        'ui_language': 'de',
        'naming_style': 'PascalCase',
        'use_type_prefix': False,
        'with_pqi': False,
        'pqi_export_mode': 'both',
        'pqi_format': 'bits',
        'pqi_input_mode': 'auto',      # V3.5: auto | device | fixed (Eingangslaenge des Submoduls)
        'pqi_input_length': 8,
        'gsdml_files': [],
        'multibit_byte_mode': 'bits',
        'filename_prefix': 'type_',
        'filename_separator': '_',
        'filename_separator_lang': '_',
        'filename_vendor': True,
        'filename_sensor': True,
        'filename_language': True,
    }
    DEFAULT_COMMENT_PARTS = tuple(DEFAULT_CONFIG['parts'])
    DEFAULT_PREFIX = DEFAULT_CONFIG['filename_prefix']
    # V3.5: Eingangslaengen der ifm-Submodule mit PQI (GSDML AL16xx und AL1x0x), Grundlage fuer 'auto'
    SUBMODULE_INPUT_LENGTHS = (1, 2, 4, 6, 8, 10, 12, 14, 16, 18, 24, 32)
    PQI_INPUT_LENGTH_MAX = 255

    def __init__(self, root: tk.Tk):
        self.root = root
        _mb.root = root
        self.ifm_style = apply_ifm_theme(self.root)
        self.root.title(APP_NAME)
        self.root.geometry('1600x1000')
        self.downloads_path = str(Path.home() / 'Downloads')

        self.iodd_file_path = tk.StringVar()
        self.translation_file_path = tk.StringVar()
        self.status_var = tk.StringVar(value='Bereit - IODD auswählen')

        self.translation_map: Dict[str, str] = {}
        self.device_info: Dict[str, str] = {}
        self.pdin_ref_by_subindex: Dict[int, ET.Element] = {}
        self.pdout_ref_by_subindex: Dict[int, ET.Element] = {}
        self.variable_map: Dict[str, ET.Element] = {}
        self.layout_in: Optional[TelegramLayout] = None
        self.layout_out: Optional[TelegramLayout] = None

        self.finder_status_var = tk.StringVar(value='IODDfinder bereit')
        self.language_var = tk.StringVar()
        self.current_language_code = ''
        self.iodd_ns = dict(IODD_NS)
        self.available_language_files: Dict[str, str] = {}
        self.detected_download_file: str = ''
        self.browser_main_iodd_path: str = ''
        self.browser_extract_dir: str = ''
        self.cache_dir = Path(self.downloads_path) / 'IODDfinderCache'
        self.cache_dir.mkdir(parents=True, exist_ok=True)

        self.comment_config_path = _app_base_dir() / 'bitlayout_comment_config.json'
        self.naming_style_options = ('PascalCase', 'camelCase', 'snake_case', 'Snake_Case')
        self.naming_style_var = tk.StringVar(value='PascalCase')
        self.use_type_prefix_var = tk.BooleanVar(value=False)
        self.unit_brackets_var = tk.BooleanVar(value=True)
        self.with_pqi_var = tk.BooleanVar(value=False)
        self.pqi_export_mode_var = tk.StringVar(value=self.DEFAULT_CONFIG['pqi_export_mode'])
        self.pqi_format_var = tk.StringVar(value='bits')
        self.pqi_input_mode_var = tk.StringVar(value=self.DEFAULT_CONFIG['pqi_input_mode'])
        self.pqi_input_length_var = tk.StringVar(value=str(self.DEFAULT_CONFIG['pqi_input_length']))
        self.pqi_submodule_choice: Dict[str, dict] = {}   # V3.5: je Geraet (Name der Haupt-XML), nur fuer die Sitzung
        self.gsdml_catalog: Dict[str, dict] = {}          # Serie -> parse_gsdml(...)
        self.gsdml_loaded_paths: set = set()
        self.multibit_byte_mode_var = tk.StringVar(value='bits')
        self.filename_prefix_var = tk.StringVar(value=self.DEFAULT_PREFIX)
        self.filename_separator_var = tk.StringVar(value='_')
        self.filename_separator_lang_var = tk.StringVar(value='_')
        self.filename_vendor_var = tk.BooleanVar(value=True)
        self.filename_sensor_var = tk.BooleanVar(value=True)
        self.filename_language_var = tk.BooleanVar(value=True)
        self.external_accessible_var = tk.BooleanVar(value=False)
        self.external_visible_var = tk.BooleanVar(value=False)
        self.external_writable_var = tk.BooleanVar(value=False)
        self.current_ui_language = 'de'
        self.ui_language_loaded_from_config = False
        self.ui_texts = {
            'de': {
                'window_title': APP_NAME,
                'status_ready': 'Bereit - IODD auswählen',
                'finder_ready': 'IODDfinder bereit',
                'browser_frame': 'IODDfinder Browser',
                'finder_search': 'Suche:',
                'finder_language': 'Sprache:',
                'finder_open': 'IODDfinder öffnen',
                'finder_wait': 'Auf neuen Download warten',
                'finder_wait_cancel': 'Warten abbrechen',
                'finder_wait_active': 'Warte auf neuen Download ... ({seconds} s)',
                'finder_wait_cancelled': 'Warten abgebrochen',
                'finder_wait_timeout': 'Kein neuer Download erkannt',
                'finder_load_language': 'Gewählte Sprache laden',
                'file_frame': 'IODD lokal laden',
                'file_hint': 'XML: Haupt-XML (Englisch) und eine Übersetzung *-de.xml usw. gemeinsam markieren (Strg + Klick) – die Übersetzung wird verwendet.  ZIP: ein oder mehrere IODD-Pakete wählen – danach öffnet sich die Paket- und Sprachauswahl (Bulk-Export).',
                'export_excel': 'Excel exportieren',
                'export_s7': 'STEP 7 Symbole',
                'export_settings': 'UDT-Export-Einstellungen',
                'browse_files': 'XML / ZIP auswählen',
                'iodd_label': 'IODD:',
                'translation_label': 'Translation:',
                'export_csv': 'CSV exportieren',
                'export_udt': 'UDT exportieren',
                'export_frame': 'Export',
                'info_frame': 'Geräteinfo',
                'tab_in': 'ProcessData IN',
                'tab_out': 'ProcessData OUT',
                'tab_maps': 'Bitmaps',
                'tab_collisions': 'Kollisionen',
                'map_in_raw': 'IN raw',
                'map_in_logical': 'IN logical',
                'map_in_mirrored': 'IN mirrored',
                'map_out_raw': 'OUT raw',
                'map_out_logical': 'OUT logical',
                'map_out_mirrored': 'OUT mirrored',
                'col_name': 'Name',
                'col_dtype': 'DataType',
                'col_unit': 'Unit',
                'col_lower': 'LowerValue',
                'col_upper': 'UpperValue',
                'col_value_list': 'ValueList',
                'col_description': 'Description',
                'col_raw_positions': 'Raw Bits',
                'col_logical_positions': 'Logical Bits',
                'col_mirrored_positions': 'Mirrored Bits',
                'col_direction': 'Richtung',
                'col_map_name': 'Map',
                'col_bit_position': 'Bitposition',
                'col_labels': 'Labels',
                'comment_frame': 'UDT-Kommentar',
                'comment_available_part': 'Verfügbare Elemente',
                'comment_add': 'Hinzufügen',
                'comment_up': 'Nach oben',
                'comment_down': 'Nach unten',
                'comment_remove': 'Entfernen',
                'comment_unit_brackets': 'Unit in Klammern ausgeben',
                'comment_preview': 'Kommentar (Beispiel):',
                'comment_no_preview': '(kein Kommentar)',
                'comment_separator_hint': 'Trennzeichen zwischen den aktiven Elementen (max. 3 Zeichen):',
                'comment_no_active': 'Keine aktiven Bausteine ausgewählt.',
                'comment_separator_label': 'Trennzeichen ->',
                'udt_attr_frame': 'TIA Attribute',
                'naming_style_label': 'Feldnamenstil:',
                'use_type_prefix': 'Präfix nach Datentyp (x, i, ui, r, ...)',
                'udt_external_accessible': 'ExternalAccessible',
                'udt_external_visible': 'ExternalVisible',
                'udt_external_writable': 'ExternalWritable',
                'msg_title_notice': 'Hinweis',
                'msg_title_error': 'Fehler',
                'msg_title_export': 'Export',
                'msg_finder_no_download': 'Innerhalb des Zeitlimits wurde kein neuer ZIP/XML-Download im Download-Ordner erkannt.',
                'msg_finder_download_failed': 'Download konnte nicht verarbeitet werden:\n{error}',
                'msg_finder_select_download_first': 'Bitte zuerst den Browser-Download durchführen und erkennen lassen.',
                'msg_no_valid_iodd': 'Keine gültige IODD-Datei gefunden.',
                'msg_select_iodd_first': 'Bitte zuerst eine IODD wählen.',
                'msg_iodd_read_failed': 'IODD konnte nicht gelesen werden:\n{error}',
                'msg_load_iodd_first': 'Bitte zuerst eine IODD laden.',
                'msg_csv_export_done': 'CSV-Dateien wurden erzeugt:\n{files}',
                'msg_csv_export_failed': 'CSV-Export fehlgeschlagen:\n{error}',
                'msg_udt_export_done': 'UDT-Dateien wurden erzeugt:\n{files}',
                'msg_udt_export_failed': 'UDT-Export fehlgeschlagen:\n{error}',
                'msg_startup_notice': 'Dieses Programm wurde mit Sorgfalt erstellt. Dennoch müssen alle erzeugten und exportierten Daten, Dateien und Inhalte vor der weiteren Verwendung eigenständig auf Richtigkeit, Vollständigkeit und Eignung für den jeweiligen Einsatzzweck geprüft werden.\n\nDie Nutzung des Programms erfolgt auf eigene Verantwortung.\n\nFür Schäden, Folgeschäden oder Fehlinterpretationen aus der Verwendung der erzeugten Ergebnisse ist eine Haftung nur im Rahmen der gesetzlich zulässigen Bestimmungen vorgesehen.',
                'msg_startup_notice_bilingual': DISCLAIMER_DE + '\n\nHinweis:\nDieses Programm wurde mit Sorgfalt erstellt. Dennoch müssen alle erzeugten und exportierten Daten, Dateien und Inhalte vor der weiteren Verwendung eigenständig auf Richtigkeit, Vollständigkeit und Eignung für den jeweiligen Einsatzzweck geprüft werden.\n\nDie Nutzung des Programms erfolgt auf eigene Verantwortung.\n\nFür Schäden, Folgeschäden oder Fehlinterpretationen aus der Verwendung der erzeugten Ergebnisse ist eine Haftung nur im Rahmen der gesetzlich zulässigen Bestimmungen vorgesehen.\n\nNotice:\nThis program has been created with due care. However, all generated and exported data, files, and contents must be independently checked for correctness, completeness, and suitability for the intended use before further use.\n\nUse of the program is at your own responsibility.\n\nLiability for damages, consequential damages, or misinterpretation arising from the use of generated results shall apply only to the extent permitted by applicable law.\n\n' + DISCLAIMER_EN,
                'msg_startup_ack': 'Gelesen und verstanden / Read and understood',
                'msg_startup_title_bilingual': 'Haftungsausschluss / Disclaimer',
                'msg_startup_quit': 'Beenden / Quit',
                'tool_info_button': 'Info',
                'tool_info_title': 'Info / About',
            },
            'en': {
                'window_title': APP_NAME,
                'status_ready': 'Ready - select IODD',
                'finder_ready': 'IODDfinder ready',
                'browser_frame': 'IODDfinder Browser',
                'finder_search': 'Search:',
                'finder_language': 'Language:',
                'finder_open': 'Open IODDfinder',
                'finder_wait': 'Wait for new download',
                'finder_wait_cancel': 'Stop waiting',
                'finder_wait_active': 'Waiting for new download ... ({seconds} s)',
                'finder_wait_cancelled': 'Waiting cancelled',
                'finder_wait_timeout': 'No new download detected',
                'finder_load_language': 'Load selected language',
                'file_frame': 'Load local IODD',
                'file_hint': 'XML: select the main XML (English) and one translation *-de.xml etc. together (Ctrl + click) – the translation is used.  ZIP: select one or more IODD packages – a package and language selection opens afterwards (bulk export).',
                'export_excel': 'Export Excel',
                'export_s7': 'STEP 7 symbols',
                'export_settings': 'UDT export settings',
                'browse_files': 'Select XML / ZIP',
                'iodd_label': 'IODD:',
                'translation_label': 'Translation:',
                'export_csv': 'Export CSV',
                'export_udt': 'Export UDT',
                'export_frame': 'Export',
                'info_frame': 'Device info',
                'tab_in': 'ProcessData IN',
                'tab_out': 'ProcessData OUT',
                'tab_maps': 'Bitmaps',
                'tab_collisions': 'Collisions',
                'map_in_raw': 'IN raw',
                'map_in_logical': 'IN logical',
                'map_in_mirrored': 'IN mirrored',
                'map_out_raw': 'OUT raw',
                'map_out_logical': 'OUT logical',
                'map_out_mirrored': 'OUT mirrored',
                'col_name': 'Name',
                'col_dtype': 'DataType',
                'col_unit': 'Unit',
                'col_lower': 'LowerValue',
                'col_upper': 'UpperValue',
                'col_value_list': 'ValueList',
                'col_description': 'Description',
                'col_raw_positions': 'Raw Bits',
                'col_logical_positions': 'Logical Bits',
                'col_mirrored_positions': 'Mirrored Bits',
                'col_direction': 'Direction',
                'col_map_name': 'Map',
                'col_bit_position': 'Bit position',
                'col_labels': 'Labels',
                'comment_frame': 'UDT comment',
                'comment_available_part': 'Available elements',
                'comment_add': 'Add',
                'comment_up': 'Move up',
                'comment_down': 'Move down',
                'comment_remove': 'Remove',
                'comment_unit_brackets': 'Show unit in brackets',
                'comment_preview': 'Comment (example):',
                'comment_no_preview': '(no comment)',
                'comment_separator_hint': 'Separators between active elements (max. 3 characters):',
                'comment_no_active': 'No active parts selected.',
                'comment_separator_label': 'Separator ->',
                'udt_attr_frame': 'TIA attributes',
                'naming_style_label': 'Field naming style:',
                'use_type_prefix': 'Prefix by data type (x, i, ui, r, ...)',
                'udt_external_accessible': 'ExternalAccessible',
                'udt_external_visible': 'ExternalVisible',
                'udt_external_writable': 'ExternalWritable',
                'msg_title_notice': 'Notice',
                'msg_title_error': 'Error',
                'msg_title_export': 'Export',
                'msg_finder_no_download': 'No new ZIP/XML download was detected in the download folder within the timeout.',
                'msg_finder_download_failed': 'Download could not be processed:\n{error}',
                'msg_finder_select_download_first': 'Please run and detect the browser download first.',
                'msg_no_valid_iodd': 'No valid IODD file found.',
                'msg_select_iodd_first': 'Please select an IODD first.',
                'msg_iodd_read_failed': 'IODD could not be read:\n{error}',
                'msg_load_iodd_first': 'Please load an IODD first.',
                'msg_csv_export_done': 'CSV files were created:\n{files}',
                'msg_csv_export_failed': 'CSV export failed:\n{error}',
                'msg_udt_export_done': 'UDT files were created:\n{files}',
                'msg_udt_export_failed': 'UDT export failed:\n{error}',
                'msg_startup_notice': 'This program has been created with due care. However, all generated and exported data, files, and contents must be independently checked for correctness, completeness, and suitability for the intended use before further use.\n\nUse of the program is at your own responsibility.\n\nLiability for damages, consequential damages, or misinterpretation arising from the use of generated results shall apply only to the extent permitted by applicable law.\n\n' + DISCLAIMER_EN,
                'msg_startup_notice_bilingual': DISCLAIMER_DE + '\n\nHinweis:\nDieses Programm wurde mit Sorgfalt erstellt. Dennoch müssen alle erzeugten und exportierten Daten, Dateien und Inhalte vor der weiteren Verwendung eigenständig auf Richtigkeit, Vollständigkeit und Eignung für den jeweiligen Einsatzzweck geprüft werden.\n\nDie Nutzung des Programms erfolgt auf eigene Verantwortung.\n\nFür Schäden, Folgeschäden oder Fehlinterpretationen aus der Verwendung der erzeugten Ergebnisse ist eine Haftung nur im Rahmen der gesetzlich zulässigen Bestimmungen vorgesehen.\n\nNotice:\nThis program has been created with due care. However, all generated and exported data, files, and contents must be independently checked for correctness, completeness, and suitability for the intended use before further use.\n\nUse of the program is at your own responsibility.\n\nLiability for damages, consequential damages, or misinterpretation arising from the use of generated results shall apply only to the extent permitted by applicable law.\n\n' + DISCLAIMER_EN,
                'msg_startup_ack': 'Gelesen und verstanden / Read and understood',
                'msg_startup_title_bilingual': 'Haftungsausschluss / Disclaimer',
                'msg_startup_quit': 'Beenden / Quit',
                'tool_info_button': 'About',
                'tool_info_title': 'Info / About',
            },
        }
        self.comment_part_label_texts = {
            'de': {
                'unit': 'Einheit [unit]',
                'original_name': 'Originalname',
                'original_name_bit': 'Originalname + Bit',
                'description': 'Beschreibung',
                'range': 'Range',
                'values': 'ValueList',
                'data_type': 'Datentyp',
                'export_name': 'Exportname',
                'scaling': 'Skalierung (Gradient/Offset)',
            },
            'en': {
                'unit': 'Unit [unit]',
                'original_name': 'Original name',
                'original_name_bit': 'Original name + bit',
                'description': 'Description',
                'range': 'Range',
                'values': 'Value list',
                'data_type': 'Data type',
                'export_name': 'Export name',
                'scaling': 'Scaling (gradient/offset)',
            },
        }
        self.comment_part_labels = dict(self.comment_part_label_texts[self.current_ui_language])
        self.default_comment_parts = list(self.DEFAULT_COMMENT_PARTS)
        self.default_comment_separators = list(self.DEFAULT_CONFIG['separators'])
        self.default_separator = ' | '
        self.comment_config = self._load_comment_config()
        self.available_part_var = tk.StringVar()
        self.comment_preview_var = tk.StringVar(value='')
        self.comment_listbox = None
        self.comment_listboxes = []
        self.separator_editor_frame = None
        self.separator_vars = []
        self.startup_notice_shown = False
        self._download_wait = None  # V2.8: Zustand der Download-Ueberwachung (None = inaktiv)
        self.setup_ui()
        _apply_card_styles(self.root)
        self.root.protocol('WM_DELETE_WINDOW', self.on_close)
        self._refresh_comment_builder_ui()
        if self.ui_language_loaded_from_config:
            self.apply_ui_language()
        if not self._disclaimer_accepted():
            self.root.after(250, self.show_startup_notice)

    # Disclaimer wie AL15 Flow Builder: einmal je Version bestaetigen; Bestaetigung neben der Konfigurationsdatei.
    def _disclaimer_path(self) -> Path:
        return _app_base_dir() / 'disclaimer_ok.txt'

    def _disclaimer_accepted(self) -> bool:
        try:
            return self._disclaimer_path().read_text(encoding='utf-8').strip() == APP_VERSION
        except Exception:
            return False

    def _disclaimer_accept(self):
        try:
            self._disclaimer_path().write_text(APP_VERSION, encoding='utf-8')
        except Exception:
            pass

    def _build_tool_info_text(self) -> str:
        return (
            f'{APP_NAME} V{APP_VERSION}\n'
            'Basis / Base: 2026-04-14; Revision V3.6: 2026-12-23\n\n'
            'Deutsch:\n'
            f'{APP_NAME} unterstützt beim Einlesen und Analysieren von IODD-Dateien sowie beim Aufbereiten von Prozessdaten für SPS-nahe Weiterverarbeitung. '
            'Das Tool zeigt ProcessData IN/OUT, Bitbelegungen, Kollisionen und Geräteinformationen an und kann daraus CSV- und UDT-Dateien erzeugen.\n\n'
            'Hinweise:\n'
            '- Feldnamen können über den Feldnamenstil formatiert werden.\n'
            '- Typ-Präfixe wie x, i, ui oder r lassen sich optional per Checkbox ergänzen.\n'
            '- Kommentarbausteine und Trennzeichen für UDT-Kommentare sind konfigurierbar.\n'
            '- Exportierte Inhalte müssen vor produktiver Verwendung immer fachlich geprüft werden.\n\n'
            'English:\n'
            f'{APP_NAME} helps with loading and analyzing IODD files and preparing process data for PLC-oriented further use. '
            'The tool displays ProcessData IN/OUT, bit layouts, collisions, and device information and can generate CSV and UDT files from this data.\n\n'
            'Notes:\n'
            '- Field names can be formatted via the selected naming style.\n'
            '- Type prefixes such as x, i, ui, or r can optionally be added with a checkbox.\n'
            '- Comment parts and separators for UDT comments are configurable.\n'
            '- Exported content must always be technically validated before productive use.\n\n'
            + self.tr('msg_startup_notice_bilingual')
        )

    def _center_window(self, window, width: Optional[int] = None, height: Optional[int] = None):
        """Positioniert ein Popup mittig ueber dem Hauptfenster und haelt es im sichtbaren Bildschirmbereich."""
        _apply_card_styles(window)
        try:
            window.update_idletasks()
            w = int(width or window.winfo_reqwidth())
            h = int(height or window.winfo_reqheight())
            root_x, root_y = int(self.root.winfo_rootx()), int(self.root.winfo_rooty())
            root_w, root_h = int(self.root.winfo_width()), int(self.root.winfo_height())
            screen_w, screen_h = int(window.winfo_screenwidth()), int(window.winfo_screenheight())
            x = root_x + (root_w - w) // 2
            y = root_y + (root_h - h) // 2
            x = max(0, min(x, screen_w - w))
            y = max(0, min(y, screen_h - h - 40))
            window.geometry(f'{w}x{h}+{x}+{y}' if width or height else f'+{x}+{y}')
        except Exception:
            pass

    def show_tool_info(self):
        dialog = tk.Toplevel(self.root)
        dialog.title(self.tr('tool_info_title'))
        dialog.transient(self.root)
        dialog.columnconfigure(0, weight=1)
        dialog.rowconfigure(0, weight=1)
        text_widget = tk.Text(dialog, width=96, height=26, wrap='word', relief=tk.FLAT, padx=10, pady=10)
        scrollbar = ttk.Scrollbar(dialog, orient='vertical', command=text_widget.yview)
        text_widget.configure(yscrollcommand=scrollbar.set)
        text_widget.grid(row=0, column=0, sticky='nsew', padx=(12, 0), pady=(12, 0))
        scrollbar.grid(row=0, column=1, sticky='ns', padx=(0, 12), pady=(12, 0))
        text_widget.insert('1.0', self._build_tool_info_text())
        text_widget.configure(state='disabled')
        ttk.Button(dialog, text='OK', command=dialog.destroy, style='Accent.TButton').grid(
            row=1, column=0, columnspan=2, sticky='e', padx=12, pady=12)
        self._center_window(dialog)
        dialog.grab_set()
        dialog.focus_force()

    def show_startup_notice(self):
        if self.startup_notice_shown:
            return
        self.startup_notice_shown = True

        dialog = tk.Toplevel(self.root)
        dialog.title(self.tr('msg_startup_title_bilingual'))
        dialog.transient(self.root)
        dialog.resizable(False, False)
        dialog.grab_set()

        container = ttk.Frame(dialog, padding=12)
        container.grid(row=0, column=0, sticky='nsew')
        dialog.columnconfigure(0, weight=1)
        dialog.rowconfigure(0, weight=1)
        container.columnconfigure(0, weight=1)

        text_widget = tk.Text(container, width=88, height=20, wrap='word', relief=tk.SUNKEN, borderwidth=1)
        text_widget.grid(row=0, column=0, sticky='nsew')
        text_widget.insert('1.0', self.tr('msg_startup_notice_bilingual'))
        text_widget.configure(state='disabled')

        # V3.3: zwei Buttons. "Gelesen und verstanden" bestätigt und schließt nur den Disclaimer,
        # "Beenden / Quit" (und das Fenster-X ohne Bestätigung) beendet das Tool.
        def _accept():
            self._disclaimer_accept()
            dialog.grab_release()
            dialog.destroy()

        def _quit_app():
            dialog.destroy()
            try:
                self.root.destroy()
            except Exception:
                pass

        buttons = ttk.Frame(container)
        buttons.grid(row=1, column=0, sticky='e', pady=(10, 0))
        ttk.Button(buttons, text=self.tr('msg_startup_quit'), command=_quit_app).grid(row=0, column=0, padx=(0, 6))
        accept_button = ttk.Button(buttons, text=self.tr('msg_startup_ack'), command=_accept, style='Accent.TButton')
        accept_button.grid(row=0, column=1)
        dialog.protocol('WM_DELETE_WINDOW', _quit_app)
        dialog.bind('<Escape>', lambda _e: _quit_app())
        accept_button.focus_set()
        self._center_window(dialog)
        dialog.focus_force()

    def setup_ui(self):
        main = ttk.Frame(self.root, padding=10)
        main.grid(row=0, column=0, sticky='nsew')
        self.root.rowconfigure(0, weight=1)
        self.root.columnconfigure(0, weight=1)
        main.rowconfigure(4, weight=1)
        main.rowconfigure(5, weight=0)
        main.columnconfigure(0, weight=25)
        main.columnconfigure(1, weight=75)
        main.columnconfigure(2, weight=10)

        self.version_label = ttk.Label(main, text=f'{APP_NAME}  V {APP_VERSION}')
        self.version_label.grid(row=0, column=0, sticky='nw', pady=(0, 4))

        self.browser_frame = ttk.LabelFrame(main, text='IODDfinder Browser', padding=10)
        self.browser_frame.grid(row=1, column=0, sticky='nsew', pady=(0, 10), padx=(0, 8))
        self.browser_frame.columnconfigure(0, weight=0)
        self.browser_frame.columnconfigure(1, weight=1)

        self.open_finder_button = ttk.Button(self.browser_frame, text='IODDfinder öffnen', command=self.open_ioddfinder_browser)
        self.open_finder_button.grid(row=0, column=0, columnspan=2, sticky='ew')
        self.wait_download_button = ttk.Button(self.browser_frame, text='Auf neuen Download warten', command=self.wait_for_ioddfinder_download)
        self.wait_download_button.grid(row=1, column=0, columnspan=2, sticky='ew', pady=(6, 0))
        self.finder_language_label = ttk.Label(self.browser_frame, text='Sprache:')
        self.finder_language_label.grid(row=2, column=0, sticky='w', padx=(0, 5), pady=(8, 0))
        self.language_combo = ttk.Combobox(self.browser_frame, textvariable=self.language_var, state='readonly', width=12)
        self.language_combo.grid(row=2, column=1, sticky='ew', pady=(8, 0))
        self.language_combo.bind('<<ComboboxSelected>>', lambda _event: self.load_selected_browser_language())
        self.finder_status_label = ttk.Label(self.browser_frame, textvariable=self.finder_status_var, anchor='w')
        self.finder_status_label.grid(row=3, column=0, columnspan=2, sticky='ew', pady=(8, 0))

        self.file_frame = ttk.LabelFrame(main, text='IODD lokal laden', padding=10)
        self.file_frame.grid(row=1, column=1, sticky='nsew', pady=(0, 10), padx=(0, 8))
        self.file_frame.columnconfigure(1, weight=1)

        self.browse_files_button = ttk.Button(self.file_frame, text='XML / ZIP auswählen', command=self.browse_files,
                                              style='Accent.TButton')
        self.browse_files_button.grid(row=0, column=0, columnspan=2, sticky='ew', pady=(0, 4))
        self.file_hint_label = ttk.Label(self.file_frame, text='', style='Hint.TLabel', wraplength=820, justify='left')
        self.file_hint_label.grid(row=3, column=0, columnspan=2, sticky='w', pady=(6, 0))
        self.iodd_label = ttk.Label(self.file_frame, text='IODD:')
        self.iodd_label.grid(row=1, column=0, sticky='w', padx=(0, 5))
        ttk.Entry(self.file_frame, textvariable=self.iodd_file_path, state='readonly').grid(row=1, column=1, sticky='ew', padx=(0, 5))
        self.translation_label = ttk.Label(self.file_frame, text='Translation:')
        self.translation_label.grid(row=2, column=0, sticky='w', padx=(0, 5), pady=(4, 0))
        ttk.Entry(self.file_frame, textvariable=self.translation_file_path, state='readonly').grid(row=2, column=1, sticky='ew', padx=(0, 5), pady=(4, 0))

        side_frame = ttk.Frame(main)
        side_frame.grid(row=1, column=2, sticky='ne', pady=(0, 10))
        self.ui_language_frame = ttk.LabelFrame(side_frame, text='UI language', padding=6)
        self.ui_language_frame.grid(row=0, column=0, sticky='new')
        self.ui_language_de_button = ttk.Button(self.ui_language_frame, text='Deutsch', width=10, command=lambda: self.set_ui_language('de'))
        self.ui_language_de_button.grid(row=0, column=0, sticky='ew')
        self.ui_language_en_button = ttk.Button(self.ui_language_frame, text='English', width=10, command=lambda: self.set_ui_language('en'))
        self.ui_language_en_button.grid(row=1, column=0, sticky='ew', pady=(6, 0))
        # V2.6: Info getrennt von der Sprachauswahl
        self.tool_info_button = ttk.Button(side_frame, text='Info', command=self.show_tool_info)
        self.tool_info_button.grid(row=1, column=0, sticky='ew', pady=(14, 0))

        self._setup_comment_builder(main)

        self.info_frame = ttk.LabelFrame(main, text='Geräteinfo', padding=10)
        self.info_frame.grid(row=3, column=0, columnspan=3, sticky='nsew', pady=(0, 10))
        self.info_frame.columnconfigure(0, weight=1)
        self.info_text = tk.Text(self.info_frame, height=6, wrap='none', font=('Consolas', 10))
        info_scroll = ttk.Scrollbar(self.info_frame, orient='vertical', command=self.info_text.yview)
        self.info_text.configure(yscrollcommand=info_scroll.set)
        self.info_text.grid(row=0, column=0, sticky='ew')
        info_scroll.grid(row=0, column=1, sticky='ns')

        self.notebook = ttk.Notebook(main)
        self.notebook.grid(row=4, column=0, columnspan=3, sticky='nsew')

        self.in_frame = ttk.Frame(self.notebook)
        self.out_frame = ttk.Frame(self.notebook)
        self.map_frame = ttk.Frame(self.notebook)
        self.collision_frame = ttk.Frame(self.notebook)
        self.notebook.add(self.in_frame, text='ProcessData IN')
        self.notebook.add(self.out_frame, text='ProcessData OUT')
        self.notebook.add(self.map_frame, text='Bitmaps')
        self.notebook.add(self.collision_frame, text='Kollisionen')

        self._setup_field_tab(self.in_frame, 'in')
        self._setup_field_tab(self.out_frame, 'out')
        self._setup_map_tab()
        self._setup_collision_tab()

        status = ttk.Label(main, textvariable=self.status_var, relief=tk.SUNKEN, anchor='w')
        status.grid(row=5, column=0, columnspan=3, sticky='ew', pady=(8, 0))
        self.apply_ui_language()

    def _setup_field_tab(self, frame: ttk.Frame, prefix: str):
        frame.rowconfigure(0, weight=1)
        frame.columnconfigure(0, weight=1)
        cols = ('name', 'dtype', 'unit', 'lower', 'upper', 'value_list', 'description', 'raw_positions', 'logical_positions', 'mirrored_positions')
        tree = ttk.Treeview(frame, columns=cols, show='headings')
        widths = {
            'name': 220, 'dtype': 110, 'unit': 90, 'lower': 110, 'upper': 110,
            'value_list': 360, 'description': 360, 'raw_positions': 220,
            'logical_positions': 220, 'mirrored_positions': 220,
        }
        for col in cols:
            tree.heading(col, text=col, anchor='w')
            tree.column(col, width=widths[col], anchor='w')
        y_scroll = ttk.Scrollbar(frame, orient='vertical', command=tree.yview)
        x_scroll = ttk.Scrollbar(frame, orient='horizontal', command=tree.xview)
        tree.configure(yscrollcommand=y_scroll.set, xscrollcommand=x_scroll.set)
        tree.grid(row=0, column=0, sticky='nsew')
        y_scroll.grid(row=0, column=1, sticky='ns')
        x_scroll.grid(row=1, column=0, sticky='ew')
        setattr(self, f'{prefix}_tree', tree)

    def _setup_map_tab(self):
        self.map_frame.rowconfigure(0, weight=1)
        self.map_frame.columnconfigure(0, weight=1)
        self.map_notebook = ttk.Notebook(self.map_frame)
        self.map_notebook.grid(row=0, column=0, sticky='nsew')
        self.map_texts = {}
        self.map_tab_frames = {}
        for key, label in [
            ('in_raw', 'IN raw'), ('in_logical', 'IN logical'), ('in_mirrored', 'IN mirrored'),
            ('out_raw', 'OUT raw'), ('out_logical', 'OUT logical'), ('out_mirrored', 'OUT mirrored'),
        ]:
            frame = ttk.Frame(self.map_notebook)
            frame.rowconfigure(0, weight=1)
            frame.columnconfigure(0, weight=1)
            text = tk.Text(frame, wrap='none', font=('Consolas', 10))
            y_scroll = ttk.Scrollbar(frame, orient='vertical', command=text.yview)
            x_scroll = ttk.Scrollbar(frame, orient='horizontal', command=text.xview)
            text.configure(yscrollcommand=y_scroll.set, xscrollcommand=x_scroll.set)
            text.grid(row=0, column=0, sticky='nsew')
            y_scroll.grid(row=0, column=1, sticky='ns')
            x_scroll.grid(row=1, column=0, sticky='ew')
            self.map_notebook.add(frame, text=label)
            self.map_texts[key] = text
            self.map_tab_frames[key] = frame

    def _setup_collision_tab(self):
        self.collision_frame.rowconfigure(0, weight=1)
        self.collision_frame.columnconfigure(0, weight=1)
        cols = ('direction', 'map_name', 'bit_position', 'labels')
        self.collision_tree = ttk.Treeview(self.collision_frame, columns=cols, show='headings')
        widths = {'direction': 90, 'map_name': 100, 'bit_position': 100, 'labels': 1100}
        for col in cols:
            self.collision_tree.heading(col, text=col, anchor='w')
            self.collision_tree.column(col, width=widths[col], anchor='w')
        y_scroll = ttk.Scrollbar(self.collision_frame, orient='vertical', command=self.collision_tree.yview)
        x_scroll = ttk.Scrollbar(self.collision_frame, orient='horizontal', command=self.collision_tree.xview)
        self.collision_tree.configure(yscrollcommand=y_scroll.set, xscrollcommand=x_scroll.set)
        self.collision_tree.grid(row=0, column=0, sticky='nsew')
        y_scroll.grid(row=0, column=1, sticky='ns')
        x_scroll.grid(row=1, column=0, sticky='ew')

    def tr(self, key: str) -> str:
        return self.ui_texts.get(self.current_ui_language, self.ui_texts['de']).get(key, key)

    def set_ui_language(self, language_code: str):
        if language_code not in ('de', 'en'):
            return
        old_ready = {self.ui_texts['de']['status_ready'], self.ui_texts['en']['status_ready']}
        old_finder_ready = {self.ui_texts['de']['finder_ready'], self.ui_texts['en']['finder_ready']}
        keep_status = self.status_var.get() in old_ready
        keep_finder = self.finder_status_var.get() in old_finder_ready
        self.current_ui_language = language_code
        self.comment_part_labels = dict(self.comment_part_label_texts[self.current_ui_language])
        if keep_status:
            self.status_var.set(self.tr('status_ready'))
        if keep_finder:
            self.finder_status_var.set(self.tr('finder_ready'))
        self.apply_ui_language()
        self._update_export_settings_summary()
        self._update_naming_example()

    def apply_ui_language(self):
        self.root.title(self.tr('window_title'))
        self.browser_frame.configure(text=self.tr('browser_frame'))
        self.finder_language_label.configure(text=self.tr('finder_language'))
        self.open_finder_button.configure(text=self.tr('finder_open'))
        self.wait_download_button.configure(
            text=self.tr('finder_wait_cancel') if getattr(self, '_download_wait', None) else self.tr('finder_wait'))
        self.file_frame.configure(text=self.tr('file_frame'))
        self.browse_files_button.configure(text=self.tr('browse_files'))
        self.iodd_label.configure(text=self.tr('iodd_label'))
        self.translation_label.configure(text=self.tr('translation_label'))
        self.export_csv_button.configure(text=self.tr('export_csv'))
        if hasattr(self, 'export_excel_button'):
            self.export_excel_button.configure(text=self.tr('export_excel'))
        if hasattr(self, 'export_s7_button'):
            self.export_s7_button.configure(text=self.tr('export_s7'))
        if hasattr(self, 'export_settings_button'):
            self.export_settings_button.configure(text=self.tr('export_settings'))
        if hasattr(self, 'file_hint_label'):
            self.file_hint_label.configure(text=self.tr('file_hint'))
        self.export_udt_button.configure(text=self.tr('export_udt'))
        if hasattr(self, 'naming_style_label'):
            self.naming_style_label.configure(text=self.tr('naming_style_label'))
        if hasattr(self, 'use_type_prefix_checkbutton'):
            self.use_type_prefix_checkbutton.configure(text=self.tr('use_type_prefix'))
        self.info_frame.configure(text=self.tr('info_frame'))
        self.export_frame.configure(text=self.tr('export_frame'))
        if hasattr(self, 'tool_info_button'):
            self.tool_info_button.configure(text=self.tr('tool_info_button'))
        self.notebook.tab(self.in_frame, text=self.tr('tab_in'))
        self.notebook.tab(self.out_frame, text=self.tr('tab_out'))
        self.notebook.tab(self.map_frame, text=self.tr('tab_maps'))
        self.notebook.tab(self.collision_frame, text=self.tr('tab_collisions'))

        field_heading_keys = {
            'name': 'col_name',
            'dtype': 'col_dtype',
            'unit': 'col_unit',
            'lower': 'col_lower',
            'upper': 'col_upper',
            'value_list': 'col_value_list',
            'description': 'col_description',
            'raw_positions': 'col_raw_positions',
            'logical_positions': 'col_logical_positions',
            'mirrored_positions': 'col_mirrored_positions',
        }
        for tree in (getattr(self, 'in_tree', None), getattr(self, 'out_tree', None)):
            if tree is None:
                continue
            for col, key in field_heading_keys.items():
                tree.heading(col, text=self.tr(key), anchor='w')

        if hasattr(self, 'map_tab_frames'):
            for key, frame in self.map_tab_frames.items():
                self.map_notebook.tab(frame, text=self.tr(f'map_{key}'))

        collision_heading_keys = {
            'direction': 'col_direction',
            'map_name': 'col_map_name',
            'bit_position': 'col_bit_position',
            'labels': 'col_labels',
        }
        for col, key in collision_heading_keys.items():
            self.collision_tree.heading(col, text=self.tr(key), anchor='w')

        if hasattr(self, 'comment_frame'):
            self.comment_frame.configure(text=self.tr('comment_frame'))
            self.available_part_label.configure(text=self.tr('comment_available_part'))
            self.add_comment_part_button.configure(text=self.tr('comment_add'))
            self.move_comment_up_button.configure(text=self.tr('comment_up'))
            self.move_comment_down_button.configure(text=self.tr('comment_down'))
            self.remove_comment_part_button.configure(text=self.tr('comment_remove'))
            self.unit_brackets_checkbutton.configure(text=self.tr('comment_unit_brackets'))
            self.udt_attr_frame.configure(text=self.tr('udt_attr_frame'))
            self.external_accessible_checkbutton.configure(text=self.tr('udt_external_accessible'))
            self.external_visible_checkbutton.configure(text=self.tr('udt_external_visible'))
            self.external_writable_checkbutton.configure(text=self.tr('udt_external_writable'))
            self.comment_preview_label.configure(text=self.tr('comment_preview'))
            self._refresh_comment_builder_ui()
        _apply_card_styles(self.root)      # Titelleisten in der neuen Sprache

    def _extract_language_code(self, file_path: str) -> str:
        file_name = Path(file_path).name
        match = LANG_SUFFIX_RE.search(file_name)
        return match.group('lang').lower() if match else ''

    def _set_finder_status(self, text_value: str):
        self.finder_status_var.set(text_value)
        self.root.update_idletasks()

    def open_ioddfinder_browser(self):
        self._set_finder_status('Browser opened' if self.current_ui_language == 'en' else 'Browser geöffnet')
        webbrowser.open('https://ioddfinder.io-link.com')
        if self._download_wait is None:      # nie eine zweite Ueberwachung starten
            self.root.after(250, self._start_download_wait)

    def _candidate_download_files(self) -> List[Path]:
        base = Path(self.downloads_path)
        if not base.exists():
            return []
        candidates = []
        for path in base.iterdir():
            if not path.is_file():
                continue
            if path.suffix.lower() not in ('.zip', '.xml'):
                continue
            if path.name.lower().endswith('.crdownload'):
                continue
            candidates.append(path)
        return sorted(candidates, key=lambda p: p.stat().st_mtime, reverse=True)

    def _find_new_download(self, start_ts: float, before_snapshot: set) -> Optional[Path]:
        current = self._candidate_download_files()
        new_files = [p for p in current if str(p) not in before_snapshot and p.stat().st_mtime >= start_ts]
        return new_files[0] if new_files else None

    def _find_xml_files(self, folder: Path) -> List[str]:
        return sorted(str(path) for path in folder.rglob('*.xml'))

    def _get_namespace_uri_for_file(self, file_path: str) -> str:
        try:
            root = ET.parse(file_path).getroot()
            tag = getattr(root, 'tag', '')
            if isinstance(tag, str) and tag.startswith('{') and '}' in tag:
                return tag[1:].split('}', 1)[0]
        except Exception:
            pass
        return ''

    def _detect_embedded_languages_for_file(self, file_path: str) -> List[str]:
        previous_ns = getattr(self, 'iodd_ns', dict(IODD_NS))
        try:
            root = ET.parse(file_path).getroot()
            self.iodd_ns = self._detect_iodd_namespace(root)
            return self._extract_embedded_languages_from_root(root)
        except Exception:
            return []
        finally:
            self.iodd_ns = previous_ns

    def _prompt_language_selection(self, languages: List[str], default_lang: str = '') -> str:
        if not languages:
            return ''
        if len(languages) == 1:
            return languages[0]
        selected = {'value': default_lang if default_lang in languages else languages[0]}
        dialog = tk.Toplevel(self.root)
        de = self.current_ui_language == 'de'
        dialog.title('IODD-Sprache' if de else 'IODD language')
        dialog.transient(self.root)
        dialog.grab_set()
        dialog.resizable(False, False)
        ttk.Label(dialog, text=('Mehrere IODD-Sprachen erkannt. Bitte Sprache wählen:' if de else
                               'Several IODD languages detected. Please select a language:')).grid(row=0, column=0, columnspan=2, padx=12, pady=(12, 8), sticky='w')
        choice_var = tk.StringVar(value=selected['value'])
        combo = ttk.Combobox(dialog, textvariable=choice_var, state='readonly', values=languages, width=12)
        combo.grid(row=1, column=0, columnspan=2, padx=12, pady=(0, 12), sticky='ew')
        combo.focus_set()

        def confirm():
            selected['value'] = choice_var.get().strip().lower() or selected['value']
            dialog.destroy()

        def cancel():
            dialog.destroy()

        ttk.Button(dialog, text='OK', command=confirm).grid(row=2, column=0, padx=(12, 6), pady=(0, 12), sticky='ew')
        ttk.Button(dialog, text='Abbrechen' if de else 'Cancel', command=cancel).grid(row=2, column=1, padx=(6, 12), pady=(0, 12), sticky='ew')
        dialog.columnconfigure(0, weight=1)
        dialog.columnconfigure(1, weight=1)
        dialog.protocol('WM_DELETE_WINDOW', cancel)
        self._center_window(dialog)
        self.root.wait_window(dialog)
        return selected['value']

    def _apply_language_sources(self, main_file: str, auto_prompt: bool = False):
        embedded_langs = self._detect_embedded_languages_for_file(main_file)
        namespace_uri = self._get_namespace_uri_for_file(main_file)
        for lang in embedded_langs:
            self.available_language_files.setdefault(lang, '')
        languages = sorted(self.available_language_files.keys())
        if not languages:
            languages = ['en']
            self.available_language_files['en'] = ''
        self.language_combo['values'] = languages
        if 'en' in languages:
            default_lang = 'en'
        elif 'de' in languages:
            default_lang = 'de'
        else:
            default_lang = languages[0]
        should_prompt = auto_prompt and len(languages) > 1 and namespace_uri == 'http://www.io-link.com/IODD/2009/11'
        selected_lang = self._prompt_language_selection(languages, default_lang) if should_prompt else default_lang
        self.language_var.set(selected_lang)
        selected_translation = self.available_language_files.get(selected_lang, '') if selected_lang else ''
        self.translation_file_path.set(selected_translation)
        self.current_language_code = selected_lang or 'en'
        self.use_embedded_language_texts = bool(embedded_langs) and not bool(selected_translation)
        self.translation_map = self.load_translations(selected_translation) if selected_translation else {}

    def _scan_extracted_languages(self, extracted_dir: Path):
        xml_files = self._find_xml_files(extracted_dir)
        if not xml_files:
            raise RuntimeError('Im Download wurden keine XML-Dateien gefunden.')
        main_file, translation_file = self.determine_main_and_translation(xml_files)
        if not main_file:
            raise RuntimeError('Keine Haupt-IODD im Download gefunden.')
        self.browser_main_iodd_path = main_file
        self.available_language_files = {}
        for xml_file in xml_files:
            if xml_file == main_file:
                continue
            lang = self._extract_language_code(xml_file)
            if lang and lang not in self.available_language_files:
                self.available_language_files[lang] = xml_file
        if translation_file:
            lang = self._extract_language_code(translation_file)
            if lang and lang not in self.available_language_files:
                self.available_language_files[lang] = translation_file
        self.iodd_file_path.set(main_file)
        self._apply_language_sources(main_file, auto_prompt=True)
        self._set_finder_status(f'Download erkannt: {Path(self.detected_download_file).name}')

    def _prepare_download_content(self, downloaded_file: Path):
        self.detected_download_file = str(downloaded_file)
        target_dir = self.cache_dir / f'{downloaded_file.stem}_{int(time.time())}'
        target_dir.mkdir(parents=True, exist_ok=True)
        self.browser_extract_dir = str(target_dir)
        if downloaded_file.suffix.lower() == '.zip':
            # V2.5: ZIP-Downloads laufen ueber denselben Paket-/Sprachdialog wie lokale ZIPs
            self._handle_zip_files([str(downloaded_file)])
            return
        elif downloaded_file.suffix.lower() == '.xml':
            xml_copy = target_dir / downloaded_file.name
            xml_copy.write_bytes(downloaded_file.read_bytes())
            self._scan_extracted_languages(target_dir)
        else:
            raise RuntimeError(f'Nicht unterstütztes Dateiformat: {downloaded_file.name}')

    DOWNLOAD_TIMEOUT_S = 180
    DOWNLOAD_POLL_MS = 1000

    def wait_for_ioddfinder_download(self):
        """Button-Handler: Umschalter. Erster Klick startet die Ueberwachung, zweiter Klick beendet sie."""
        if self._download_wait is not None:
            self._stop_download_wait(self.tr('finder_wait_cancelled'))
        else:
            self._start_download_wait()

    def _start_download_wait(self):
        if self._download_wait is not None:
            return
        self._download_wait = {
            'start': time.time(),
            'before': {str(p) for p in self._candidate_download_files()},
            'after_id': None,
        }
        self.wait_download_button.configure(text=self.tr('finder_wait_cancel'))
        self._poll_download()

    def _stop_download_wait(self, status_text: str = ''):
        state = self._download_wait
        self._download_wait = None
        if state and state.get('after_id'):
            try:
                self.root.after_cancel(state['after_id'])
            except Exception:
                pass
        self.wait_download_button.configure(text=self.tr('finder_wait'))
        if status_text:
            self._set_finder_status(status_text)

    def _poll_download(self):
        """Ein einzelner Pruefschritt; plant sich selbst per after() neu. Keine verschachtelten Schleifen."""
        state = self._download_wait
        if state is None:
            return
        state['after_id'] = None
        elapsed = time.time() - state['start']
        try:
            found_file = self._find_new_download(state['start'], state['before'])
        except Exception:
            found_file = None
        if found_file is not None:
            self._stop_download_wait(f'Download: {found_file.name}')
            try:
                self._prepare_download_content(found_file)
                if self.language_var.get() and found_file.suffix.lower() == '.xml':
                    self.load_selected_browser_language()
            except Exception as exc:
                self._set_finder_status(self.tr('msg_finder_download_failed').split(':')[0])
                _mb.showerror('IODDfinder', self.tr('msg_finder_download_failed').format(error=exc))
            return
        if elapsed >= self.DOWNLOAD_TIMEOUT_S:
            self._stop_download_wait(self.tr('finder_wait_timeout'))
            _mb.showinfo('IODDfinder', self.tr('msg_finder_no_download'))   # genau einmal
            return
        remaining = int(self.DOWNLOAD_TIMEOUT_S - elapsed)
        self.finder_status_var.set(self.tr('finder_wait_active').format(seconds=remaining))
        state['after_id'] = self.root.after(self.DOWNLOAD_POLL_MS, self._poll_download)

    def load_selected_browser_language(self):
        if not self.browser_main_iodd_path:
            _mb.showwarning(self.tr('msg_title_notice'), self.tr('msg_finder_select_download_first'))
            return
        selected_lang = self.language_var.get().strip().lower() or 'en'
        translation_file = self.available_language_files.get(selected_lang, '')
        embedded_langs = self._detect_embedded_languages_for_file(self.browser_main_iodd_path)
        self.iodd_file_path.set(self.browser_main_iodd_path)
        self.translation_file_path.set(translation_file)
        self.current_language_code = selected_lang
        self.use_embedded_language_texts = bool(embedded_langs) and not bool(translation_file)
        self.translation_map = self.load_translations(translation_file) if translation_file else {}
        self.parse_iodd()


    def _normalize_comment_config(self, config: Optional[dict] = None) -> Dict[str, object]:
        config = config or {}

        def _choice(value, allowed, default):
            value = str(value) if value is not None else default
            return value if value in allowed else default

        raw_parts = config.get('parts', self.default_comment_parts)
        parts = []
        seen = set()
        for part in raw_parts:
            if part in self.comment_part_labels and part not in seen:
                parts.append(part)
                seen.add(part)

        raw_separators = config.get('separators')
        needed = max(0, len(parts) - 1)
        if isinstance(raw_separators, list):
            separators = [str(sep)[:3] for sep in raw_separators]
        else:
            separators = list(getattr(self, 'default_comment_separators', self.DEFAULT_CONFIG['separators']))
        while len(separators) < needed:
            separators.append(self.default_separator)
        separators = separators[:needed]
        unit_with_brackets = bool(config.get('unit_with_brackets', True))
        external_accessible = bool(config.get('external_accessible', False))
        external_visible = bool(config.get('external_visible', False)) if external_accessible else False
        external_writable = bool(config.get('external_writable', False)) if external_accessible else False
        ui_language = str(config.get('ui_language', 'de')).lower()
        if ui_language not in ('de', 'en'):
            ui_language = 'de'
        naming_style = str(config.get('naming_style', 'PascalCase'))
        if naming_style == 'OpenPLC':
            naming_style = 'snake_case'
        if naming_style not in self.naming_style_options:
            naming_style = 'PascalCase'
        use_type_prefix = bool(config.get('use_type_prefix', False))
        return {
            'parts': parts,
            'separators': separators,
            'unit_with_brackets': unit_with_brackets,
            'external_accessible': external_accessible,
            'external_visible': external_visible,
            'external_writable': external_writable,
            'ui_language': ui_language,
            'naming_style': naming_style,
            'use_type_prefix': use_type_prefix,
            'with_pqi': bool(config.get('with_pqi', False)),
            'pqi_export_mode': _choice(config.get('pqi_export_mode'), ('without', 'with', 'both'), self.DEFAULT_CONFIG['pqi_export_mode']),
            'pqi_format': _choice(config.get('pqi_format'), ('bits', 'byte'), 'bits'),
            'pqi_input_mode': _choice(config.get('pqi_input_mode'), ('auto', 'device', 'fixed'), self.DEFAULT_CONFIG['pqi_input_mode']),
            'pqi_input_length': self._parse_input_length(config.get('pqi_input_length')) or self.DEFAULT_CONFIG['pqi_input_length'],
            'gsdml_files': [str(x) for x in config.get('gsdml_files', []) if isinstance(x, str) and x.strip()]
                           if isinstance(config.get('gsdml_files', []), list) else [],
            'multibit_byte_mode': _choice(config.get('multibit_byte_mode'), ('bits', 'byte'), 'bits'),
            'filename_prefix': str(config.get('filename_prefix', self.DEFAULT_PREFIX)).strip() or self.DEFAULT_PREFIX,
            'filename_separator': self._clean_name_separator(config.get('filename_separator', '_')),
            'filename_separator_lang': self._clean_name_separator(
                config.get('filename_separator_lang', config.get('filename_separator', '_'))),
            'filename_vendor': bool(config.get('filename_vendor', True)),
            'filename_sensor': bool(config.get('filename_sensor', True)),
            'filename_language': bool(config.get('filename_language', True)),
        }

    def _load_comment_config(self) -> Dict[str, object]:
        try:
            if self.comment_config_path.exists():
                data = json.loads(self.comment_config_path.read_text(encoding='utf-8'))
                cfg = self._normalize_comment_config(data)
                self.unit_brackets_var.set(bool(cfg.get('unit_with_brackets', True)))
                self.external_accessible_var.set(bool(cfg.get('external_accessible', False)))
                self.external_visible_var.set(bool(cfg.get('external_visible', False)))
                self.external_writable_var.set(bool(cfg.get('external_writable', False)))
                self.current_ui_language = cfg.get('ui_language', 'de')
                self.naming_style_var.set(cfg.get('naming_style', 'PascalCase'))
                self.use_type_prefix_var.set(bool(cfg.get('use_type_prefix', False)))
                self.with_pqi_var.set(bool(cfg.get('with_pqi', False)))
                self.pqi_export_mode_var.set(cfg.get('pqi_export_mode', self.DEFAULT_CONFIG['pqi_export_mode']))
                self.pqi_format_var.set(cfg.get('pqi_format', 'bits'))
                self.pqi_input_mode_var.set(cfg.get('pqi_input_mode', self.DEFAULT_CONFIG['pqi_input_mode']))
                self.pqi_input_length_var.set(str(cfg.get('pqi_input_length', self.DEFAULT_CONFIG['pqi_input_length'])))
                self.multibit_byte_mode_var.set(cfg.get('multibit_byte_mode', 'bits'))
                self.filename_prefix_var.set(cfg.get('filename_prefix', self.DEFAULT_PREFIX))
                self.filename_separator_var.set(cfg.get('filename_separator', '_'))
                self.filename_separator_lang_var.set(cfg.get('filename_separator_lang', '_'))
                self.filename_vendor_var.set(bool(cfg.get('filename_vendor', True)))
                self.filename_sensor_var.set(bool(cfg.get('filename_sensor', True)))
                self.filename_language_var.set(bool(cfg.get('filename_language', True)))
                self.ui_language_loaded_from_config = True
                return cfg
        except Exception:
            pass
        cfg = self._normalize_comment_config({})
        self.unit_brackets_var.set(bool(cfg.get('unit_with_brackets', True)))
        self.external_accessible_var.set(bool(cfg.get('external_accessible', False)))
        self.external_visible_var.set(bool(cfg.get('external_visible', False)))
        self.external_writable_var.set(bool(cfg.get('external_writable', False)))
        self.current_ui_language = cfg.get('ui_language', 'de')
        self.naming_style_var.set(cfg.get('naming_style', 'PascalCase'))
        self.use_type_prefix_var.set(bool(cfg.get('use_type_prefix', False)))
        self.with_pqi_var.set(bool(cfg.get('with_pqi', False)))
        self.pqi_export_mode_var.set(cfg.get('pqi_export_mode', self.DEFAULT_CONFIG['pqi_export_mode']))
        self.pqi_format_var.set(cfg.get('pqi_format', 'bits'))
        self.pqi_input_mode_var.set(cfg.get('pqi_input_mode', self.DEFAULT_CONFIG['pqi_input_mode']))
        self.pqi_input_length_var.set(str(cfg.get('pqi_input_length', self.DEFAULT_CONFIG['pqi_input_length'])))
        self.multibit_byte_mode_var.set(cfg.get('multibit_byte_mode', 'bits'))
        self.filename_prefix_var.set(cfg.get('filename_prefix', self.DEFAULT_PREFIX))
        self.filename_separator_var.set(cfg.get('filename_separator', '_'))
        self.filename_separator_lang_var.set(cfg.get('filename_separator_lang', '_'))
        self.filename_vendor_var.set(bool(cfg.get('filename_vendor', True)))
        self.filename_sensor_var.set(bool(cfg.get('filename_sensor', True)))
        self.filename_language_var.set(bool(cfg.get('filename_language', True)))
        self.ui_language_loaded_from_config = True
        return cfg

    def _save_comment_config(self):
        self.comment_config['unit_with_brackets'] = bool(self.unit_brackets_var.get())
        self.comment_config['external_accessible'] = bool(self.external_accessible_var.get())
        self.comment_config['external_visible'] = bool(self.external_visible_var.get())
        self.comment_config['external_writable'] = bool(self.external_writable_var.get())
        self.comment_config['ui_language'] = self.current_ui_language
        self.comment_config['naming_style'] = self.naming_style_var.get()
        self.comment_config['use_type_prefix'] = bool(self.use_type_prefix_var.get())
        self.comment_config['with_pqi'] = bool(self.with_pqi_var.get())
        self.comment_config['pqi_export_mode'] = self.pqi_export_mode_var.get()
        self.comment_config['pqi_format'] = self.pqi_format_var.get()
        self.comment_config['pqi_input_mode'] = self.pqi_input_mode_var.get()
        self.comment_config['pqi_input_length'] = self.pqi_input_length_var.get()
        self.comment_config['multibit_byte_mode'] = self.multibit_byte_mode_var.get()
        self.comment_config['filename_prefix'] = self.filename_prefix_var.get().strip() or self.DEFAULT_PREFIX
        self.comment_config['filename_separator'] = self._clean_name_separator(self.filename_separator_var.get())
        self.comment_config['filename_separator_lang'] = self._clean_name_separator(self.filename_separator_lang_var.get())
        self.comment_config['filename_vendor'] = bool(self.filename_vendor_var.get())
        self.comment_config['filename_sensor'] = bool(self.filename_sensor_var.get())
        self.comment_config['filename_language'] = bool(self.filename_language_var.get())
        self._write_comment_config()

    def _write_comment_config(self):
        self.comment_config = self._normalize_comment_config(self.comment_config)
        self.comment_config_path.write_text(
            json.dumps(self.comment_config, ensure_ascii=False, indent=2),
            encoding='utf-8'
        )

    NAMING_EXAMPLES = (('Switch Point 1', 'BooleanT', 1), ('Temperature', 'IntegerT', 16))

    def _update_naming_example(self):
        """Zeigt neben dem Feldnamenstil, wie zwei typische Felder exportiert werden."""
        if not hasattr(self, 'naming_example_var'):
            return
        names = [self._format_udt_field_name(n, t, b, add_prefix=True) for n, t, b in self.NAMING_EXAMPLES]
        self.naming_example_var.set(('z. B. ' if self.current_ui_language == 'de' else 'e.g. ') + ', '.join(names))

    def _on_naming_style_changed(self):
        current = self.naming_style_var.get()
        if current not in self.naming_style_options:
            self.naming_style_var.set('PascalCase')
        self._update_naming_example()
        try:
            self._save_comment_config()
        except Exception:
            pass

    def _on_prefix_option_changed(self):
        self._update_naming_example()
        try:
            self._save_comment_config()
        except Exception:
            pass

    def on_close(self):
        if getattr(self, '_download_wait', None) is not None:
            self._stop_download_wait()
        try:
            self._save_comment_config()
        except Exception:
            pass
        self.root.destroy()

    def _part_label(self, part_key: str) -> str:
        return self.comment_part_labels.get(part_key, part_key)

    def _get_available_comment_part_keys(self) -> List[str]:
        active = set(self.comment_config.get('parts', []))
        return [key for key in self.comment_part_labels.keys() if key not in active]

    def _setup_comment_builder(self, parent):
        # V2.9: drei eigenstaendige Gruppen nebeneinander
        self.builder_row = ttk.Frame(parent)
        self.builder_row.grid(row=2, column=0, columnspan=3, sticky='ew', pady=(0, 10))
        self.builder_row.columnconfigure(0, weight=2, uniform='builder')
        self.builder_row.columnconfigure(1, weight=1, uniform='builder')
        self.builder_row.rowconfigure(0, weight=1)
        self.comment_frame = ttk.LabelFrame(self.builder_row, text='UDT-Kommentar', padding=10)
        self.comment_frame.grid(row=0, column=0, sticky='nsew')
        self.comment_frame.columnconfigure(0, weight=1)
        self.comment_frame.columnconfigure(1, weight=2)
        self.side_frame = ttk.Frame(self.builder_row)
        self.side_frame.grid(row=0, column=1, sticky='nsew', padx=(10, 0))
        self.side_frame.columnconfigure(0, weight=1)
        self.side_frame.rowconfigure(1, weight=1)

        left_frame = ttk.Frame(self.comment_frame)
        left_frame.grid(row=0, column=0, sticky='nsew', padx=(0, 8))
        left_frame.columnconfigure(0, weight=1)
        self.available_part_label = ttk.Label(left_frame, text='Verfügbarer Baustein:')
        self.available_part_label.grid(row=0, column=0, sticky='w')
        self.available_part_combo = ttk.Combobox(left_frame, textvariable=self.available_part_var, state='readonly')
        self.available_part_combo.grid(row=1, column=0, sticky='ew', pady=(4, 0))
        self.add_comment_part_button = ttk.Button(left_frame, text='Hinzufügen', command=self.add_comment_part)
        self.add_comment_part_button.grid(row=2, column=0, sticky='ew', pady=(6, 0))

        center_frame = ttk.Frame(self.comment_frame)
        center_frame.grid(row=0, column=1, sticky='nsew', padx=(8, 0))
        center_frame.columnconfigure(0, weight=1)
        center_frame.columnconfigure(1, weight=1)
        center_frame.rowconfigure(0, weight=0)

        active_frame_left = ttk.LabelFrame(center_frame, text='1-4', padding=6)
        active_frame_left.grid(row=0, column=0, sticky='new', padx=(0, 4))
        active_frame_left.columnconfigure(0, weight=1)
        active_frame_left.rowconfigure(0, weight=0)

        active_frame_right = ttk.LabelFrame(center_frame, text='5-8', padding=6)
        active_frame_right.grid(row=0, column=1, sticky='new', padx=(4, 0))
        active_frame_right.columnconfigure(0, weight=1)
        active_frame_right.rowconfigure(0, weight=0)

        self.comment_listboxes = []
        for list_container in (active_frame_left, active_frame_right):
            listbox = tk.Listbox(list_container, height=4, exportselection=False)
            listbox.grid(row=0, column=0, sticky='ew')
            listbox.bind('<<ListboxSelect>>', lambda _event, lb=listbox: self._handle_comment_listbox_select(lb))
            self.comment_listboxes.append(listbox)
        self.comment_listbox = self.comment_listboxes[0]

        actions_frame = ttk.Frame(center_frame)
        actions_frame.grid(row=1, column=0, columnspan=2, sticky='ew', pady=(8, 0))
        actions_frame.columnconfigure(0, weight=1)
        actions_frame.columnconfigure(1, weight=1)
        actions_frame.columnconfigure(2, weight=1)
        self.move_comment_up_button = ttk.Button(actions_frame, text='Nach oben', command=self.move_comment_part_up)
        self.move_comment_up_button.grid(row=0, column=0, sticky='ew', padx=(0, 4))
        self.move_comment_down_button = ttk.Button(actions_frame, text='Nach unten', command=self.move_comment_part_down)
        self.move_comment_down_button.grid(row=0, column=1, sticky='ew', padx=4)
        self.remove_comment_part_button = ttk.Button(actions_frame, text='Entfernen', command=self.remove_comment_part)
        self.remove_comment_part_button.grid(row=0, column=2, sticky='ew', padx=(4, 0))


        self.udt_attr_frame = ttk.LabelFrame(self.side_frame, text='TIA Attribute', padding=8)
        self.udt_attr_frame.grid(row=0, column=0, sticky='ew')
        self.udt_attr_frame.columnconfigure(0, weight=1)
        self.external_accessible_checkbutton = ttk.Checkbutton(
            self.udt_attr_frame,
            text='ExternalAccessible',
            variable=self.external_accessible_var,
            command=self._on_external_accessible_changed
        )
        self.external_accessible_checkbutton.grid(row=0, column=0, sticky='w')
        self.external_visible_checkbutton = ttk.Checkbutton(
            self.udt_attr_frame,
            text='ExternalVisible',
            variable=self.external_visible_var,
            command=self._on_external_option_changed
        )
        self.external_visible_checkbutton.grid(row=1, column=0, sticky='w', pady=(4, 0))
        self.external_writable_checkbutton = ttk.Checkbutton(
            self.udt_attr_frame,
            text='ExternalWritable',
            variable=self.external_writable_var,
            command=self._on_external_option_changed
        )
        self.external_writable_checkbutton.grid(row=2, column=0, sticky='w', pady=(4, 0))
        self._update_external_option_states()

        self.separator_editor_frame = ttk.Frame(self.comment_frame)
        self.separator_editor_frame.grid(row=1, column=0, columnspan=2, sticky='ew', pady=(10, 0))
        self.separator_editor_frame.columnconfigure(0, weight=1, uniform='commentrow')
        self.separator_editor_frame.columnconfigure(1, weight=1, uniform='commentrow')
        self.preview_frame = ttk.LabelFrame(self.separator_editor_frame, text='Vorschau', padding=6)
        # V2.6: Vorschau unter den Trennzeichenfeldern 1-5 und 5-8
        self.preview_frame.grid(row=2, column=0, columnspan=2, sticky='nsew', pady=(8, 0))
        self.preview_frame.columnconfigure(0, weight=1)
        self.comment_preview_label = ttk.Label(self.preview_frame, text='Vorschau:')
        self.comment_preview_label.grid(row=0, column=0, sticky='w')
        self.comment_preview_value_label = ttk.Label(
            self.preview_frame,
            textvariable=self.comment_preview_var,
            relief=tk.SUNKEN,
            anchor='nw',
            justify='left',
            wraplength=700
        )
        self.preview_frame.bind('<Configure>', lambda event: self.comment_preview_value_label.configure(
            wraplength=max(200, int(event.width) - 30)))
        self.comment_preview_value_label.grid(row=1, column=0, sticky='nsew', pady=(4, 0))
        # V2.5: Einheiten-Option direkt an der Vorschau, da sie nur das Kommentarformat betrifft
        self.unit_brackets_checkbutton = ttk.Checkbutton(
            self.preview_frame,
            text='Unit in Klammern ausgeben',
            variable=self.unit_brackets_var,
            command=self._on_comment_option_changed
        )
        self.unit_brackets_checkbutton.grid(row=2, column=0, sticky='w', pady=(6, 0))
        self.export_frame = ttk.LabelFrame(self.side_frame, text='Export', padding=8)
        self.export_frame.grid(row=1, column=0, sticky='nsew', pady=(10, 0))
        self.export_frame.columnconfigure(0, weight=1)
        self.naming_style_label = ttk.Label(self.export_frame, text='Feldnamenstil:')
        self.naming_style_label.grid(row=0, column=0, sticky='w')
        self.naming_style_combo = ttk.Combobox(
            self.export_frame,
            textvariable=self.naming_style_var,
            state='readonly',
            values=self.naming_style_options,
            width=16,
        )
        style_row = ttk.Frame(self.export_frame)
        style_row.grid(row=1, column=0, sticky='ew', pady=(4, 6))
        style_row.columnconfigure(1, weight=1)
        self.naming_style_combo.destroy()
        self.naming_style_combo = ttk.Combobox(style_row, textvariable=self.naming_style_var, state='readonly',
                                               values=self.naming_style_options, width=14)
        self.naming_style_combo.grid(row=0, column=0, sticky='w')
        self.naming_style_combo.bind('<<ComboboxSelected>>', lambda _event: self._on_naming_style_changed())
        # V2.8: Live-Beispiel, passt sich Stil und Typpraefix an
        self.naming_example_var = tk.StringVar(value='')
        ttk.Label(style_row, textvariable=self.naming_example_var, foreground=IFM['accent_lt']).grid(
            row=0, column=1, sticky='w', padx=(10, 0))
        self.use_type_prefix_checkbutton = ttk.Checkbutton(
            self.export_frame,
            text='Präfix nach Datentyp (x, i, ui, r, ...)',
            variable=self.use_type_prefix_var,
            command=self._on_prefix_option_changed,
        )
        self.use_type_prefix_checkbutton.grid(row=2, column=0, sticky='w', pady=(0, 8))
        data_export_row = ttk.Frame(self.export_frame)
        data_export_row.grid(row=3, column=0, sticky='ew')
        data_export_row.columnconfigure(0, weight=1)
        data_export_row.columnconfigure(1, weight=1)
        data_export_row.columnconfigure(2, weight=1)
        self.export_csv_button = ttk.Button(data_export_row, text='CSV exportieren', command=self.export_csv_bundle)
        self.export_csv_button.grid(row=0, column=0, sticky='ew', padx=(0, 3))
        self.export_excel_button = ttk.Button(data_export_row, text='Excel exportieren', command=self.export_excel_workbook)
        self.export_excel_button.grid(row=0, column=1, sticky='ew', padx=3)
        # V3.4: Symboltabelle fuer SIMATIC Manager V5.7 (Excel + SDF)
        self.export_s7_button = ttk.Button(data_export_row, text='STEP 7 Symbole', command=self.show_s7_symbol_export)
        self.export_s7_button.grid(row=0, column=2, sticky='ew', padx=(3, 0))
        _ToolTip(self.export_s7_button, 'Symboltabelle für SIMATIC Manager V5.7 (STEP 7 classic): Excel + SDF / '
                                        'symbol table for SIMATIC Manager V5.7: Excel + SDF')
        # V3.0: eigene Zeile direkt ueber 'UDT exportieren', orange hervorgehoben
        self.export_settings_button = ttk.Button(self.export_frame, text='UDT-Export-Einstellungen',
                                                 command=self.show_export_settings, style='AccentOutline.TButton')
        self.export_settings_button.grid(row=4, column=0, sticky='ew', pady=(10, 0))
        self.export_settings_summary_var = tk.StringVar(value='')
        ttk.Label(self.export_frame, textvariable=self.export_settings_summary_var, style='Hint.TLabel',
                  wraplength=520, justify='left').grid(row=5, column=0, sticky='w', pady=(4, 0))
        self.export_udt_button = ttk.Button(self.export_frame, text='UDT exportieren', command=self.export_udt_bundle,
                                            style='Accent.TButton')
        self.export_udt_button.grid(row=6, column=0, sticky='ew', pady=(6, 0), ipady=10)
        self._update_export_settings_summary()
        self._update_naming_example()

    def _refresh_comment_builder_ui(self):
        self.comment_config = self._normalize_comment_config(self.comment_config)
        parts = self.comment_config['parts']
        separators = self.comment_config['separators']
        selected_index = self._selected_comment_index()

        if self.comment_listboxes:
            for listbox_index, listbox in enumerate(self.comment_listboxes):
                listbox.delete(0, tk.END)
                start_index = listbox_index * 4
                end_index = start_index + 4
                for global_index, part in enumerate(parts[start_index:end_index], start=start_index):
                    listbox.insert(tk.END, f'{global_index + 1}. {self._part_label(part)}')
            if selected_index is not None and selected_index < len(parts):
                self._set_selected_comment_index(selected_index)

        available_keys = self._get_available_comment_part_keys()
        available_labels = [self._part_label(key) for key in available_keys]
        if hasattr(self, 'available_part_combo'):
            self.available_part_combo['values'] = available_labels
        if available_labels:
            if self.available_part_var.get() not in available_labels:
                self.available_part_var.set(available_labels[0])
        else:
            self.available_part_var.set('')

        if self.separator_editor_frame is not None:
            for child in self.separator_editor_frame.winfo_children():
                if child is not self.preview_frame:
                    child.destroy()
            self.separator_vars = []
            ttk.Label(
                self.separator_editor_frame,
                text=self.tr('comment_separator_hint')
            ).grid(row=0, column=0, columnspan=2, sticky='ew')

            def _slot_text(slot_index: int) -> str:
                if slot_index < len(parts):
                    return self._part_label(parts[slot_index])
                return '-'

            def _create_separator_field(parent, row_index: int, left_slot: int, right_slot: int, sep_index: int):
                pair_frame = ttk.Frame(parent)
                pair_frame.grid(row=row_index, column=0, sticky='ew', pady=(2, 0))
                pair_frame.columnconfigure(4, weight=1)
                ttk.Label(pair_frame, text=f'{left_slot + 1}→{right_slot + 1}').grid(row=0, column=0, sticky='w', padx=(0, 4))
                sep_var = tk.StringVar(value=separators[sep_index][:3] if sep_index < len(separators) else '')
                def _on_sep_change(*_args, index=sep_index, var=sep_var):
                    value = var.get()[:3]
                    if var.get() != value:
                        var.set(value)
                        return
                    if index < len(self.comment_config['separators']):
                        self.comment_config['separators'][index] = value
                    self._update_comment_preview()
                sep_var.trace_add('write', _on_sep_change)
                self.separator_vars.append(sep_var)
                state = 'normal' if right_slot < len(parts) else 'disabled'
                ttk.Entry(pair_frame, textvariable=sep_var, width=4, state=state).grid(row=0, column=1, sticky='w')
                ttk.Label(pair_frame, text=_slot_text(left_slot)).grid(row=0, column=2, sticky='w', padx=(4, 3))
                ttk.Label(pair_frame, text='→').grid(row=0, column=3, sticky='w', padx=(0, 3))
                ttk.Label(pair_frame, text=_slot_text(right_slot)).grid(row=0, column=4, sticky='w')
                return pair_frame

            left_group = ttk.LabelFrame(self.separator_editor_frame, text='1-5', padding=4)
            left_group.grid(row=1, column=0, sticky='nsew', padx=(0, 4), pady=(6, 0))
            left_group.columnconfigure(0, weight=1)
            _create_separator_field(left_group, 0, 0, 1, 0)
            _create_separator_field(left_group, 1, 1, 2, 1)
            _create_separator_field(left_group, 2, 2, 3, 2)
            _create_separator_field(left_group, 3, 3, 4, 3)

            right_group = ttk.LabelFrame(self.separator_editor_frame, text='5-8', padding=4)
            right_group.grid(row=1, column=1, sticky='nsew', padx=(4, 0), pady=(6, 0))
            right_group.columnconfigure(0, weight=1)
            _create_separator_field(right_group, 0, 4, 5, 4)
            _create_separator_field(right_group, 1, 5, 6, 5)
            _create_separator_field(right_group, 2, 6, 7, 6)

        _apply_card_styles(self.separator_editor_frame, inside=True)
        self._update_comment_preview()

    def _handle_comment_listbox_select(self, source_listbox):
        for listbox in self.comment_listboxes:
            if listbox is not source_listbox:
                listbox.selection_clear(0, tk.END)
        self._update_comment_preview()

    def _set_selected_comment_index(self, idx: Optional[int]):
        for listbox in self.comment_listboxes:
            listbox.selection_clear(0, tk.END)
        if idx is None or idx < 0:
            return
        listbox_index = idx // 4
        local_index = idx % 4
        if 0 <= listbox_index < len(self.comment_listboxes):
            target = self.comment_listboxes[listbox_index]
            if local_index < target.size():
                target.selection_set(local_index)
                target.see(local_index)

    def _on_comment_option_changed(self):
        self.comment_config['unit_with_brackets'] = bool(self.unit_brackets_var.get())
        self._update_comment_preview()
        self._save_comment_config()

    def _update_external_option_states(self):
        accessible = bool(self.external_accessible_var.get())
        if not accessible:
            self.external_visible_var.set(False)
            self.external_writable_var.set(False)
        if hasattr(self, 'external_visible_checkbutton'):
            self.external_visible_checkbutton.configure(state='normal' if accessible else 'disabled')
        if hasattr(self, 'external_writable_checkbutton'):
            self.external_writable_checkbutton.configure(state='normal' if accessible else 'disabled')

    def _on_external_accessible_changed(self):
        self._update_external_option_states()
        self._save_comment_config()

    def _on_external_option_changed(self):
        if not self.external_accessible_var.get():
            self.external_visible_var.set(False)
            self.external_writable_var.set(False)
        self._save_comment_config()

    def _selected_comment_index(self) -> Optional[int]:
        if self.comment_listboxes:
            for listbox_index, listbox in enumerate(self.comment_listboxes):
                selection = listbox.curselection()
                if selection:
                    return listbox_index * 4 + selection[0]
        if self.comment_listbox is None:
            return None
        selection = self.comment_listbox.curselection()
        return selection[0] if selection else None

    def add_comment_part(self):
        label = self.available_part_var.get().strip()
        if not label:
            return
        reverse_map = {self._part_label(key): key for key in self.comment_part_labels.keys()}
        part_key = reverse_map.get(label)
        if not part_key or part_key in self.comment_config['parts']:
            return
        self.comment_config['parts'].append(part_key)
        self.comment_config = self._normalize_comment_config(self.comment_config)
        self._refresh_comment_builder_ui()
        self._save_comment_config()

    def remove_comment_part(self):
        idx = self._selected_comment_index()
        if idx is None:
            return
        del self.comment_config['parts'][idx]
        self.comment_config = self._normalize_comment_config(self.comment_config)
        self._refresh_comment_builder_ui()
        if idx > 0:
            self._set_selected_comment_index(idx - 1)
        self._save_comment_config()

    def move_comment_part_up(self):
        idx = self._selected_comment_index()
        if idx is None or idx <= 0:
            return
        parts = self.comment_config['parts']
        parts[idx - 1], parts[idx] = parts[idx], parts[idx - 1]
        self.comment_config = self._normalize_comment_config(self.comment_config)
        self._refresh_comment_builder_ui()
        self._set_selected_comment_index(idx - 1)
        self._save_comment_config()

    def move_comment_part_down(self):
        idx = self._selected_comment_index()
        if idx is None or idx >= len(self.comment_config['parts']) - 1:
            return
        parts = self.comment_config['parts']
        parts[idx + 1], parts[idx] = parts[idx], parts[idx + 1]
        self.comment_config = self._normalize_comment_config(self.comment_config)
        self._refresh_comment_builder_ui()
        self._set_selected_comment_index(idx + 1)
        self._save_comment_config()

    def _export_lang(self) -> str:
        """Sprache generierter UDT-Kommentartexte: 'de' nur wenn die Exportsprache Deutsch ist, sonst 'en'."""
        return 'de' if (getattr(self, 'current_language_code', '') or '').lower().startswith('de') else 'en'

    def _get_comment_part_value(self, entry: dict, part_key: str) -> str:
        unit = (entry.get('unit') or '').strip()
        desc = (entry.get('description') or '').strip().replace('\n', ' ').replace('\r', ' ')
        original_name = (entry.get('original_name') or '').strip()
        lower_value = str(entry.get('lower_value') or '').strip()
        upper_value = str(entry.get('upper_value') or '').strip()
        value_list_text = (entry.get('value_list_text') or '').strip()
        data_type = (entry.get('data_type') or '').strip()
        export_name = (entry.get('name') or '').strip()

        if part_key == 'unit':
            if not unit or unit == 'N/A':
                return ''
            return f'[{unit}]' if self.unit_brackets_var.get() else unit
        if part_key == 'original_name':
            return original_name
        if part_key == 'original_name_bit':
            if not original_name:
                return ''
            if entry.get('original_bit_idx') is not None:
                return f'{original_name} Bit{entry["original_bit_idx"]}'
            return original_name
        if part_key == 'description':
            return desc
        if part_key == 'range':
            if lower_value not in ('', 'N/A') or upper_value not in ('', 'N/A'):
                lo = lower_value if lower_value not in ('', 'N/A') else '-'
                hi = upper_value if upper_value not in ('', 'N/A') else '-'
                return f'Range: {lo} .. {hi}'
            return ''
        if part_key == 'values':
            if value_list_text in ('', 'N/A'):
                return ''
            return f"Values: {value_list_text.replace(' | ', ' ; ')}"
        if part_key == 'data_type':
            return data_type if data_type and data_type != 'Unknown' else ''
        if part_key == 'scaling':
            gradient = str(entry.get('gradient') or '').strip()
            offset = str(entry.get('offset') or '').strip()
            if not gradient and not offset:
                return ''
            label = 'Skalierung: Wert' if self._export_lang() == 'de' else 'Scaling: value'
            text = f'{label} × {gradient or "1"}'
            if offset and offset not in ('0', '0.0'):
                text += f' {"-" if offset.startswith("-") else "+"} {offset.lstrip("+-")}'
            return text
        if part_key == 'export_name':
            return export_name
        return ''

    def _build_comment_from_config(self, entry: dict, config: Optional[dict] = None) -> str:
        cfg = self._normalize_comment_config(config or self.comment_config)
        parts = cfg['parts']
        separators = cfg['separators']
        result = ''
        previous_index = None
        for idx, part_key in enumerate(parts):
            value = self._get_comment_part_value(entry, part_key)
            if not value:
                continue
            if result:
                sep = separators[previous_index] if previous_index is not None and previous_index < len(separators) else self.default_separator
                result += sep
            result += value
            previous_index = idx
        return result

    def _update_comment_preview(self):
        sample_entry = {
            'name': 'Temperature',
            'unit': '°C',
            'description': 'Prozesswert',
            'original_name': 'Temperature',
            'original_bit_idx': 2,
            'lower_value': '-20.0',
            'upper_value': '150.0',
            'value_list_text': '0=Off ; 1=On',
            'data_type': 'IntegerT',
            'gradient': '0.1',
            'offset': '0',
        }
        self.comment_preview_var.set(self._build_comment_from_config(sample_entry) or self.tr('comment_no_preview'))

    # ------------------------------------------------------------ Export-Einstellungen
    def _update_export_settings_summary(self):
        if not hasattr(self, 'export_settings_summary_var'):
            return
        de = self.current_ui_language == 'de'
        pqi = {'without': 'ohne PQI' if de else 'no PQI', 'with': 'mit PQI' if de else 'with PQI',
               'both': 'mit + ohne PQI' if de else 'with + without PQI'}[self.pqi_export_mode_var.get()]
        if self.pqi_export_mode_var.get() != 'without':
            pqi += ' (BYTE)' if self.pqi_format_var.get() == 'byte' else ' (Bits)'
            pqi += {'auto': ', Submodul auto' if de else ', submodule auto',
                    'device': ', direkt nach Gerätedaten' if de else ', directly after device data',
                    'fixed': f', Submodul {self.pqi_input_length_var.get()} I' if de else
                             f', submodule {self.pqi_input_length_var.get()} I'}.get(self.pqi_input_mode_var.get(), '')
        mb = ('Mehrbit: BYTE' if de else 'Multi-bit: BYTE') if self.multibit_byte_mode_var.get() == 'byte' else ('Mehrbit: Bits' if de else 'Multi-bit: bits')
        self.export_settings_summary_var.set(f'{pqi} · {mb}')

    def _build_export_settings_panel(self, parent, wraplength: int = 600, devices: Optional[list] = None):
        """Alle Export-Einstellungen als Frame. Wird im Dialog Export-Einstellungen und im Bulk-Dialog verwendet.
        Rueckgabe: (frame, cleanup). cleanup() entfernt die Variablen-Traces und muss beim Schliessen aufgerufen werden."""
        de = self.current_ui_language == 'de'
        panel = ttk.Frame(parent)
        panel.columnconfigure(0, weight=1)
        panel.columnconfigure(1, weight=1)

        pqi = ttk.LabelFrame(panel, text='PQI – Port Qualifier Information', padding=10)
        pqi.grid(row=0, column=0, sticky='nsew', padx=(0, 5))
        options = (('without', 'Ohne PQI'), ('with', 'Mit PQI'), ('both', 'Mit und ohne PQI separat')) if de else \
                  (('without', 'Without PQI'), ('with', 'With PQI'), ('both', 'With and without PQI separately'))
        for row, (value, label) in enumerate(options):
            ttk.Radiobutton(pqi, text=label, value=value, variable=self.pqi_export_mode_var).grid(row=row, column=0, sticky='w')
        ttk.Label(pqi, text='Darstellung:' if de else 'Representation:').grid(row=0, column=1, sticky='w', padx=(24, 0))
        ttk.Radiobutton(pqi, text='Bit granular (8 × BOOL)', value='bits', variable=self.pqi_format_var).grid(row=1, column=1, sticky='w', padx=(24, 0))
        ttk.Radiobutton(pqi, text='Als BYTE' if de else 'As BYTE', value='byte', variable=self.pqi_format_var).grid(row=2, column=1, sticky='w', padx=(24, 0))
        ttk.Label(pqi, text=('Nur ProcessData IN. Variante „Mit PQI“ erhält den Zusatz _<Eingangslänge>I+PQI, z. B. _8I+PQI.' if de else
                             'ProcessData IN only. The PQI variant receives the suffix _<input length>I+PQI, e.g. _8I+PQI.'),
                  style='Hint.TLabel', wraplength=wraplength // 2).grid(row=3, column=0, columnspan=2, sticky='w', pady=(6, 0))

        mb = ttk.LabelFrame(panel, text='Zusammenhängende Mehrbit-Felder' if de else 'Contiguous multi-bit fields', padding=10)
        mb.grid(row=0, column=1, sticky='nsew', padx=(5, 0))
        ttk.Radiobutton(mb, text='Als einzelne BOOLs exportieren' if de else 'Export as individual BOOLs',
                        value='bits', variable=self.multibit_byte_mode_var).grid(row=0, column=0, sticky='w')
        ttk.Radiobutton(mb, text='Betroffene Bytes als BYTE exportieren' if de else 'Export affected bytes as BYTE',
                        value='byte', variable=self.multibit_byte_mode_var).grid(row=1, column=0, sticky='w')
        ttk.Label(mb, text=('Nur ein zusammenhängendes Feld mit 2–7 Bits (z. B. Gerätestatus Bit 4..6) löst BYTE aus. '
                            'Einzelne BOOLs bleiben BOOL. Das ganze Byte wird als BYTE exportiert, Belegung Bit 0..7 im Kommentar.' if de else
                            'Only a contiguous 2–7-bit field (e.g. device status bit 4..6) triggers BYTE. Single BOOLs stay BOOL. '
                            'The whole byte is exported as BYTE with its bit 0..7 layout in the comment.'),
                  style='Hint.TLabel', wraplength=wraplength // 2, justify='left').grid(row=2, column=0, sticky='w', pady=(6, 0))

        # V3.5: Lage des PQI-Bytes = Eingangslaenge des im TIA Portal gewaehlten Submoduls
        position = ttk.LabelFrame(panel, text='PQI-Position (Eingangslänge des Submoduls im TIA Portal)' if de else
                                  'PQI position (input length of the submodule in TIA Portal)', padding=10)
        position.grid(row=1, column=0, columnspan=2, sticky='ew', pady=(10, 0))
        position.columnconfigure(5, weight=1)
        auto_button = ttk.Radiobutton(position, text='Automatisch' if de else 'Automatic', value='auto', variable=self.pqi_input_mode_var)
        auto_button.grid(row=0, column=0, sticky='w')
        lengths = ', '.join(map(str, self.SUBMODULE_INPUT_LENGTHS))
        _ToolTip(auto_button, (f'Kleinste passende Submodul-Länge laut GSDML AL16xx und AL1x0x: {lengths} Byte. '
                               'Andere Master (z. B. ältere AL1300–AL1303, AL1900: nur 1, 2, 4, 8, 16, 32) fest oder über die GSDML wählen.' if de else
                               f'Smallest matching submodule length according to GSDML AL16xx and AL1x0x: {lengths} bytes. '
                               'For other masters (e.g. older AL1300–AL1303, AL1900: only 1, 2, 4, 8, 16, 32) use a fixed value or the GSDML.'))
        device_button = ttk.Radiobutton(position, text='Direkt nach Gerätedaten' if de else 'Directly after device data',
                                        value='device', variable=self.pqi_input_mode_var)
        device_button.grid(row=0, column=1, sticky='w', padx=(16, 0))
        _ToolTip(device_button, 'Verhalten bis V3.4: kein Auffüllen.' if de else 'Behaviour up to V3.4: no padding.')
        ttk.Radiobutton(position, text='Fest (Byte):' if de else 'Fixed (bytes):', value='fixed',
                        variable=self.pqi_input_mode_var).grid(row=0, column=2, sticky='w', padx=(16, 0))
        length_box = ttk.Combobox(position, textvariable=self.pqi_input_length_var, width=5,
                                  values=[str(n) for n in self.SUBMODULE_INPUT_LENGTHS])
        length_box.grid(row=0, column=3, sticky='w', padx=(4, 0))
        _ToolTip(length_box, (f'Länge aus der Liste oder eigener Wert (1–{self.PQI_INPUT_LENGTH_MAX}) für andere Master.' if de else
                              f'Length from the list or your own value (1–{self.PQI_INPUT_LENGTH_MAX}) for other masters.'))
        # Auswahl oder Eintippen einer Laenge schaltet auf 'Fest', sonst bliebe die Eingabe ohne Wirkung
        for event in ('<<ComboboxSelected>>', '<KeyRelease>'):
            length_box.bind(event, lambda e: None if getattr(e, 'keysym', '') in ('Tab', 'Shift_L', 'Shift_R', 'Escape', 'ISO_Left_Tab')
                            else self.pqi_input_mode_var.set('fixed'))
        choice_var = tk.StringVar()

        def refresh_choice():
            keys = {self._device_key(d['main']) for d in self._pqi_table_devices(devices)}
            count = len(keys & set(self.pqi_submodule_choice))
            choice_var.set('' if not count else
                           (f'GSDML-Auswahl aktiv für {count} Gerät(e), hat Vorrang' if de else
                            f'GSDML selection active for {count} device(s), takes precedence'))
            refresh_example()

        def open_table():
            owner = panel.winfo_toplevel()

            def done():
                refresh_choice()
                owner.grab_set()
            self.show_pqi_master_table(self._pqi_table_devices(devices), on_close=done)

        table_button = ttk.Button(position, text='Master / Submodul je Gerät (GSDML) …' if de else 'Master / submodule per device (GSDML) …',
                                  command=open_table, style='AccentOutline.TButton')
        table_button.grid(row=0, column=4, sticky='w', padx=(20, 0))
        _ToolTip(table_button, ('GSDML importieren und je Gerät IO-Link Master und Submodul in einer Tabelle wählen.' if de else
                                'Import a GSDML and select IO-Link master and submodule per device in a table.'))
        ttk.Label(position, textvariable=choice_var, foreground=IFM['accent_lt']).grid(
            row=2, column=0, columnspan=6, sticky='w')
        ttk.Label(position, text=self._pqi_check_hint(), style='Warn.TLabel', wraplength=wraplength, justify='left').grid(
            row=1, column=0, columnspan=6, sticky='w', pady=(6, 0))

        names = ttk.LabelFrame(panel, text='Datei- und Typname' if de else 'File and type name', padding=10)
        names.grid(row=2, column=0, columnspan=2, sticky='ew', pady=(10, 0))
        ttk.Label(names, text='Präfix:' if de else 'Prefix:').grid(row=0, column=0, sticky='w')
        ttk.Entry(names, textvariable=self.filename_prefix_var, width=14).grid(row=0, column=1, columnspan=2, sticky='w', padx=(6, 0))
        # Reihenfolge wie im Dateinamen: Hersteller | Trennzeichen | Sensor | Trennzeichen | Sprache
        ttk.Checkbutton(names, text='Herstellername' if de else 'Vendor name', variable=self.filename_vendor_var).grid(row=1, column=0, columnspan=2, sticky='w', pady=(8, 0))
        ttk.Entry(names, textvariable=self.filename_separator_var, width=4, justify='center').grid(row=1, column=2, sticky='w', padx=(6, 12), pady=(8, 0))
        ttk.Checkbutton(names, text='Sensorname' if de else 'Sensor name', variable=self.filename_sensor_var).grid(row=1, column=3, sticky='w', pady=(8, 0))
        ttk.Entry(names, textvariable=self.filename_separator_lang_var, width=4, justify='center').grid(row=1, column=4, sticky='w', padx=(6, 12), pady=(8, 0))
        ttk.Checkbutton(names, text='Sprache' if de else 'Language', variable=self.filename_language_var).grid(row=1, column=5, sticky='w', pady=(8, 0))
        ttk.Label(names, text=('Die Felder zwischen den Häkchen sind die Trennzeichen. Erlaubt: A–Z, 0–9, _ (max. 3), leer = ohne.'
                               if de else 'The fields between the checkboxes are the separators. Allowed: A–Z, 0–9, _ (max. 3), empty = none.'),
                  style='Hint.TLabel', wraplength=wraplength).grid(row=2, column=0, columnspan=6, sticky='w', pady=(6, 0))
        example_var = tk.StringVar()
        ttk.Label(names, textvariable=example_var, foreground=IFM['accent_lt']).grid(row=3, column=0, columnspan=6, sticky='w', pady=(4, 0))

        def refresh_example(*_args):
            for var in (self.filename_separator_var, self.filename_separator_lang_var):
                cleaned = self._clean_name_separator(var.get())
                if cleaned != var.get():
                    var.set(cleaned)
                    return
            # Ohne geladenes Geraet: VVB001 mit 20 Byte; bei fester Laenge kurz, damit jede Laenge ein Beispiel ergibt
            layout = self.layout_in or TelegramLayout('IN', 8 if self.pqi_input_mode_var.get() == 'fixed' else 160)
            with_pqi = self.pqi_export_mode_var.get() != 'without'
            saved_info, saved_lang = self.device_info, self.current_language_code
            if not self.device_info:
                self.device_info = dict(device_name='VVB001', vendor_name_raw='ifm electronic gmbh')
                self.current_language_code = saved_lang or 'en'
            try:
                example = ('Beispiel: ' if de else 'Example: ') + self._build_export_basename(layout, with_pqi) + '.udt'
            except ValueError as exc:       # V3.5: gewaehltes Submodul zu klein / Laenge ungueltig
                example = str(exc)
            finally:
                self.device_info, self.current_language_code = saved_info, saved_lang
            example_var.set(example)

        traces = []
        for var in (self.filename_prefix_var, self.filename_separator_var, self.filename_separator_lang_var,
                    self.filename_vendor_var, self.filename_sensor_var, self.filename_language_var, self.pqi_export_mode_var,
                    self.pqi_input_mode_var, self.pqi_input_length_var):
            traces.append((var, var.trace_add('write', refresh_example)))
        refresh_choice()

        def cleanup():
            for var, trace_id in traces:
                try:
                    var.trace_remove('write', trace_id)
                except Exception:
                    pass
            traces.clear()

        return panel, cleanup

    def _snapshot_export_settings(self) -> dict:
        names = ('pqi_export_mode_var', 'pqi_format_var', 'multibit_byte_mode_var', 'filename_prefix_var',
                 'filename_separator_var', 'filename_separator_lang_var', 'filename_vendor_var',
                 'filename_sensor_var', 'filename_language_var', 'pqi_input_mode_var', 'pqi_input_length_var')
        snapshot = {n: getattr(self, n).get() for n in names}
        snapshot['pqi_submodule_choice'] = dict(self.pqi_submodule_choice)
        return snapshot

    def _restore_export_settings(self, snapshot: dict):
        for name, value in snapshot.items():
            if name == 'pqi_submodule_choice':
                self.pqi_submodule_choice = dict(value)
            else:
                getattr(self, name).set(value)

    def show_export_settings(self):
        de = self.current_ui_language == 'de'
        dialog = tk.Toplevel(self.root)
        dialog.title('UDT-Export-Einstellungen' if de else 'UDT export settings')
        dialog.transient(self.root)
        dialog.resizable(False, False)
        body = ttk.Frame(dialog, padding=14)
        body.grid(sticky='nsew')
        snapshot = self._snapshot_export_settings()
        panel, cleanup = self._build_export_settings_panel(body, wraplength=640)
        panel.grid(row=0, column=0, sticky='nsew')

        def close(save: bool):
            cleanup()
            if save:
                self._save_comment_config()
                self._update_export_settings_summary()
            else:
                self._restore_export_settings(snapshot)
            dialog.destroy()

        buttons = ttk.Frame(body)
        buttons.grid(row=1, column=0, sticky='e', pady=(12, 0))
        ttk.Button(buttons, text='Abbrechen' if de else 'Cancel', command=lambda: close(False)).grid(row=0, column=0, padx=(0, 6))
        ttk.Button(buttons, text='Speichern' if de else 'Save', command=lambda: close(True), style='Accent.TButton').grid(row=0, column=1)
        dialog.protocol('WM_DELETE_WINDOW', lambda: close(False))
        self._center_window(dialog)
        dialog.grab_set()

    # ------------------------------------------------------------ PQI-Position (V3.5)
    @classmethod
    def _parse_input_length(cls, value) -> int:
        """Eingangslaenge 1..PQI_INPUT_LENGTH_MAX, sonst 0 (ungueltig)."""
        text = str(value if value is not None else '').strip()
        return int(text) if re.fullmatch(r'[0-9]{1,3}', text) and 1 <= int(text) <= cls.PQI_INPUT_LENGTH_MAX else 0

    @staticmethod
    def _device_key(main_file) -> str:
        """Schluessel je Geraet: Dateiname der Haupt-XML (bleibt gleich, auch wenn ein ZIP erneut entpackt wird)."""
        return Path(str(main_file or '')).name.lower()

    def _pqi_byte_from_settings(self, used: int) -> int:
        """PQI-Byte fuer 'used' Byte Geraetedaten nach der Einstellung pqi_input_mode."""
        de = self.current_ui_language == 'de'
        mode = self.pqi_input_mode_var.get()
        if mode == 'fixed':
            length = self._parse_input_length(self.pqi_input_length_var.get())
            if not length:
                raise ValueError(f'Eingangslänge des Submoduls ungültig (1–{self.PQI_INPUT_LENGTH_MAX} Byte).' if de else
                                 f'Invalid submodule input length (1–{self.PQI_INPUT_LENGTH_MAX} bytes).')
            if length < used:
                raise ValueError(f'Submodul mit {length} Byte Eingang ist zu klein: Das Gerät liefert {used} Byte.' if de else
                                 f'Submodule with {length} input bytes is too small: the device provides {used} bytes.')
            return length
        if mode == 'auto':
            return next((n for n in self.SUBMODULE_INPUT_LENGTHS if n >= used), used)
        return used

    def _pqi_byte_no(self, layout) -> int:
        """Byteposition des PQI im Eingangsabbild. Einzige Quelle fuer UDT, Dateiname und STEP 7 Symbole."""
        used = (layout.total_bits + 7) // 8
        choice = self.pqi_submodule_choice.get(self._device_key(self.device_info.get('file_path')))
        if not choice:
            return self._pqi_byte_from_settings(used)
        if choice['pqi_byte'] < used:
            raise ValueError(f'Submodul „{choice["submodule"]}“ ist zu klein: Das Gerät liefert {used} Byte.'
                             if self.current_ui_language == 'de' else
                             f'Submodule "{choice["submodule"]}" is too small: the device provides {used} bytes.')
        return choice['pqi_byte']

    def _pqi_check_hint(self) -> str:
        return ('⚠ PQI-Position unbedingt prüfen: PQI ist das letzte Eingangsbyte des Submoduls, das im TIA Portal angelegt ist. '
                'Die Gerätedaten stehen vorne, leere Bytes dahinter. Lage des PQI-Bytes vor der Inbetriebnahme in der Beobachtungstabelle kontrollieren.'
                if self.current_ui_language == 'de' else
                '⚠ Always verify the PQI position: PQI is the last input byte of the submodule configured in TIA Portal. '
                'The device data come first, followed by empty bytes. Check the position of the PQI byte in a watch table before commissioning.')

    def _pqi_export_info(self) -> str:
        """Eine Zeile zum geladenen Geraet fuer die Exportmeldung, '' ohne PQI-Export."""
        if not self.layout_in or self.pqi_export_mode_var.get() == 'without':
            return ''
        byte_no = self._pqi_byte_no(self.layout_in)
        used = (self.layout_in.total_bits + 7) // 8
        choice = self.pqi_submodule_choice.get(self._device_key(self.device_info.get('file_path')))
        source = f', {choice["master"]}: {choice["submodule"]}' if choice else ''
        name = self.device_info.get('device_name', '')
        empty = byte_no - used
        return (f'{name}: Gerätedaten {used} Byte, {empty or "keine"} leere Bytes, PQI = Byte {byte_no}{source}' if self.current_ui_language == 'de' else
                f'{name}: device data {used} bytes, {empty or "no"} empty bytes, PQI = byte {byte_no}{source}')

    def _pqi_message(self, infos) -> str:
        """Pruefhinweis mit PQI-Positionen fuer Exportmeldungen."""
        infos = list(dict.fromkeys(i for i in infos if i))
        if not infos:
            return ''
        shown = infos[:15] + ([f'… (+{len(infos) - 15})'] if len(infos) > 15 else [])
        return '\n\n' + self._pqi_check_hint() + '\n' + '\n'.join(shown)

    def _pqi_table_devices(self, devices=None) -> List[dict]:
        """Geraete fuer die Master-/Submodul-Tabelle: ZIP-Pakete oder das geladene Geraet."""
        if devices is not None:
            return devices
        if not self.layout_in and not self.layout_out:
            return []
        info = self.device_info
        return [{'main': info.get('file_path', ''), 'vendor': info.get('vendor_name_raw') or info.get('vendor', ''),
                 'product': info.get('product_name') or info.get('device_name', ''),
                 'in_bits': self.layout_in.total_bits if self.layout_in else 0,
                 'out_bits': self.layout_out.total_bits if self.layout_out else 0}]

    def _add_gsdml_files(self, paths) -> List[str]:
        """Liest GSDML-Dateien in den Katalog (gleiche Serie wird ersetzt). Rueckgabe: Fehlermeldungen."""
        errors = []
        for path in paths:
            try:
                for entry in load_gsdml_file(path):
                    self.gsdml_catalog[entry['family']] = entry
                self.gsdml_loaded_paths.add(str(path))
            except Exception as exc:
                message = str(exc)
                errors.append(message if Path(path).name in message else f'{Path(path).name}: {message}')
        return errors

    def _gsdml_masters(self) -> Dict[str, List[dict]]:
        """Auswahltext 'Serie – Master' -> Submodule."""
        result = {}
        for family in sorted(self.gsdml_catalog):
            for master, submodules in sorted(self.gsdml_catalog[family]['masters'].items()):
                result[master if master == family else f'{family} – {master}'] = submodules
        return result

    @staticmethod
    def _matching_submodules(submodules, in_bytes: int, out_bytes: int) -> List[dict]:
        """Submodule, in die das Geraet passt; das kleinste steht vorn."""
        return [x for x in submodules if x['input'] >= in_bytes and x['output'] >= out_bytes]

    def show_pqi_master_table(self, devices: List[dict], on_close=None):
        """Tabelle Geraet x IO-Link Master x Submodul (GSDML). Auswahl gilt fuer die Sitzung und hat Vorrang."""
        de = self.current_ui_language == 'de'
        if not devices:
            _mb.showwarning(self.tr('msg_title_notice'), self.tr('msg_load_iodd_first'))
            return
        # gemerkte GSDML-Dateien einmal je Sitzung laden; fehlende/geaenderte Dateien stillschweigend auslassen
        self._add_gsdml_files([f for f in self.comment_config.get('gsdml_files', [])
                               if f not in self.gsdml_loaded_paths and Path(f).is_file()])
        no_master = '– Einstellung verwenden –' if de else '– use setting –'
        no_match = 'kein passendes Submodul' if de else 'no matching submodule'
        dialog = tk.Toplevel(self.root)
        dialog.title('PQI-Position: IO-Link Master und Submodul je Gerät' if de else 'PQI position: IO-Link master and submodule per device')
        dialog.transient(self.root)
        dialog.columnconfigure(0, weight=1)
        dialog.rowconfigure(2, weight=1)
        ttk.Label(dialog, style='Hint.TLabel', wraplength=980, justify='left',
                  text=('GSDML der IO-Link Master importieren (XML oder ZIP), dann je Gerät Master und das im TIA Portal angelegte Submodul wählen. '
                        'Angeboten werden nur Submodule mit PQI, in die das Gerät passt; vorgewählt ist das kleinste.' if de else
                        'Import the GSDML of the IO-Link masters (XML or ZIP), then select the master and the submodule configured in TIA Portal '
                        'per device. Only submodules with PQI that fit the device are offered; the smallest one is preselected.')).grid(
            row=0, column=0, sticky='w', padx=12, pady=(12, 6))

        toolbar = ttk.Frame(dialog)
        toolbar.grid(row=1, column=0, sticky='ew', padx=12)
        toolbar.columnconfigure(3, weight=1)
        loaded_var, all_var = tk.StringVar(), tk.StringVar(value=no_master)
        rows = []

        def fill_submodules(row, keep=''):
            submodules = self._gsdml_masters().get(row['master_var'].get())
            if submodules is None:
                row['options'] = {}
                row['submodule_var'].set('')
            else:
                row['options'] = {x['name']: x for x in self._matching_submodules(submodules, row['in_bytes'], row['out_bytes'])}
                names = list(row['options'])
                row['submodule_var'].set(keep if keep in row['options'] else (names[0] if names else no_match))
            row['submodule_box'].configure(values=list(row['options']), state='readonly' if row['options'] else 'disabled')
            refresh_info(row)

        def refresh_info(row):
            option = row['options'].get(row['submodule_var'].get())
            try:
                byte_no = option['pqi_byte'] if option else self._pqi_byte_from_settings(row['in_bytes'])
            except ValueError as exc:
                row['info_var'].set(str(exc))
                return
            if not option and row['master_var'].get() != no_master:
                row['info_var'].set('–')
                return
            empty = byte_no - row['in_bytes']
            row['info_var'].set(f'Byte {byte_no}' + ((f' ({empty} leer)' if de else f' ({empty} empty)') if empty else ''))

        def refresh_masters():
            labels = [no_master] + list(self._gsdml_masters())
            all_box.configure(values=labels)
            for row in rows:
                row['master_box'].configure(values=labels)
                fill_submodules(row, row['submodule_var'].get())
            loaded_var.set((('Geladen: ' if de else 'Loaded: ') + ', '.join(sorted(self.gsdml_catalog))) if self.gsdml_catalog else
                           ('Noch keine GSDML geladen.' if de else 'No GSDML loaded yet.'))

        def import_gsdml():
            paths = filedialog.askopenfilenames(
                parent=self.root, title='GSDML der IO-Link Master auswählen' if de else 'Select GSDML of the IO-Link masters',
                filetypes=[('GSDML XML / ZIP', '*.xml *.zip'), ('All files', '*.*')], initialdir=self.downloads_path)
            if not paths:
                return
            errors = self._add_gsdml_files(paths)
            loaded = [str(x) for x in paths if str(x) in self.gsdml_loaded_paths]
            if loaded:
                known = [f for f in self.comment_config.get('gsdml_files', []) if f not in loaded]
                self.comment_config['gsdml_files'] = known + loaded
                self._write_comment_config()
            refresh_masters()
            if errors:
                _mb.showerror(self.tr('msg_title_error'), '\n'.join(errors))

        def set_all(_event=None):
            for row in rows:
                row['master_var'].set(all_var.get())
                fill_submodules(row)

        import_button = ttk.Button(toolbar, text='GSDML importieren …' if de else 'Import GSDML …', command=import_gsdml,
                                   style='AccentOutline.TButton')
        import_button.grid(row=0, column=0, sticky='w')
        ttk.Label(toolbar, text='Master für alle Geräte:' if de else 'Master for all devices:').grid(row=0, column=1, padx=(20, 6))
        all_box = ttk.Combobox(toolbar, textvariable=all_var, state='readonly', width=28)
        all_box.grid(row=0, column=2, sticky='w')
        all_box.bind('<<ComboboxSelected>>', set_all)
        ttk.Label(toolbar, textvariable=loaded_var, style='Dim.TLabel').grid(row=0, column=3, sticky='w', padx=(20, 0))

        holder = ttk.Frame(dialog)
        holder.grid(row=2, column=0, sticky='nsew', padx=12, pady=8)
        holder.rowconfigure(0, weight=1)
        holder.columnconfigure(0, weight=1)
        canvas = tk.Canvas(holder, background=IFM['bg'], highlightthickness=0)
        scrollbar = ttk.Scrollbar(holder, orient='vertical', command=canvas.yview)
        table = ttk.Frame(canvas)
        table.bind('<Configure>', lambda _e: canvas.configure(scrollregion=canvas.bbox('all')))
        canvas.create_window((0, 0), window=table, anchor='nw')
        canvas.configure(yscrollcommand=scrollbar.set)
        canvas.grid(row=0, column=0, sticky='nsew')
        scrollbar.grid(row=0, column=1, sticky='ns')
        headers = (('Hersteller', 'Produkt', 'IN Byte', 'OUT Byte', 'Serie – IO-Link Master', 'Submodul (TIA Portal)', 'PQI-Position') if de else
                   ('Vendor', 'Product', 'IN bytes', 'OUT bytes', 'Series – IO-Link master', 'Submodule (TIA Portal)', 'PQI position'))
        for col, text in enumerate(headers):
            ttk.Label(table, text=text, style='Dim.TLabel').grid(row=0, column=col, sticky='w', padx=6)
        for line, device in enumerate(devices, start=1):
            in_bytes, out_bytes = (int(device.get('in_bits') or 0) + 7) // 8, (int(device.get('out_bits') or 0) + 7) // 8
            for col, (value, width) in enumerate(((device.get('vendor', '–'), 20), (device.get('product', '–'), 34), (in_bytes, 7), (out_bytes, 8))):
                ttk.Label(table, text=str(value)[:width], width=width).grid(row=line, column=col, sticky='w', padx=6, pady=2)
            if not in_bytes:
                ttk.Label(table, text='keine Eingangsdaten, kein PQI im UDT' if de else 'no input data, no PQI in the UDT',
                          style='Dim.TLabel').grid(row=line, column=4, columnspan=3, sticky='w', padx=6)
                continue
            key = self._device_key(device.get('main'))
            saved = self.pqi_submodule_choice.get(key, {})
            row = {'key': key, 'product': device.get('product', ''), 'in_bytes': in_bytes, 'out_bytes': out_bytes, 'options': {},
                   'master_var': tk.StringVar(value=saved.get('master', no_master)),
                   'submodule_var': tk.StringVar(value=saved.get('submodule', '')), 'info_var': tk.StringVar()}
            row['master_box'] = ttk.Combobox(table, textvariable=row['master_var'], state='readonly', width=26)
            row['master_box'].grid(row=line, column=4, sticky='w', padx=6, pady=2)
            row['master_box'].bind('<<ComboboxSelected>>', lambda _e, r=row: fill_submodules(r))
            row['submodule_box'] = ttk.Combobox(table, textvariable=row['submodule_var'], state='readonly', width=32)
            row['submodule_box'].grid(row=line, column=5, sticky='w', padx=6, pady=2)
            row['submodule_box'].bind('<<ComboboxSelected>>', lambda _e, r=row: refresh_info(r))
            ttk.Label(table, textvariable=row['info_var'], width=20).grid(row=line, column=6, sticky='w', padx=6)
            rows.append(row)
        refresh_masters()

        ttk.Label(dialog, text=self._pqi_check_hint(), style='Warn.TLabel', wraplength=980, justify='left').grid(
            row=3, column=0, sticky='w', padx=12, pady=(0, 8))

        def close():
            dialog.destroy()
            if on_close:
                on_close()

        def apply():
            missing = [r['product'] for r in rows if r['master_var'].get() != no_master and r['submodule_var'].get() not in r['options']]
            if missing:
                _mb.showerror(self.tr('msg_title_error'),
                              ('Kein passendes Submodul gewählt für:\n' if de else 'No matching submodule selected for:\n') + '\n'.join(missing))
                return
            for r in rows:
                option = r['options'].get(r['submodule_var'].get())
                if option:
                    self.pqi_submodule_choice[r['key']] = {'master': r['master_var'].get(), 'submodule': option['name'],
                                                           'pqi_byte': option['pqi_byte']}
                else:
                    self.pqi_submodule_choice.pop(r['key'], None)
            close()

        footer = ttk.Frame(dialog)
        footer.grid(row=4, column=0, sticky='e', padx=12, pady=(0, 12))
        ttk.Button(footer, text='Abbrechen' if de else 'Cancel', command=close).grid(row=0, column=0, padx=(0, 6))
        ttk.Button(footer, text='Übernehmen' if de else 'Apply', command=apply, style='Accent.TButton').grid(row=0, column=1)
        dialog.protocol('WM_DELETE_WINDOW', close)
        screen_w, screen_h = int(dialog.winfo_screenwidth()), int(dialog.winfo_screenheight())
        self._center_window(dialog, min(screen_w - 80, 1180), min(screen_h - 80, 290 + 32 * min(len(devices), 14)))
        dialog.grab_set()

    # ------------------------------------------------------------ Namen
    def _vendor_short_name(self, value: str = '') -> str:
        value = (value or self.device_info.get('vendor_name_raw') or self.device_info.get('vendor') or '').strip()
        match = re.search(r'(?i)(?:https?://)?(?:www\.)?([a-z0-9-]+)\.[a-z]{2,}(?:[/\s]|$)', value)
        if match:
            value = match.group(1)
        value = re.sub(r'(?i)\b(electronic|electronics|automation|corporation|corp|company|gmbh|ag|se|kg|mbh|ltd|limited|inc|co)\b\.?', ' ', value)
        words = self._split_identifier_words(value)
        return ''.join(w if (w.isupper() and len(w) <= 5) else w.capitalize() for w in words)

    def _name_component_preserve_codes(self, value: str) -> str:
        words = self._split_identifier_words(value)
        return ''.join(w.upper() if any(c.isdigit() for c in w) else (w if w.isupper() and len(w) <= 5 else w.capitalize())
                       for w in words)

    @staticmethod
    def _clean_name_separator(value) -> str:
        """Trennzeichen fuer Datei-/Typnamen: nur A-Z, a-z, 0-9 und _, max. 3 Zeichen (TIA-Bezeichner). Leer ist erlaubt."""
        return re.sub(r'[^A-Za-z0-9_]', '', str(value if value is not None else '_'))[:3]

    def _build_export_basename(self, layout, with_pqi: bool) -> str:
        """<Praefix>[Hersteller]<Sep1>[Sensor]PdIn|PdOut[_<n>I+PQI]<Sep2>[Sprache].
        Sep1 (Hersteller|Sensor) und Sep2 (Sensor|Sprache) sind getrennt einstellbar, Standard jeweils _."""
        sep_vendor = self._clean_name_separator(self.filename_separator_var.get())
        sep_lang = self._clean_name_separator(self.filename_separator_lang_var.get())
        name = self.filename_prefix_var.get().strip() or self.DEFAULT_PREFIX
        if self.filename_vendor_var.get():
            vendor = self._vendor_short_name()
            if vendor:
                name += vendor + sep_vendor
        if self.filename_sensor_var.get():
            name += self._name_component_preserve_codes(self.device_info.get('device_name', 'Device'))
        name += 'PdIn' if layout.direction == 'IN' else 'PdOut'
        language = ''
        if self.filename_language_var.get() and self.current_language_code:
            language = sep_lang + self.current_language_code
        if with_pqi and layout.direction == 'IN':
            # V3.5: Eingangslaenge des Submoduls + PQI wie in den Submodul-Namen im TIA Portal, z. B. _24I+PQI
            return f"{self._sanitize_identifier(name)}_{self._pqi_byte_no(layout)}I+PQI{re.sub(r'[^A-Za-z0-9]', '_', language)}"
        return self._sanitize_identifier(name + language)

    # ------------------------------------------------------------ Mehrbit-Felder
    def _affected_multibit_bytes(self, layout) -> set:
        """Bytes, die ein zusammenhaengendes Feld mit 2..7 Bits beruehren. Einzelne BOOLs loesen nichts aus."""
        affected = set()
        for field_info in layout.fields:
            if 2 <= field_info.bit_length <= 7 and field_info.logical_positions:
                affected.update(p // 8 for p in field_info.logical_positions)
        return affected

    def _byte_layout_comment(self, layout, byte_no: int) -> str:
        de = self._export_lang() == 'de'
        chunks = []
        for bit in range(8):
            udt_pos = byte_no * 8 + bit
            owners = []
            for field_info in layout.fields:
                if udt_pos in field_info.mirrored_positions:
                    idx = field_info.mirrored_positions.index(udt_pos)
                    label = field_info.name
                    if field_info.bit_length > 1:
                        label += f' Bit {field_info.bit_length - 1 - idx}'
                    owners.append(label)
            chunks.append(f'Bit {bit}: ' + (', '.join(owners) if owners else ('Nicht verwendet' if de else 'Not used')))
        values = [f.value_list_text for f in layout.fields
                  if 2 <= f.bit_length <= 7 and byte_no in {p // 8 for p in f.logical_positions}
                  and f.value_list_text not in ('', 'N/A')]
        text = ' | '.join(chunks)
        if values:
            text += ' | Values: ' + ' ; '.join(v.replace(' | ', ' ; ') for v in values)
        return text

    # ------------------------------------------------------------ ZIP / Bulk
    def _discover_zip_package(self, zip_path: Path) -> dict:
        target = self.cache_dir / f'{zip_path.stem}_{int(time.time() * 1000)}'
        target.mkdir(parents=True, exist_ok=True)
        with zipfile.ZipFile(zip_path, 'r') as zf:
            base = target.resolve()
            for member in zf.infolist():
                dest = (base / member.filename).resolve()
                if not dest.is_relative_to(base):
                    raise ValueError('ZIP enthaelt einen unzulaessigen Pfad / Unsafe ZIP path.')
            zf.extractall(target)
        xml_files = self._find_xml_files(target)
        main_file, _ = self.determine_main_and_translation(xml_files)
        if not main_file:
            raise ValueError(f'Keine Haupt-IODD in {zip_path.name} / No main IODD in {zip_path.name}')
        languages = {'en': ''}
        for xml_file in xml_files:
            code = self._extract_language_code(xml_file)
            if code and xml_file != main_file:
                languages.setdefault(code, xml_file)
        for code in self._detect_embedded_languages_for_file(main_file):
            languages.setdefault(code, '')
        package = {'zip': str(zip_path), 'main': main_file, 'languages': languages}
        package.update(self._package_identity(main_file))
        return package

    def _package_identity(self, main_file: str) -> dict:
        """Hersteller, Produkt und IO-Link-Revision aus der Haupt-IODD, ohne den GUI-Zustand zu veraendern."""
        saved = (self.iodd_ns, self.translation_map, getattr(self, 'use_embedded_language_texts', False))
        try:
            root = ET.parse(main_file).getroot()
            self.iodd_ns = self._detect_iodd_namespace(root)
            self.translation_map = {}
            self.use_embedded_language_texts = True
            texts = self._get_embedded_language_texts(root, 'en')
            info = self._resolve_device_info_from_root(root, texts, main_file)
            comm = root.find('.//iodd:CommNetworkProfile', self.iodd_ns)
            revision = (comm.get('iolinkRevision') if comm is not None else '') or ''
            if not revision:
                profile_rev = root.find('.//iodd:ProfileHeader/iodd:ProfileRevision', self.iodd_ns)
                revision = (profile_rev.text or '').strip() if profile_rev is not None else ''
            vendor = info.get('vendor_name_raw') or info.get('vendor') or ''
            product = info.get('product_name') if info.get('product_name') not in ('', 'N/A') else info.get('device_name', '')
            bits = {tag: max([int(e.get('bitLength') or 0) for e in root.findall(f'.//iodd:{tag}', self.iodd_ns)] or [0])
                    for tag in ('ProcessDataIn', 'ProcessDataOut')}
            return {'vendor': vendor or '–', 'product': product or Path(main_file).stem, 'revision': revision.lstrip('Vv') or '–',
                    'in_bits': bits['ProcessDataIn'], 'out_bits': bits['ProcessDataOut']}
        except Exception:
            return {'vendor': '–', 'product': Path(main_file).stem, 'revision': '–', 'in_bits': 0, 'out_bits': 0}
        finally:
            self.iodd_ns, self.translation_map, self.use_embedded_language_texts = saved

    def _select_bulk_languages(self, packages: list):
        """Matrix Geraet x Sprache. Rueckgabe: (Aktion, [(paket, sprache), ...]); Aktion 'export' oder '' (Abbruch)."""
        de = self.current_ui_language == 'de'
        result = {'action': '', 'choices': []}
        dialog = tk.Toplevel(self.root)
        dialog.title('IODD-Pakete und Sprachen' if de else 'IODD packages and languages')
        dialog.transient(self.root)
        dialog.columnconfigure(0, weight=1)
        dialog.rowconfigure(2, weight=1)
        snapshot = self._snapshot_export_settings()
        all_codes = sorted({c for p in packages for c in p['languages']}, key=lambda c: (c != 'en', c))
        ttk.Label(dialog, text=(f'{len(packages)} IODD(s) erkannt. EN = Haupt-XML, weitere Sprachen über den Dateisuffix (z. B. -de.xml). '
                                'Sprach-Schaltflächen schalten die ganze Spalte um. ZIP-Name als Tooltip. Einstellungen unten gelten für alle.'
                                if de else f'{len(packages)} IODD(s) detected. EN = main XML, other languages via file suffix (e.g. -de.xml). '
                                'Language buttons toggle the whole column. ZIP name as tooltip. Settings below apply to all.'),
                  style='Hint.TLabel', wraplength=960, justify='left').grid(row=0, column=0, sticky='w', padx=12, pady=(12, 6))

        toolbar = ttk.Frame(dialog)
        toolbar.grid(row=1, column=0, sticky='w', padx=12)
        rows = []
        per_row = 14

        def update_count(*_args):
            count = sum(var.get() for _pkg, variables in rows for var in variables.values())
            count_var.set((f'{count} Kombination(en) ausgewählt' if de else f'{count} combination(s) selected'))
            export_button.configure(state='normal' if count else 'disabled')
            s7_button.configure(state='normal' if count else 'disabled')

        def toggle_language(code):
            targets = [v[code] for _p, v in rows if code in v]
            state = not all(t.get() for t in targets)
            for t in targets:
                t.set(state)

        def set_everything(state):
            for _p, variables in rows:
                for var in variables.values():
                    var.set(state)

        for index, code in enumerate(all_codes):
            lang_button = ttk.Button(toolbar, text=code.upper(), width=5, command=lambda c=code: toggle_language(c))
            lang_button.grid(row=index // per_row, column=index % per_row, padx=(0, 4), pady=2)
            _ToolTip(lang_button, (f'Sprache {code.upper()} für alle IODDs an-/abwählen' if de else
                                   f'Select/deselect language {code.upper()} for all IODDs'))
        extra_row = (len(all_codes) - 1) // per_row if all_codes else 0
        extra_col = len(all_codes) % per_row if len(all_codes) % per_row else per_row
        all_button = ttk.Button(toolbar, text='Alles' if de else 'All', width=7, command=lambda: set_everything(True))
        all_button.grid(row=extra_row, column=extra_col, padx=(16, 4), pady=2)
        _ToolTip(all_button, 'Alle Geräte in allen Sprachen auswählen' if de else 'Select all devices in all languages')
        none_button = ttk.Button(toolbar, text='Nichts' if de else 'None', width=7, command=lambda: set_everything(False))
        none_button.grid(row=extra_row, column=extra_col + 1, pady=2)
        _ToolTip(none_button, 'Auswahl leeren' if de else 'Clear selection')

        holder = ttk.Frame(dialog)
        holder.grid(row=2, column=0, sticky='nsew', padx=12, pady=8)
        holder.rowconfigure(0, weight=1)
        holder.columnconfigure(0, weight=1)
        canvas = tk.Canvas(holder, background=IFM['bg'], highlightthickness=0)
        scrollbar = ttk.Scrollbar(holder, orient='vertical', command=canvas.yview)
        table = ttk.Frame(canvas)
        table.bind('<Configure>', lambda _e: canvas.configure(scrollregion=canvas.bbox('all')))
        canvas.create_window((0, 0), window=table, anchor='nw')
        canvas.configure(yscrollcommand=scrollbar.set)
        canvas.grid(row=0, column=0, sticky='nsew')
        scrollbar.grid(row=0, column=1, sticky='ns')

        headers = ('Hersteller', 'Produkt', 'IO-Link') if de else ('Vendor', 'Product', 'IO-Link')
        for col, text in enumerate(headers):
            ttk.Label(table, text=text, style='Dim.TLabel').grid(row=0, column=col, sticky='w', padx=6)
        first_lang_col = len(headers)
        for col, code in enumerate(all_codes, start=first_lang_col):
            ttk.Label(table, text=code.upper(), style='Dim.TLabel').grid(row=0, column=col, padx=4)
        vendor_chars = min(28, max([10] + [len(str(p.get('vendor', ''))) for p in packages]))
        product_chars = min(34, max([10] + [len(str(p.get('product', ''))) for p in packages]))
        for row, pkg in enumerate(packages, start=1):
            cells = (pkg.get('vendor', '–'), pkg.get('product', Path(pkg['zip']).stem), pkg.get('revision', '–'))
            for col, (value, width) in enumerate(zip(cells, (vendor_chars, product_chars, 7))):
                label = ttk.Label(table, text=str(value)[:width], width=width)
                label.grid(row=row, column=col, sticky='w', padx=6, pady=2)
                _ToolTip(label, Path(pkg['zip']).name)
            variables = {}
            for col, code in enumerate(all_codes, start=first_lang_col):
                if code in pkg['languages']:
                    var = tk.BooleanVar(value=(code == 'en'))
                    var.trace_add('write', update_count)
                    variables[code] = var
                    ttk.Checkbutton(table, variable=var).grid(row=row, column=col, padx=4)
                else:
                    ttk.Label(table, text='–', style='Dim.TLabel').grid(row=row, column=col, padx=4)
            rows.append((pkg, variables))

        # V2.7: alle Export-Einstellungen direkt im Bulk-Fenster (schnellster Workflow)
        settings_holder = ttk.Frame(dialog)
        settings_holder.grid(row=3, column=0, sticky='ew', padx=12, pady=(0, 8))
        settings_holder.columnconfigure(0, weight=1)
        settings_panel, settings_cleanup = self._build_export_settings_panel(settings_holder, wraplength=820, devices=packages)
        settings_panel.grid(row=0, column=0, sticky='ew')

        footer = ttk.Frame(dialog)
        footer.grid(row=4, column=0, sticky='ew', padx=12, pady=(0, 12))
        footer.columnconfigure(0, weight=1)
        count_var = tk.StringVar()
        ttk.Label(footer, textvariable=count_var, style='Dim.TLabel').grid(row=0, column=0, sticky='w')

        def finish(action):
            settings_cleanup()
            if action in ('export', 's7'):
                result['action'] = action
                result['choices'] = [(pkg, code) for pkg, variables in rows for code, var in variables.items() if var.get()]
                self._save_comment_config()
                self._update_export_settings_summary()
            else:
                self._restore_export_settings(snapshot)
            dialog.destroy()

        ttk.Button(footer, text='Abbrechen' if de else 'Cancel', command=lambda: finish('')).grid(row=0, column=1, padx=(0, 6))
        # V3.4: eigener Button fuer die STEP 7 Symboltabelle (Excel + SDF) der ausgewaehlten Kombinationen
        s7_button = ttk.Button(footer, text=('STEP 7 Symbole exportieren (SIMATIC Manager)' if de else
                                             'Export STEP 7 symbols (SIMATIC Manager)'),
                               command=lambda: finish('s7'), style='AccentOutline.TButton')
        s7_button.grid(row=0, column=2, padx=(0, 6))
        _ToolTip(s7_button, ('Je ausgewählter Kombination Excel + SDF für die Symboltabelle von SIMATIC Manager V5.7. '
                             'Mnemonik nach gewählter Sprache: DE = E/A, sonst I/Q. Startadresse 0, in der Excel über '
                             'B1 (Eingänge) und B2 (Ausgänge) änderbar. Es werden keine UDTs erzeugt.' if de else
                             'Excel + SDF for the SIMATIC Manager V5.7 symbol table per selected combination. '
                             'Mnemonics by selected language: DE = E/A, otherwise I/Q. Start address 0, adjustable in '
                             'the Excel file via B1 (inputs) and B2 (outputs). No UDTs are created.'))
        export_button = ttk.Button(footer, text='Ausgewählte UDTs exportieren' if de else 'Export selected UDTs',
                                   command=lambda: finish('export'), style='Accent.TButton')
        export_button.grid(row=0, column=3)
        _ToolTip(export_button, ('UDT-Dateien (.udt) für TIA Portal je ausgewählter Kombination, mit den Einstellungen oben.'
                                 if de else 'UDT files (.udt) for TIA Portal per selected combination, using the settings above.'))
        update_count()
        dialog.protocol('WM_DELETE_WINDOW', lambda: finish(''))

        # Breite aus Inhalt: Textspalten (~8 px/Zeichen) + 44 px je Sprache, begrenzt auf den Bildschirm
        text_px = (vendor_chars + product_chars + 7) * 8 + 60
        lang_px = 44 * len(all_codes)
        toolbar_px = 62 * min(len(all_codes), per_row) + 190
        screen_w, screen_h = int(dialog.winfo_screenwidth()), int(dialog.winfo_screenheight())
        width = min(screen_w - 80, max(1000, text_px + lang_px + 40, toolbar_px))
        table_px = min(30 * len(packages), 30 * 12)  # max. 12 Zeilen sichtbar, Rest scrollt
        height = min(screen_h - 80, 760 + table_px + 34 * extra_row)
        self._center_window(dialog, width, height)
        dialog.grab_set()
        self.root.wait_window(dialog)
        return result['action'], result['choices']

    def _load_package_language(self, pkg: dict, code: str):
        translation = pkg['languages'].get(code, '')
        self.browser_main_iodd_path = pkg['main']
        self.iodd_file_path.set(pkg['main'])
        self.translation_file_path.set(translation)
        self.current_language_code = code
        self.available_language_files = dict(pkg['languages'])
        self.language_combo['values'] = sorted(pkg['languages'])
        self.language_var.set(code)
        self.translation_map = self.load_translations(translation) if translation else {}
        self.use_embedded_language_texts = not bool(translation)
        self.parse_iodd_file(pkg['main'])

    def _refresh_views(self):
        self.update_device_info()
        self.update_tables()
        self.update_maps()
        self.update_collisions()

    def _handle_zip_files(self, paths):
        packages, errors = [], []
        for path in paths:
            try:
                packages.append(self._discover_zip_package(Path(path)))
            except ValueError:
                if len(paths) == 1:
                    raise
                errors.append(f'{Path(path).name}: ungültiges Paket / invalid package')
            except Exception as exc:
                errors.append(f'{Path(path).name}: {exc}')
        if not packages:
            if errors:
                _mb.showerror(self.tr('msg_title_error'), '\n'.join(errors))
            return
        action, choices = self._select_bulk_languages(packages)
        if not choices:
            return
        results, created, pqi_infos = [], [], []
        used_names = set()
        with_s7 = action == 's7'
        for pkg, code in choices:
            entry = {'vendor': pkg.get('vendor', '–'), 'product': pkg.get('product', Path(pkg['zip']).stem),
                     'revision': pkg.get('revision', '–'), 'language': code, 'files': [], 'error': ''}
            try:
                self._load_package_language(pkg, code)
                if with_s7:
                    # Mnemonik nach gewaehlter Sprache: DE -> E/A, sonst I/Q
                    entry['files'] = self.export_s7_symbols(0, 0, 'de' if code == 'de' else 'en', '',
                                                            used_file_names=used_names)
                else:
                    entry['files'] = self._export_udt_files(used_file_names=used_names)
                created.extend(entry['files'])
                pqi_infos.append(self._pqi_export_info())
            except Exception as exc:
                entry['error'] = str(exc)
                errors.append(f'{entry["product"]} [{code}]: {exc}')
            results.append(entry)
        if len(choices) == 1 and not errors:
            # Einzelnes Geraet: nach dem Export bleibt es mit allen Detail-Tabs in der GUI geladen
            self._refresh_views()
        else:
            self._show_bulk_result(results)
        if with_s7:
            summary = (f'{len(created)} STEP 7 Symboldatei(en) erzeugt:' if self.current_ui_language == 'de' else
                       f'{len(created)} STEP 7 symbol file(s) created:')
        else:
            summary = (f'{len(created)} UDT-Datei(en) erzeugt:' if self.current_ui_language == 'de' else f'{len(created)} UDT file(s) created:')
        text = summary + '\n' + '\n'.join(created)
        if errors:
            text += '\n\n' + ('Fehler:' if self.current_ui_language == 'de' else 'Errors:') + '\n' + '\n'.join(errors)
        self.status_var.set(summary.rstrip(':') + (f' – {len(errors)} Fehler' if errors else ''))
        _mb.showinfo('Bulk-Export', text + self._pqi_message(pqi_infos))

    def _show_bulk_result(self, results: list):
        """Nach einem Bulk-Export: Geraeteinfo zeigt alle verarbeiteten IODDs; Detail-Tabs werden geleert,
        da sie sonst nur das zuletzt verarbeitete Geraet zeigen wuerden."""
        de = self.current_ui_language == 'de'
        self.layout_in = self.layout_out = None
        self.device_info = {}
        self.iodd_file_path.set('')
        self.translation_file_path.set('')
        file_count = sum(len(r['files']) for r in results)
        error_count = sum(1 for r in results if r['error'])
        header = (f'Bulk-Export: {len(results)} Kombination(en), {file_count} Datei(en), {error_count} Fehler' if de else
                  f'Bulk export: {len(results)} combination(s), {file_count} file(s), {error_count} error(s)')
        lines = [header, '']
        lines.append(f"{'Hersteller' if de else 'Vendor':<22}{'Produkt' if de else 'Product':<26}{'Rev':<6}{'Spr.' if de else 'Lang':<6}"
                     + ('Ergebnis' if de else 'Result'))
        for r in results:
            outcome = ('FEHLER: ' if de else 'ERROR: ') + r['error'] if r['error'] else ', '.join(r['files'])
            lines.append(f"{str(r['vendor'])[:21]:<22}{str(r['product'])[:25]:<26}{str(r['revision'])[:5]:<6}{r['language']:<6}{outcome}")
        self.info_text.delete('1.0', tk.END)
        self.info_text.insert('1.0', '\n'.join(lines))
        hint = ('Bulk-Export – Detailansicht nicht verfügbar. Für die Detailansicht ein Paket mit genau einer Sprache exportieren.'
                if de else 'Bulk export – detail view not available. Export one package with exactly one language to see its details.')
        for tree in (self.in_tree, self.out_tree):
            for item in tree.get_children():
                tree.delete(item)
            tree.insert('', 'end', values=(hint,) + ('',) * 9)
        for widget in self.map_texts.values():
            widget.delete('1.0', tk.END)
            widget.insert('1.0', hint)
        for item in self.collision_tree.get_children():
            self.collision_tree.delete(item)

    # ------------------------------------------------------------ UDT-Dateien
    def _pqi_variants(self):
        mode = self.pqi_export_mode_var.get()
        return [False] if mode == 'without' else ([True] if mode == 'with' else [False, True])

    def _export_udt_files(self, used_file_names=None):
        """Schreibt alle UDT-Varianten des aktuell geladenen Geraets. Kollisionen innerhalb eines Laufs erhalten _2, _3 ..."""
        used_file_names = set() if used_file_names is None else used_file_names
        created = []
        for layout in (self.layout_in, self.layout_out):
            if layout is not None:
                self._validate_export_layout(layout)
        if self.layout_in is not None and True in self._pqi_variants():
            self._pqi_byte_no(self.layout_in)      # passt das Submodul? Vor dem ersten Schreiben pruefen
        previous = self.with_pqi_var.get()
        try:
            for layout in (self.layout_in, self.layout_out):
                if layout is None:
                    continue
                for with_pqi in (self._pqi_variants() if layout.direction == 'IN' else [False]):
                    self.with_pqi_var.set(with_pqi)
                    name = self._ensure_unique_identifier(self._build_export_basename(layout, with_pqi), used_file_names)
                    description = 'ProcessData IN Sensor -> Master' if layout.direction == 'IN' else 'ProcessData OUT Master -> Sensor'
                    code = self.generate_udt_code(name, layout, description)
                    path = Path(self.downloads_path) / f'{name}.udt'
                    path.write_text(code, encoding='utf-8-sig')
                    created.append(path.name)
        finally:
            self.with_pqi_var.set(previous)
        return created

    # ------------------------------------------------------------ Excel
    def _excel_sheets(self) -> Dict[str, Tuple[List[str], List[list]]]:
        """Liefert alle Excel-Tabellen als (Kopfzeile, Zeilen). Unabhaengig von openpyxl testbar."""
        sheets: Dict[str, Tuple[List[str], List[list]]] = {}
        info = self.device_info
        overview = [
            ['Tool', f'{APP_NAME} V{APP_VERSION}'],
            ['Device', info.get('device_name', '')],
            ['Product', info.get('product_name', '')],
            ['Vendor', info.get('vendor', '')],
            ['Family', info.get('device_family', '')],
            ['IODD', info.get('file_path', '')],
            ['Language', self.current_language_code],
            ['PD IN bits', self.layout_in.total_bits if self.layout_in else 0],
            ['PD OUT bits', self.layout_out.total_bits if self.layout_out else 0],
            ['PQI export', self.pqi_export_mode_var.get()],
            ['PQI format', self.pqi_format_var.get()],
            ['Multi-bit mode', self.multibit_byte_mode_var.get()],
            ['Naming style', self.naming_style_var.get()],
            ['PQI byte', self._pqi_byte_no(self.layout_in) if self.layout_in and self.pqi_export_mode_var.get() != 'without' else ''],
        ]
        sheets['Übersicht'] = (['Eigenschaft', 'Wert'], overview)
        field_header = ['Name', 'Subindex', 'BitOffset raw', 'BitLength', 'Byte raw', 'Logical start', 'DataType',
                        'S7 type', 'Unit', 'Lower', 'Upper', 'ValueList', 'Description', 'Multi-bit (2..7)',
                        'Raw bits', 'Logical bits', 'Mirrored bits', 'Gradient', 'Offset']
        value_rows, collision_rows = [], []
        for direction, layout in (('IN', self.layout_in), ('OUT', self.layout_out)):
            if layout is None:
                continue
            rows = []
            for f in layout.fields:
                s7_type, _, is_array, array_info = DataTypeMapper.map_iodd_to_s7(f.data_type, f.bit_length)
                if is_array:
                    s7_type = f'ARRAY[0..{array_info[0] - 1}] OF {array_info[1]}'
                rows.append([f.name, f.subindex, f.bit_offset_raw, f.bit_length, f.byte_range_raw, f.logical_start,
                             f.data_type, s7_type, f.unit, f.lower_value, f.upper_value, f.value_list_text, f.description,
                             'ja' if 2 <= f.bit_length <= 7 else '',
                             '|'.join(map(str, f.raw_positions)), '|'.join(map(str, f.logical_positions)),
                             '|'.join(map(str, f.mirrored_positions)), f.gradient, f.offset])
                for e in f.enum_values:
                    value_rows.append([direction, f.name, e.value, e.name, e.description])
            sheets[f'ProcessData {direction}'] = (field_header, rows)
            bit_rows = [[i, layout.raw_map[i], layout.logical_map[i], layout.mirrored_map[i]] for i in range(layout.total_bits)]
            sheets[f'Bits {direction}'] = (['Bit', 'Raw', 'Logical', 'Mirrored'], bit_rows)
            for c in layout.collisions:
                collision_rows.append([direction, c.map_name, c.bit_position, ', '.join(c.labels)])
            previous = self.with_pqi_var.get()
            try:
                self.with_pqi_var.set(direction == 'IN' and self.pqi_export_mode_var.get() != 'without')
                name = self._build_export_basename(layout, self.with_pqi_var.get())
                code = self.generate_udt_code(name, layout, f'ProcessData {direction}')
            finally:
                self.with_pqi_var.set(previous)
            sheets[f'UDT {direction}'] = (['Zeile', 'UDT-Quelltext'], [[i + 1, line] for i, line in enumerate(code.splitlines())])
        sheets['ValueLists'] = (['Richtung', 'Feld', 'Wert', 'Name', 'Beschreibung'], value_rows)
        sheets['Kollisionen'] = (['Richtung', 'Map', 'Bit', 'Labels'], collision_rows)
        return sheets

    def export_excel_workbook(self):
        if not self.layout_in and not self.layout_out:
            _mb.showwarning(self.tr('msg_title_notice'), self.tr('msg_load_iodd_first'))
            return
        try:
            from openpyxl import Workbook
            from openpyxl.styles import Font, PatternFill, Alignment
            from openpyxl.utils import get_column_letter
        except ImportError:
            _mb.showerror(self.tr('msg_title_error'),
                          ('Für den Excel-Export wird openpyxl benötigt:\n  py -m pip install openpyxl\n\nCSV-Export bleibt verfügbar.'
                           if self.current_ui_language == 'de' else
                           'Excel export requires openpyxl:\n  py -m pip install openpyxl\n\nCSV export remains available.'))
            return
        try:
            workbook = Workbook()
            workbook.remove(workbook.active)
            header_fill = PatternFill('solid', fgColor='A8621C')
            for title, (header, rows) in self._excel_sheets().items():
                ws = workbook.create_sheet(title[:31])
                ws.append(header)
                for row in rows:
                    ws.append(row)
                for cell in ws[1]:
                    cell.font = Font(bold=True, color='FFFFFF')
                    cell.fill = header_fill
                    cell.alignment = Alignment(vertical='center')
                ws.freeze_panes = 'A2'
                if rows:
                    ws.auto_filter.ref = ws.dimensions
                for idx, column in enumerate(ws.columns, start=1):
                    width = max(len(str(c.value)) if c.value is not None else 0 for c in column)
                    ws.column_dimensions[get_column_letter(idx)].width = min(max(10, width + 2), 80)
                if title.startswith('UDT'):
                    for cell in ws['B']:
                        cell.font = Font(name='Consolas')
            layout = self.layout_in or self.layout_out
            base = self._build_export_basename(layout, False).replace('PdIn', '').replace('PdOut', '')
            path = Path(self.downloads_path) / f'{base}_Analyse.xlsx'
            workbook.save(path)
            de = self.current_ui_language == 'de'
            self.status_var.set((f'Excel exportiert: {path.name}' if de else f'Excel exported: {path.name}'))
            _mb.showinfo(self.tr('msg_title_export'), ('Excel-Datei erzeugt:\n' if de else 'Excel file created:\n') + path.name)
        except Exception as exc:
            _mb.showerror(self.tr('msg_title_error'),
                          ('Excel-Export fehlgeschlagen:\n' if self.current_ui_language == 'de' else 'Excel export failed:\n') + str(exc))

    # ------------------------------------------------------------ STEP 7 V5.x Symboltabelle (V3.4)
    S7_SYMBOL_MAX = 24       # SIMATIC Manager V5.x: Symbolname max. 24 Zeichen
    S7_COMMENT_MAX = 80      # Kommentar max. 80 Zeichen
    S7_MNEMONICS = {
        'de': {'IN': ('E', 'EB', 'EW', 'ED'), 'OUT': ('A', 'AB', 'AW', 'AD')},
        'en': {'IN': ('I', 'IB', 'IW', 'ID'), 'OUT': ('Q', 'QB', 'QW', 'QD')},
    }
    # TIA-Typ -> (STEP 7 V5-Typ, Bytes; 0 = Bit). Was V5.x nicht kennt (LINT, LREAL, Strings, Arrays),
    # wird als BYTE auf dem Startbyte abgelegt; der Kommentar nennt Laenge und Originaltyp.
    S7_CLASSIC_TYPES = {
        'BOOL': ('BOOL', 0), 'BYTE': ('BYTE', 1), 'SINT': ('BYTE', 1), 'USINT': ('BYTE', 1),
        'INT': ('INT', 2), 'UINT': ('WORD', 2), 'DINT': ('DINT', 4), 'UDINT': ('DWORD', 4), 'REAL': ('REAL', 4),
    }
    S7_PQI_BITS = (
        (2, 'NewPar', 'PQI: Data Storage aktualisiert', 'PQI: Data Storage updated'),
        (3, 'SubstDev', 'PQI: IO-Link Device getauscht', 'PQI: IO-Link device replaced'),
        (4, 'PortActive', 'PQI: Port aktiv', 'PQI: port active'),
        (5, 'DevCom', 'PQI: Device verfügbar (PREOPERATE/OPERATE)', 'PQI: device available (PREOPERATE/OPERATE)'),
        (6, 'DevErr', 'PQI: Fehler/Warnung Device oder Port', 'PQI: error/warning device or port'),
        (7, 'PQ', 'PQI: Prozess-Eingangsdaten gültig', 'PQI: process input data valid'),
    )

    def _s7_address(self, direction: str, size_bytes: int, byte_no: int, bit_no: int, mnemonic: str) -> str:
        ops = self.S7_MNEMONICS.get(mnemonic, self.S7_MNEMONICS['de'])[direction]
        if not 0 <= byte_no + max(size_bytes, 1) - 1 <= 65535:
            raise ValueError(f'Adresse außerhalb 0..65535 / Address out of range 0..65535: {byte_no}')
        if size_bytes == 0:
            return f'{ops[0]} {byte_no}.{bit_no}'
        return f'{ops[{1: 1, 2: 2, 4: 3}[size_bytes]]} {byte_no}'

    def _s7_symbol_name(self, prefix: str, name: str, used: set) -> str:
        clean = ''.join(ch for ch in f'{prefix}{name}' if ch not in '"\r\n\t').strip() or 'Symbol'
        base = clean[:self.S7_SYMBOL_MAX]
        existing = {u.casefold() for u in used}
        result, n = base, 2
        while result.casefold() in existing:
            suffix = f'_{n}'
            result = base[:self.S7_SYMBOL_MAX - len(suffix)] + suffix
            n += 1
        used.add(result)
        return result

    @classmethod
    def _s7_comment(cls, text: str) -> str:
        return ' '.join(str(text or '').replace('"', "'").split())[:cls.S7_COMMENT_MAX]

    def _s7_scaling_text(self, entry: dict) -> str:
        """Spalte 'Skalierung' der Symbol-Excel: z. B. 'Wert * 0.1 = mm/s' (Exportsprache)."""
        gradient = str(entry.get('gradient') or '').strip()
        offset = str(entry.get('offset') or '').strip()
        unit = str(entry.get('unit') or '').strip()
        unit = '' if unit in ('N/A', '-') else unit
        text = 'Wert' if self._export_lang() == 'de' else 'Value'
        base = text
        if gradient and gradient not in ('1', '1.0'):
            text += f' * {gradient}'
        if offset and offset not in ('0', '0.0', '+0', '-0'):
            text += f' {"-" if offset.startswith("-") else "+"} {offset.lstrip("+-")}'
        if unit:
            text += f' = {unit}'
        return '' if text == base else text

    def _s7_symbol_entries(self, mnemonic: str = 'de', prefix: str = '') -> List[dict]:
        """Eintraege der Symboltabelle fuer SIMATIC Manager V5.x mit relativer Position im Prozessabbild.
        Position = UDT-Position (Freeze 2.2), Symbole treffen also dasselbe Byte/Bit wie der UDT.
        Luecken (NotUsed) bekommen kein Symbol. PQI-Byte wie im UDT: _pqi_byte_no."""
        entries, used = [], set()
        de = self._export_lang() == 'de'

        def _add(direction, name, s7_type, size, byte_no, bit_no, comment, source=None):
            ops = self.S7_MNEMONICS.get(mnemonic, self.S7_MNEMONICS['de'])[direction]
            source = source or {}
            unit = str(source.get('unit') or '').strip()
            with_scaling = bool(source) and s7_type != 'BOOL' and not source.get('is_bit_part')
            entries.append({
                'symbol': self._s7_symbol_name(prefix, name, used), 'direction': direction,
                'operand': ops[0] if size == 0 else ops[{1: 1, 2: 2, 4: 3}[size]], 'size': size,
                'byte': byte_no, 'bit': bit_no, 'type': s7_type, 'comment': self._s7_comment(comment),
                'scaling': self._s7_scaling_text(source) if with_scaling else '',
                'gradient': str(source.get('gradient') or '').strip(), 'offset': str(source.get('offset') or '').strip(),
                'unit': '' if unit in ('N/A', '-') else unit,
            })

        for layout in (self.layout_in, self.layout_out):
            if layout is None:
                continue
            self._validate_export_layout(layout)
            for entry in self._expand_udt_fields(layout):
                bit_offset, bit_length = int(entry['udt_bit_offset']), int(entry['bit_length'])
                comment = entry.get('force_comment') or self._build_udt_comment(entry)
                if entry.get('force_type') == 'BYTE':
                    s7_type, size = 'BYTE', 1
                elif bit_length == 1:
                    s7_type, size = 'BOOL', 0
                else:
                    tia_type, _, is_array, _ = DataTypeMapper.map_iodd_to_s7(entry['data_type'], bit_length)
                    classic = None if is_array else self.S7_CLASSIC_TYPES.get(tia_type)
                    if classic:
                        s7_type, size = classic
                    else:
                        s7_type, size = 'BYTE', 1
                        nbytes = bit_length // 8
                        original = 'ARRAY' if is_array else tia_type
                        comment = (f'[{nbytes} Byte ab hier, {original}] ' if de else
                                   f'[{nbytes} bytes from here, {original}] ') + comment
                source = None if entry.get('force_type') else entry
                _add(layout.direction, entry['name'], s7_type, size, bit_offset // 8, bit_offset % 8, comment, source)
            if layout.direction == 'IN' and self.pqi_export_mode_var.get() != 'without':
                pqi_byte = self._pqi_byte_no(layout)
                if self.pqi_format_var.get() == 'byte':
                    name = self._format_udt_field_name('PQI', 'UIntegerT', 8, add_prefix=True)
                    comment = ('Port Qualifier Information; Bit 7=PQ, 6=DevErr, 5=DevCom, 4=PortActive, 3=SubstDev, 2=NewPar'
                               if de else
                               'Port Qualifier Information; bit 7=PQ, 6=DevErr, 5=DevCom, 4=PortActive, 3=SubstDev, 2=NewPar')
                    _add('IN', name, 'BYTE', 1, pqi_byte, 0, comment)
                else:
                    for bit, label, text_de, text_en in self.S7_PQI_BITS:
                        name = self._format_udt_field_name(f'PQI_{label}', 'BooleanT', 1, add_prefix=True)
                        _add('IN', name, 'BOOL', 0, pqi_byte, bit, text_de if de else text_en)
        return entries

    def _s7_symbol_rows(self, start_in: int = 0, start_out: int = 0, mnemonic: str = 'de', prefix: str = '') -> List[list]:
        """Symboltabelle als [Symbol, Adresse, Datentyp, Kommentar] mit festen Startadressen (fuer SDF)."""
        rows = []
        for e in self._s7_symbol_entries(mnemonic, prefix):
            start = start_in if e['direction'] == 'IN' else start_out
            address = self._s7_address(e['direction'], e['size'], start + e['byte'], e['bit'], mnemonic)
            rows.append([e['symbol'], address, e['type'], e['comment']])
        return rows

    @staticmethod
    def _s7_address_formula(entry: dict, start_cell: str) -> str:
        """Excel-Formel der Adresse: Operand + (Startadresse-Zelle + Byte) [+ .Bit]."""
        formula = f'="{entry["operand"]} "&({start_cell}+{entry["byte"]})'
        if entry['size'] == 0:
            formula += f'&".{entry["bit"]}"'
        return formula

    @staticmethod
    def _s7_number(text: str):
        try:
            value = float(str(text).replace(',', '.'))
        except (TypeError, ValueError):
            return text or None
        return int(value) if value.is_integer() else value

    @classmethod
    def _s7_sdf_text(cls, rows: List[list]) -> str:
        """SDF-Format des Symbol-Editors: "Symbol","Adresse","Datentyp","Kommentar" mit festen Feldbreiten 24/12/10/80."""
        widths = (cls.S7_SYMBOL_MAX, 12, 10, cls.S7_COMMENT_MAX)
        return ''.join(','.join('"' + str(value).replace('"', "'")[:w].ljust(w) + '"' for value, w in zip(row, widths)) + '\r\n'
                       for row in rows)

    def _s7_export_base(self) -> str:
        layout = self.layout_in or self.layout_out
        return self._build_export_basename(layout, False).replace('PdIn', '').replace('PdOut', '') + '_S7_Symbole'

    def export_s7_symbols(self, start_in: int = 0, start_out: int = 0, mnemonic: str = 'de', prefix: str = '',
                          used_file_names=None) -> List[str]:
        """Schreibt <Basis>_S7_Symbole.xlsx (zum Kopieren in die Symboltabelle) und .sdf (Import). Liefert die Dateinamen.
        used_file_names (Bulk): gleiche Basisnamen in einem Lauf erhalten _2, _3 ..."""
        rows = self._s7_symbol_rows(start_in, start_out, mnemonic, prefix)   # prueft auch den Adressbereich
        entries = self._s7_symbol_entries(mnemonic, prefix)
        base_name = self._s7_export_base()
        if used_file_names is not None:
            base_name = self._ensure_unique_identifier(base_name, used_file_names)
        base = Path(self.downloads_path) / base_name
        created = []
        sdf_path = base.with_suffix('.sdf')
        sdf_path.write_bytes(self._s7_sdf_text(rows).encode('cp1252', errors='replace'))
        created.append(sdf_path.name)
        try:
            from openpyxl import Workbook
            from openpyxl.styles import Font, PatternFill
            from openpyxl.worksheet.datavalidation import DataValidation
        except ImportError:
            return created
        de = self.current_ui_language == 'de'
        ops = self.S7_MNEMONICS.get(mnemonic, self.S7_MNEMONICS['de'])
        workbook = Workbook()
        ws = workbook.active
        ws.title = 'Symbole' if de else 'Symbols'
        header_fill = PatternFill('solid', fgColor='A8621C')
        input_fill = PatternFill('solid', fgColor='FFF2CC')
        # Zeile 1/2: Startadressen als Eingabezellen; alle Adressen rechnen per Formel damit (B1 = IN, B2 = OUT)
        ws['A1'] = f'Startadresse Eingänge ({ops["IN"][0]})' if de else f'Start address inputs ({ops["IN"][0]})'
        ws['B1'] = start_in
        ws['A2'] = f'Startadresse Ausgänge ({ops["OUT"][0]})' if de else f'Start address outputs ({ops["OUT"][0]})'
        ws['B2'] = start_out
        ws['C1'] = ('<- Startadressen hier ändern, die Adressen in Spalte B werden neu berechnet.' if de else
                    '<- Change the start addresses here, the addresses in column B are recalculated.')
        ws['C2'] = ('Für die Symboltabelle nur Spalten A–D ab Zeile 5 kopieren.' if de else
                    'For the symbol table copy only columns A–D from row 5.')
        validation = DataValidation(type='whole', operator='between', formula1='0', formula2='65535',
                                    allow_blank=False, showErrorMessage=True, error='0..65535')
        ws.add_data_validation(validation)
        for cell in (ws['B1'], ws['B2']):
            cell.fill = input_fill
            cell.font = Font(bold=True)
            validation.add(cell)
        ws['A1'].font = Font(bold=True)
        ws['A2'].font = Font(bold=True)
        header = (['Symbol', 'Adresse', 'Datentyp', 'Kommentar', 'Skalierung', 'Gradient', 'Offset', 'Einheit'] if de else
                  ['Symbol', 'Address', 'Data type', 'Comment', 'Scaling', 'Gradient', 'Offset', 'Unit'])
        for col, title in enumerate(header, start=1):
            cell = ws.cell(row=4, column=col, value=title)
            cell.font = Font(bold=True, color='FFFFFF')
            cell.fill = header_fill
        for row_no, e in enumerate(entries, start=5):
            ws.cell(row=row_no, column=1, value=e['symbol'])
            ws.cell(row=row_no, column=2, value=self._s7_address_formula(e, '$B$1' if e['direction'] == 'IN' else '$B$2'))
            ws.cell(row=row_no, column=3, value=e['type'])
            ws.cell(row=row_no, column=4, value=e['comment'])
            if e['scaling']:
                ws.cell(row=row_no, column=5, value=e['scaling'])
                ws.cell(row=row_no, column=6, value=self._s7_number(e['gradient'] or '1'))
                ws.cell(row=row_no, column=7, value=self._s7_number(e['offset'] or '0'))
                ws.cell(row=row_no, column=8, value=e['unit'] or None)
        ws.freeze_panes = 'A5'
        for column, width in zip('ABCDEFGH', (30, 12, 10, 82, 28, 10, 10, 10)):
            ws.column_dimensions[column].width = width
        info = workbook.create_sheet('Info')
        info_rows = [
            ['Tool', f'{APP_NAME} V{APP_VERSION}'],
            ['Device', self.device_info.get('device_name', '')],
            ['Start IN', 'Tabelle Symbole, Zelle B1' if de else 'Sheet Symbols, cell B1'],
            ['Start OUT', 'Tabelle Symbole, Zelle B2' if de else 'Sheet Symbols, cell B2'],
            ['SDF', (f'Startadressen fest {start_in} / {start_out} (Stand beim Export)' if de else
                     f'Start addresses fixed {start_in} / {start_out} (as exported)')],
            ['Mnemonik' if de else 'Mnemonics', 'Deutsch (E/A)' if mnemonic == 'de' else 'English (I/Q)'],
            ['Präfix' if de else 'Prefix', prefix],
            ['', ''],
            ['Kopieren' if de else 'Copy',
             'Spalten A–D ab Zeile 5 markieren, kopieren und im Symbol-Editor (SIMATIC Manager V5.7) in die Spalte „Symbol“ einfügen.'
             if de else 'Select columns A–D from row 5, copy them and paste them into the "Symbol" column of the Symbol Editor (SIMATIC Manager V5.7).'],
            ['Import',
             f'Alternativ im Symbol-Editor: Tabelle > Importieren > {sdf_path.name}' if de else
             f'Alternatively in the Symbol Editor: Symbol Table > Import > {sdf_path.name}'],
            ['Hinweis' if de else 'Note',
             'Mnemonik der Adressen muss zur Einstellung im SIMATIC Manager passen (Extras > Einstellungen > Sprache).' if de else
             'Address mnemonics must match the SIMATIC Manager setting (Options > Customize > Language).'],
        ]
        pqi_info = self._pqi_export_info()
        if pqi_info:
            info_rows.append(['PQI', pqi_info])
            info_rows.append(['', self._pqi_check_hint()])
        for row in info_rows:
            info.append(row)
        info.column_dimensions['A'].width = 14
        info.column_dimensions['B'].width = 110
        xlsx_path = base.with_suffix('.xlsx')
        workbook.save(xlsx_path)
        created.insert(0, xlsx_path.name)
        return created

    def _ensure_s7_vars(self):
        """Einstellungen des STEP 7 Symbolexports – nur fuer die laufende Sitzung (bewusst keine Konfig, Freeze 2.5)."""
        if not hasattr(self, 's7_start_in_var'):
            self.s7_start_in_var = tk.StringVar(value='0')
            self.s7_start_out_var = tk.StringVar(value='0')
            self.s7_mnemonic_var = tk.StringVar(value='de' if self.current_ui_language == 'de' else 'en')
            self.s7_prefix_var = tk.StringVar(value='')

    def show_s7_symbol_export(self):
        """Dialog: Startadressen, Mnemonik, Praefix -> export_s7_symbols. Werte gelten fuer die laufende Sitzung."""
        if not self.layout_in and not self.layout_out:
            _mb.showwarning(self.tr('msg_title_notice'), self.tr('msg_load_iodd_first'))
            return
        de = self.current_ui_language == 'de'
        self._ensure_s7_vars()
        dialog = tk.Toplevel(self.root)
        dialog.title('STEP 7 Symboltabelle (SIMATIC Manager V5.7)' if de else 'STEP 7 symbol table (SIMATIC Manager V5.7)')
        dialog.transient(self.root)
        dialog.resizable(False, False)
        frame = ttk.Frame(dialog, padding=12)
        frame.grid(row=0, column=0, sticky='nsew')
        row = 0
        if self.layout_in:
            ttk.Label(frame, text='Startadresse Eingänge (Byte):' if de else 'Start address inputs (byte):').grid(
                row=row, column=0, sticky='w', pady=2)
            ttk.Entry(frame, textvariable=self.s7_start_in_var, width=8).grid(row=row, column=1, sticky='w', padx=(8, 0), pady=2)
            row += 1
        if self.layout_out:
            ttk.Label(frame, text='Startadresse Ausgänge (Byte):' if de else 'Start address outputs (byte):').grid(
                row=row, column=0, sticky='w', pady=2)
            ttk.Entry(frame, textvariable=self.s7_start_out_var, width=8).grid(row=row, column=1, sticky='w', padx=(8, 0), pady=2)
            row += 1
        ttk.Label(frame, text='Mnemonik:' if de else 'Mnemonics:').grid(row=row, column=0, sticky='w', pady=2)
        mnemonic_row = ttk.Frame(frame)
        mnemonic_row.grid(row=row, column=1, sticky='w', padx=(8, 0), pady=2)
        ttk.Radiobutton(mnemonic_row, text='Deutsch (E / A)', value='de', variable=self.s7_mnemonic_var).grid(row=0, column=0, sticky='w')
        ttk.Radiobutton(mnemonic_row, text='English (I / Q)', value='en', variable=self.s7_mnemonic_var).grid(
            row=0, column=1, sticky='w', padx=(10, 0))
        row += 1
        ttk.Label(frame, text='Symbol-Präfix (optional):' if de else 'Symbol prefix (optional):').grid(row=row, column=0, sticky='w', pady=2)
        ttk.Entry(frame, textvariable=self.s7_prefix_var, width=12).grid(row=row, column=1, sticky='w', padx=(8, 0), pady=2)
        row += 1
        ttk.Label(frame, style='Hint.TLabel', wraplength=420, justify='left',
                  text=('Erzeugt eine Excel-Datei (Zeilen kopieren und in die Symboltabelle einfügen) und eine SDF-Datei '
                        '(Symbol-Editor: Tabelle > Importieren). Symbolnamen max. 24, Kommentare max. 80 Zeichen. '
                        'Feldnamen und PQI wie in den UDT-Export-Einstellungen.' if de else
                        'Creates an Excel file (copy the rows and paste them into the symbol table) and an SDF file '
                        '(Symbol Editor: Symbol Table > Import). Symbol names max. 24, comments max. 80 characters. '
                        'Field names and PQI as in the UDT export settings.')).grid(
            row=row, column=0, columnspan=2, sticky='w', pady=(8, 0))
        row += 1

        def _parse_start(var):
            text = str(var.get()).strip()
            if not text.isdigit() or int(text) > 65535:
                raise ValueError(text)
            return int(text)

        def _do_export():
            try:
                start_in, start_out = _parse_start(self.s7_start_in_var), _parse_start(self.s7_start_out_var)
            except ValueError:
                _mb.showerror(self.tr('msg_title_error'),
                              'Startadresse muss eine Zahl von 0 bis 65535 sein.' if de else
                              'Start address must be a number from 0 to 65535.')
                return
            dialog.destroy()
            try:
                created = self.export_s7_symbols(start_in, start_out, self.s7_mnemonic_var.get(), self.s7_prefix_var.get().strip())
            except Exception as exc:
                _mb.showerror(self.tr('msg_title_error'),
                              ('STEP 7 Symbolexport fehlgeschlagen:\n' if de else 'STEP 7 symbol export failed:\n') + str(exc))
                return
            self.status_var.set(('STEP 7 Symbole exportiert: ' if de else 'STEP 7 symbols exported: ') + ', '.join(created))
            note = ''
            if not any(name.endswith('.xlsx') for name in created):
                note = ('\n\nFür die Excel-Datei wird openpyxl benötigt (py -m pip install openpyxl).' if de else
                        '\n\nThe Excel file requires openpyxl (py -m pip install openpyxl).')
            _mb.showinfo(self.tr('msg_title_export'),
                         ('Dateien erzeugt:\n' if de else 'Files created:\n') + '\n'.join(created) + note
                         + self._pqi_message([self._pqi_export_info()]))

        buttons = ttk.Frame(frame)
        buttons.grid(row=row, column=0, columnspan=2, sticky='e', pady=(12, 0))
        ttk.Button(buttons, text='Abbrechen' if de else 'Cancel', command=dialog.destroy).grid(row=0, column=0, padx=(0, 6))
        ttk.Button(buttons, text='Exportieren' if de else 'Export', command=_do_export, style='Accent.TButton').grid(row=0, column=1)
        dialog.protocol('WM_DELETE_WINDOW', dialog.destroy)
        self._center_window(dialog)
        dialog.grab_set()
        dialog.focus_force()

    def browse_files(self):
        de = self.current_ui_language == 'de'
        paths = filedialog.askopenfilenames(
            parent=self.root,
            title=('IODD auswählen: Haupt-XML + Übersetzung (z. B. *-de.xml) oder ZIP' if de else
                   'Select IODD: main XML + translation (e.g. *-de.xml) or ZIP'),
            filetypes=[('IODD XML / ZIP', '*.xml *.zip'), ('ZIP', '*.zip'), ('XML', '*.xml'), ('All files', '*.*')],
            initialdir=self.downloads_path,
        )
        if not paths:
            return
        zips = [p for p in paths if Path(p).suffix.lower() == '.zip']
        xmls = [p for p in paths if Path(p).suffix.lower() == '.xml']
        if zips:
            if xmls:
                _mb.showwarning(self.tr('msg_title_notice'),
                                'ZIP und XML gemischt gewählt – es werden nur die ZIP-Pakete verarbeitet.' if de else
                                'ZIP and XML mixed – only the ZIP packages are processed.')
            try:
                self._handle_zip_files(zips)
            except Exception as exc:
                _mb.showerror(self.tr('msg_title_error'), f'ZIP: {exc}')
            return
        self._load_xml_selection(xmls)

    def _load_xml_selection(self, xmls):
        """Haupt-XML (ohne Sprachsuffix, Englisch) + optional Uebersetzung(en) *-xx.xml.
        Eine explizit mitgewaehlte Uebersetzung wird verwendet; bei mehreren wird nach der Sprache gefragt."""
        de = self.current_ui_language == 'de'
        main_file, _translation = self.determine_main_and_translation(xmls)
        if not main_file:
            _mb.showerror(self.tr('msg_title_error'), self.tr('msg_no_valid_iodd'))
            return
        accepted, rejected = {}, []
        for file_path in xmls:
            code = self._extract_language_code(file_path)
            if not code or file_path == main_file:
                continue
            if self.check_translation_matches_main(main_file, file_path):
                accepted[code] = file_path
            else:
                rejected.append(Path(file_path).name)
        if rejected:
            _mb.showwarning(self.tr('msg_title_notice'),
                            ('Übersetzung passt nicht zur Haupt-XML und wird ignoriert:\n' if de else
                             'Translation does not match the main XML and is ignored:\n') + '\n'.join(rejected))
        self.iodd_file_path.set(main_file)
        self.available_language_files = dict(accepted)
        self.translation_map = {}
        self.translation_file_path.set('')
        self.current_language_code = ''
        self.use_embedded_language_texts = False
        if not accepted:
            self._apply_language_sources(main_file, auto_prompt=True)
        else:
            for lang in self._detect_embedded_languages_for_file(main_file):
                self.available_language_files.setdefault(lang, '')
            self.available_language_files.setdefault('en', '')
            languages = sorted(self.available_language_files)
            self.language_combo['values'] = languages
            chosen = next(iter(accepted)) if len(accepted) == 1 else \
                self._prompt_language_selection(sorted(accepted), sorted(accepted)[0])
            translation = accepted.get(chosen, '')
            self.language_var.set(chosen)
            self.translation_file_path.set(translation)
            self.current_language_code = chosen
            self.translation_map = self.load_translations(translation) if translation else {}
        self.browser_main_iodd_path = main_file
        self.parse_iodd()

    def determine_main_and_translation(self, files):
        valid = []
        for file_path in files:
            try:
                ET.parse(file_path)
                valid.append(file_path)
            except Exception:
                pass
        if not valid:
            return None, None
        main_file = None
        for file_path in valid:
            if not self._extract_language_code(file_path):
                main_file = file_path
                break
        if main_file is None:
            main_file = valid[0]
        preferred_langs = ['de', 'en', 'fr', 'it', 'es']
        translations = [p for p in valid if p != main_file and self._extract_language_code(p)]
        translation_file = None
        for lang in preferred_langs:
            translation_file = next((p for p in translations if self._extract_language_code(p) == lang), None)
            if translation_file:
                break
        if translation_file is None:
            translation_file = next((p for p in translations if p != main_file), None)
        return main_file, translation_file


    def _local_name(self, tag: str) -> str:
        if not tag:
            return ''
        return tag.rsplit('}', 1)[-1]

    def _normalize_identity_value(self, value: str) -> str:
        value = (value or '').strip()
        value = re.sub(r'\s+', ' ', value)
        return value.casefold()

    def _collect_identity_from_root(self, root) -> Dict[str, set]:
        keys = {
            'vendorid': set(),
            'deviceid': set(),
            'productid': set(),
            'devicetypeid': set(),
            'vendorname': set(),
            'vendortext': set(),
            'devicename': set(),
            'productname': set(),
            'devicefamily': set(),
        }
        tag_alias = {
            'vendorid': 'vendorid',
            'deviceid': 'deviceid',
            'productid': 'productid',
            'devicetypeid': 'devicetypeid',
            'vendorname': 'vendorname',
            'vendortext': 'vendortext',
            'devicename': 'devicename',
            'productname': 'productname',
            'devicefamily': 'devicefamily',
            'family': 'devicefamily',
        }
        attr_alias = {
            'vendorid': 'vendorid',
            'deviceid': 'deviceid',
            'productid': 'productid',
            'devicetypeid': 'devicetypeid',
            'vendorname': 'vendorname',
            'devicename': 'devicename',
            'productname': 'productname',
            'devicefamily': 'devicefamily',
            'family': 'devicefamily',
        }

        for elem in root.iter():
            local_tag = self._local_name(elem.tag).lower()
            mapped_tag = tag_alias.get(local_tag)
            text_value = (elem.text or '').strip()
            if mapped_tag and text_value:
                keys[mapped_tag].add(self._normalize_identity_value(text_value))
            for attr_name, attr_value in elem.attrib.items():
                mapped_attr = attr_alias.get(self._local_name(attr_name).lower())
                if mapped_attr and str(attr_value).strip():
                    keys[mapped_attr].add(self._normalize_identity_value(str(attr_value)))

        texts = self._get_embedded_language_texts(root, self.current_language_code or 'en')
        text_alias = {
            'TI_VendorText': 'vendortext',
            'TI_DeviceName': 'devicename',
            'TI_ProductName0': 'productname',
            'TI_DeviceFamily': 'devicefamily',
        }
        for text_id, bucket in text_alias.items():
            if texts.get(text_id):
                keys[bucket].add(self._normalize_identity_value(texts[text_id]))
        return keys

    def check_translation_matches_main(self, main_file, trans_file):
        try:
            main_root = ET.parse(main_file).getroot()
            trans_root = ET.parse(trans_file).getroot()
        except Exception:
            return False

        main_identity = self._collect_identity_from_root(main_root)
        trans_identity = self._collect_identity_from_root(trans_root)

        strong_keys = ('vendorid', 'deviceid', 'productid', 'devicetypeid')
        soft_keys = ('vendorname', 'vendortext', 'devicename', 'productname', 'devicefamily')

        strong_shared = False
        strong_match = False
        for key in strong_keys:
            main_values = main_identity.get(key, set())
            trans_values = trans_identity.get(key, set())
            if main_values and trans_values:
                strong_shared = True
                if main_values & trans_values:
                    strong_match = True
                else:
                    return False
        if strong_shared:
            return strong_match

        soft_shared = False
        soft_match_count = 0
        for key in soft_keys:
            main_values = main_identity.get(key, set())
            trans_values = trans_identity.get(key, set())
            if main_values and trans_values:
                soft_shared = True
                if main_values & trans_values:
                    soft_match_count += 1
                else:
                    return False
        if soft_shared:
            return soft_match_count >= 2

        main_base = LANG_SUFFIX_RE.sub('.xml', Path(main_file).name)
        trans_base = LANG_SUFFIX_RE.sub('.xml', Path(trans_file).name)
        return main_base.casefold() == trans_base.casefold()

    def _texts_from_language_node(self, node) -> Dict[str, str]:
        translations: Dict[str, str] = {}
        if node is None:
            return translations
        for elem in node.findall('.//iodd:Text', self.iodd_ns):
            text_id = elem.get('id')
            value = elem.get('value')
            if text_id and value is not None:
                translations[text_id] = value
        if translations:
            return translations
        for elem in node.iter():
            text_id = elem.get('id')
            value = elem.get('value')
            if text_id and value is not None:
                translations[text_id] = value
        return translations

    def _extract_embedded_languages_from_root(self, root) -> List[str]:
        languages: List[str] = []
        for xpath in ('.//iodd:PrimaryLanguage', './/iodd:Language'):
            for elem in root.findall(xpath, self.iodd_ns):
                lang = (elem.get(XML_LANG) or '').strip().lower()
                if lang and lang not in languages:
                    languages.append(lang)
        return languages

    def _get_embedded_language_texts(self, root, preferred_lang: str = '') -> Dict[str, str]:
        preferred = (preferred_lang or '').strip().lower()
        primary_node = root.find('.//iodd:PrimaryLanguage', self.iodd_ns)
        primary_lang = (primary_node.get(XML_LANG) or '').strip().lower() if primary_node is not None else ''
        texts: Dict[str, str] = {}
        if primary_node is not None:
            texts.update(self._texts_from_language_node(primary_node))
        language_nodes = {}
        for elem in root.findall('.//iodd:Language', self.iodd_ns):
            lang = (elem.get(XML_LANG) or '').strip().lower()
            if lang:
                language_nodes[lang] = elem
        if preferred and preferred != primary_lang and preferred in language_nodes:
            texts.update(self._texts_from_language_node(language_nodes[preferred]))
        if texts:
            return texts
        for elem in root.iter():
            text_id = elem.get('id')
            value = elem.get('value')
            if text_id and value is not None:
                texts[text_id] = value
        return texts

    def load_translations(self, filename):
        translations = {}
        if not filename or not os.path.exists(filename):
            return translations
        previous_ns = getattr(self, 'iodd_ns', dict(IODD_NS))
        try:
            root = ET.parse(filename).getroot()
            self.iodd_ns = self._detect_iodd_namespace(root)
            preferred_lang = self._extract_language_code(filename) or self.current_language_code
            translations = self._get_embedded_language_texts(root, preferred_lang)
        except Exception:
            pass
        finally:
            self.iodd_ns = previous_ns
        return translations

    def get_translated_or_original(self, text_id, original_texts, fallback):
        if self.use_embedded_language_texts and text_id in original_texts:
            return original_texts[text_id]
        if text_id in self.translation_map:
            return self.translation_map[text_id]
        if text_id in original_texts:
            return original_texts[text_id]
        return fallback

    def parse_iodd(self):
        path = self.iodd_file_path.get()
        if not path:
            _mb.showerror(self.tr('msg_title_error'), self.tr('msg_select_iodd_first'))
            return
        try:
            self.status_var.set('IODD wird geparst ...' if self.current_ui_language == 'de' else 'Parsing IODD ...')
            self.root.update_idletasks()
            self.parse_iodd_file(path)
            self.update_device_info()
            self.update_tables()
            self.update_maps()
            self.update_collisions()
            in_count = len(self.layout_in.fields) if self.layout_in else 0
            out_count = len(self.layout_out.fields) if self.layout_out else 0
            collision_count = len((self.layout_in.collisions if self.layout_in else [])) + len((self.layout_out.collisions if self.layout_out else []))
            self.status_var.set(
                f'Fertig - IN: {in_count} Felder, OUT: {out_count} Felder, Kollisionen: {collision_count}'
                if self.current_ui_language == 'de' else
                f'Done - IN: {in_count} fields, OUT: {out_count} fields, collisions: {collision_count}')
        except Exception as exc:
            self.layout_in = self.layout_out = None
            self.device_info = {}
            self.update_device_info()
            self.update_tables()
            self.update_maps()
            self.update_collisions()
            self.status_var.set('Parsing fehlgeschlagen' if self.current_ui_language == 'de' else 'Parsing failed')
            _mb.showerror(self.tr('msg_title_error'), self.tr('msg_iodd_read_failed').format(error=exc))

    def _detect_iodd_namespace(self, root) -> Dict[str, str]:
        tag = getattr(root, 'tag', '')
        if isinstance(tag, str) and tag.startswith('{') and '}' in tag:
            namespace_uri = tag[1:].split('}', 1)[0]
            if namespace_uri in SUPPORTED_IODD_NAMESPACES:
                return {'iodd': namespace_uri}
            return {'iodd': namespace_uri}
        return dict(IODD_NS)

    def _first_nonempty(self, *values: str) -> str:
        for value in values:
            if isinstance(value, str) and value.strip():
                return value.strip()
        return ''

    def _resolve_device_info_from_root(self, root, texts: Dict[str, str], file_path: str) -> Dict[str, str]:
        device_identity = root.find('.//iodd:DeviceIdentity', self.iodd_ns)
        vendor_attr = ''
        device_id_attr = ''
        vendor_text = ''
        device_family = ''
        if device_identity is not None:
            vendor_attr = (device_identity.get('vendorName') or '').strip()
            device_id_attr = (device_identity.get('deviceId') or '').strip()
            vendor_text = self._resolve_text_value(device_identity.find('iodd:VendorText', self.iodd_ns), texts, '')
            device_family = self._resolve_text_value(device_identity.find('iodd:DeviceFamily', self.iodd_ns), texts, '')

        first_variant = root.find('.//iodd:DeviceVariantCollection/iodd:DeviceVariant', self.iodd_ns)
        if first_variant is None:
            first_variant = root.find('.//iodd:DeviceVariant', self.iodd_ns)
        product_name = ''
        product_desc = ''
        if first_variant is not None:
            product_name = self._resolve_text_value(first_variant.find('iodd:ProductName', self.iodd_ns), texts, '')
            product_desc = self._resolve_text_value(first_variant.find('iodd:ProductText', self.iodd_ns), texts, '')

        device_name_elem = root.find('.//iodd:DeviceName', self.iodd_ns)
        device_name = self._resolve_text_value(device_name_elem, texts, '')
        device_name = self._first_nonempty(device_name, product_name, device_id_attr, 'N/A')

        return {
            'device_name': device_name,
            'vendor_name_raw': vendor_attr,
            'product_name': self._first_nonempty(product_name, device_name, 'N/A'),
            'product_desc': product_desc,
            'vendor': self._first_nonempty(vendor_text, vendor_attr, 'N/A'),
            'device_family': self._first_nonempty(device_family, 'N/A'),
            'file_path': file_path,
        }

    def parse_iodd_file(self, file_path):
        root = ET.parse(file_path).getroot()
        self.iodd_ns = self._detect_iodd_namespace(root)
        if self.iodd_ns.get('iodd') == 'http://www.io-link.com/IODD/2009/11':
            self.use_embedded_language_texts = True
            self.translation_map = {}
        texts = self._get_embedded_language_texts(root, self.current_language_code or 'en')
        self.datatype_map = {elem.get('id'): elem for elem in root.findall('.//iodd:Datatype', self.iodd_ns) if elem.get('id')}
        self.variable_map = {elem.get('id'): elem for elem in root.findall('.//iodd:Variable', self.iodd_ns) if elem.get('id')}
        self.pdin_ref_by_subindex, self.pdout_ref_by_subindex = self._build_processdata_ref_maps(root)
        self.device_info = self._resolve_device_info_from_root(root, texts, file_path)

        in_fields: List[FieldInfo] = []
        out_fields: List[FieldInfo] = []
        max_in_bits = 0
        max_out_bits = 0

        process_data_collection = root.find('.//iodd:ProcessDataCollection', self.iodd_ns)
        process_data_list = process_data_collection.findall('.//iodd:ProcessData', self.iodd_ns) if process_data_collection is not None else []

        if len(process_data_list) > 1:
            raise ValueError('Mehrere ProcessData-Varianten: Variantenwahl erforderlich / Multiple ProcessData variants require selection.')
        for process_data in process_data_list:
            process_data_in = process_data.find('iodd:ProcessDataIn', self.iodd_ns)
            if process_data_in is not None:
                total_bits = int(process_data_in.get('bitLength', '0'))
                max_in_bits = max(max_in_bits, total_bits)
                in_fields.extend(self.parse_process_data_section('IN', process_data_in, texts, total_bits))

            process_data_out = process_data.find('iodd:ProcessDataOut', self.iodd_ns)
            if process_data_out is not None:
                total_bits = int(process_data_out.get('bitLength', '0'))
                max_out_bits = max(max_out_bits, total_bits)
                out_fields.extend(self.parse_process_data_section('OUT', process_data_out, texts, total_bits))

        self.layout_in = BitLayoutBuilder.build_layout('IN', max_in_bits, in_fields) if max_in_bits else None
        self.layout_out = BitLayoutBuilder.build_layout('OUT', max_out_bits, out_fields) if max_out_bits else None

    def _score_record_item_ref(self, item_ref) -> int:
        score = 0
        if item_ref.get('unitCode'):
            score += 100
        if item_ref.get('gradient') == '1':
            score += 10
        if item_ref.get('offset') in (None, '', '0'):
            score += 3
        if item_ref.get('accessRightRestriction') == 'ro':
            score -= 1
        return score

    def _build_processdata_ref_maps(self, root) -> Tuple[Dict[int, ET.Element], Dict[int, ET.Element]]:
        pdin_map: Dict[int, ET.Element] = {}
        pdout_map: Dict[int, ET.Element] = {}
        self.pd_all_refs = {}
        for item_ref in root.findall('.//iodd:RecordItemRef', self.iodd_ns):
            variable_id = item_ref.get('variableId')
            try:
                subindex = int(item_ref.get('subindex', '0'))
            except ValueError:
                continue
            target_map = None
            if variable_id in ('V_ProcessDataInput', 'V_ProcessDataIn'):
                target_map = pdin_map
            elif variable_id in ('V_ProcessDataOutput', 'V_ProcessDataOut'):
                target_map = pdout_map
            else:
                continue
            self.pd_all_refs.setdefault(('IN' if target_map is pdin_map else 'OUT', subindex), []).append(item_ref)
            current = target_map.get(subindex)
            if current is None or self._score_record_item_ref(item_ref) > self._score_record_item_ref(current):
                target_map[subindex] = item_ref
        return pdin_map, pdout_map

    def _get_value_range(self, simple_dt) -> Tuple[str, str]:
        if simple_dt is None:
            return 'N/A', 'N/A'
        value_range = simple_dt.find('iodd:ValueRange', self.iodd_ns)
        if value_range is None:
            return 'N/A', 'N/A'
        return value_range.get('lowerValue', 'N/A'), value_range.get('upperValue', 'N/A')

    def _get_processdata_item_ref(self, direction: str, subindex: int):
        return self.pdin_ref_by_subindex.get(subindex) if direction == 'IN' else self.pdout_ref_by_subindex.get(subindex)

    def _resolve_scaling(self, direction: str, subindex: int) -> Tuple[str, str]:
        """Gradient/Offset aus allen RecordItemRefs des Prozessdatums. Bevorzugt eine nicht-triviale Skalierung mit unitCode."""
        refs = getattr(self, 'pd_all_refs', {}).get((direction, subindex), [])

        def non_identity(ref):
            return (ref.get('gradient') or '1').strip() not in ('1', '1.0') or (ref.get('offset') or '0').strip() not in ('0', '0.0')

        scaled = [r for r in refs if non_identity(r)]
        if not scaled:
            return '', ''
        best = next((r for r in scaled if r.get('unitCode')), scaled[0])
        return (self._format_enum_numeric_value(best.get('gradient') or '1'),
                self._format_enum_numeric_value(best.get('offset') or '0'))

    def _resolve_unit_from_ref(self, item_ref) -> str:
        if item_ref is None:
            return 'N/A'
        unit_id = item_ref.get('unitCode') or item_ref.get('unitId')
        if unit_id:
            return UnitMapper.get_unit(unit_id)
        variable_id = item_ref.get('variableId')
        if variable_id and variable_id in self.variable_map:
            variable = self.variable_map[variable_id]
            datatype = variable.find('iodd:Datatype', self.iodd_ns)
            if datatype is not None:
                unit_id = datatype.get('unitCode') or datatype.get('unitId')
                if unit_id:
                    return UnitMapper.get_unit(unit_id)
                unit_elem = datatype.find('iodd:Unit', self.iodd_ns)
                if unit_elem is not None:
                    unit_id = unit_elem.get('id') or unit_elem.get('unitCode') or unit_elem.get('unitId')
                    if unit_id:
                        return UnitMapper.get_unit(unit_id)
        return 'N/A'

    def _resolve_text_value(self, elem, texts: Dict[str, str], default: str = '') -> str:
        if elem is None:
            return default
        text_id = elem.get('textId')
        if text_id:
            return self.get_translated_or_original(text_id, texts, default or text_id)
        value = elem.get('value')
        if value:
            return value
        return (elem.text or default or '').strip()

    def _format_enum_numeric_value(self, raw_value) -> str:
        text_value = str(raw_value).strip()
        if text_value in ('', 'N/A'):
            return text_value or 'N/A'
        if text_value.lower() in ('true', 'false'):
            return text_value
        # Nur echte Exponentialzahlen umformatieren; Texte wie 'Yes' oder 'ENABLE' bleiben unveraendert.
        if re.fullmatch(r'[+-]?(\d+\.?\d*|\.\d+)[eE][+-]?\d+', text_value):
            mantissa, exponent = text_value.split('e', 1) if 'e' in text_value else text_value.split('E', 1)
            if '.' in mantissa:
                mantissa = mantissa.rstrip('0').rstrip('.')
            if mantissa in ('', '+', '-'):
                mantissa += '0'
            exp_sign = '+'
            exp_digits = exponent
            if exponent.startswith(('+', '-')):
                exp_sign = exponent[0]
                exp_digits = exponent[1:]
            exp_digits = exp_digits.lstrip('0') or '0'
            return f'{mantissa}E{exp_sign}{exp_digits}'
        try:
            numeric = Decimal(text_value)
        except (InvalidOperation, ValueError):
            return text_value
        if not numeric.is_finite():
            return text_value
        normalized = format(numeric.normalize(), 'f')
        if '.' in normalized:
            normalized = normalized.rstrip('0').rstrip('.')
        return normalized or '0'

    def _collect_single_values_from_parent(self, parent, texts: Dict[str, str]) -> List[EnumValueInfo]:
        if parent is None:
            return []
        values: List[EnumValueInfo] = []
        for sv in parent.findall('.//iodd:SingleValue', self.iodd_ns):
            raw_value = sv.get('value', 'N/A')
            display_value = self._format_enum_numeric_value(raw_value)
            name = self._resolve_text_value(sv.find('iodd:Name', self.iodd_ns), texts, display_value)
            description = self._resolve_text_value(sv.find('iodd:Description', self.iodd_ns), texts, '')
            values.append(EnumValueInfo(value=display_value, name=name, description=description))
        return values

    def _deduplicate_enum_values(self, values: List[EnumValueInfo]) -> List[EnumValueInfo]:
        seen = set()
        unique: List[EnumValueInfo] = []
        for entry in values:
            key = (entry.value, entry.name, entry.description)
            if key not in seen:
                seen.add(key)
                unique.append(entry)
        return unique

    def _format_value_list_text(self, values: List[EnumValueInfo], max_items: int = 8) -> str:
        if not values:
            return 'N/A'
        chunks = []
        for entry in values[:max_items]:
            part = f'{entry.value}={entry.name}'
            if entry.description:
                part += f' ({entry.description})'
            chunks.append(part)
        if len(values) > max_items:
            chunks.append('...')
        return ' | '.join(chunks)

    def _resolve_value_list(self, item, simple_dt, item_ref, texts: Dict[str, str]) -> Tuple[List[EnumValueInfo], str]:
        candidates = []
        if item is not None:
            candidates.append(item)
        if simple_dt is not None:
            candidates.append(simple_dt)
        if item_ref is not None:
            candidates.append(item_ref)
            variable_id = item_ref.get('variableId')
            if variable_id and variable_id in self.variable_map:
                variable = self.variable_map[variable_id]
                candidates.append(variable)
                datatype = variable.find('iodd:Datatype', self.iodd_ns)
                if datatype is not None:
                    candidates.append(datatype)
        for candidate in candidates:
            values = self._deduplicate_enum_values(self._collect_single_values_from_parent(candidate, texts))
            if values:
                return values, self._format_value_list_text(values)
        return [], 'N/A'

    def _resolve_processdata_datatype(self, section):
        datatype = section.find('iodd:Datatype', self.iodd_ns)
        if datatype is not None:
            return datatype
        datatype_ref = section.find('iodd:DatatypeRef', self.iodd_ns)
        if datatype_ref is None:
            return None
        datatype_id = datatype_ref.get('datatypeId')
        if not datatype_id:
            return None
        return self.datatype_map.get(datatype_id)

    def parse_process_data_section(self, direction: str, section, texts: Dict[str, str], total_bits: int) -> List[FieldInfo]:
        fields: List[FieldInfo] = []
        datatype = self._resolve_processdata_datatype(section)
        if datatype is None:
            raise ValueError('ProcessData-Datentyp fehlt / Missing ProcessData datatype.')
        dt_type = datatype.get(XSI_TYPE)
        record_items = datatype.findall('.//iodd:RecordItem', self.iodd_ns) if dt_type == 'RecordT' else datatype.findall('iodd:RecordItem', self.iodd_ns)
        if not record_items:
            raise ValueError('ProcessData ohne RecordItems wird noch nicht unterstuetzt / Scalar ProcessData is not supported yet.')
        if any(item.find('iodd:SimpleDatatype', self.iodd_ns) is None for item in record_items):
            raise ValueError('Verschachtelte oder referenzierte RecordItems werden noch nicht unterstuetzt / Nested or referenced RecordItems are not supported yet.')
        for item in sorted(record_items, key=lambda x: int(x.get('subindex', 0))):
            bit_offset_raw = int(item.get('bitOffset', '0'))
            subindex = int(item.get('subindex', '0'))
            name_elem = item.find('iodd:Name', self.iodd_ns)
            desc_elem = item.find('iodd:Description', self.iodd_ns)
            name_id = name_elem.get('textId') if name_elem is not None else 'N/A'
            desc_id = desc_elem.get('textId') if desc_elem is not None else ''
            simple_dt = item.find('iodd:SimpleDatatype', self.iodd_ns)
            data_type = simple_dt.get(XSI_TYPE, 'Unknown') if simple_dt is not None else 'Unknown'
            bit_length_attr = simple_dt.get('bitLength', '0') if simple_dt is not None else '0'
            bit_length = self.get_bit_length(data_type, bit_length_attr)
            item_ref = self._get_processdata_item_ref(direction, subindex)
            lower_value, upper_value = self._get_value_range(simple_dt)
            field_name = self.get_translated_or_original(name_id, texts, name_id)
            field_desc = self.get_translated_or_original(desc_id, texts, '')
            unit = self.get_unit_from_iodd_or_fallback(item, item_ref, field_name, data_type)
            gradient, offset = self._resolve_scaling(direction, subindex)
            enum_values, value_list_text = self._resolve_value_list(item, simple_dt, item_ref, texts)
            fields.append(FieldInfo(
                direction=direction,
                name=field_name,
                description=field_desc,
                data_type=data_type,
                unit=unit,
                subindex=subindex,
                bit_offset_raw=bit_offset_raw,
                bit_length=bit_length,
                telegram_bits=total_bits,
                lower_value=lower_value,
                upper_value=upper_value,
                enum_values=enum_values,
                value_list_text=value_list_text,
                gradient=gradient,
                offset=offset,
            ))
        return fields

    def get_bit_length(self, data_type, bit_length_attr):
        if data_type == 'Float32T':
            return 32
        if data_type in ['UIntegerT', 'IntegerT']:
            return int(bit_length_attr) if bit_length_attr not in ('', 'N/A') else 16
        if data_type == 'BooleanT':
            return 1
        try:
            return int(bit_length_attr)
        except Exception:
            return 1

    def get_unit_from_iodd_or_fallback(self, xml_elem, item_ref, name_text, data_type):
        unit = 'N/A'
        if xml_elem is not None:
            unit_elem = xml_elem.find('iodd:Unit', self.iodd_ns)
            if unit_elem is not None:
                unit_id = unit_elem.get('id') or unit_elem.get('unitCode') or unit_elem.get('unitId')
                if unit_id:
                    unit = UnitMapper.get_unit(unit_id)
        if unit == 'N/A' and item_ref is not None:
            unit = self._resolve_unit_from_ref(item_ref)
        if unit == 'N/A':
            unit = self.determine_unit(name_text, data_type)
        return unit

    def determine_unit(self, name, data_type):
        if data_type == 'BooleanT':
            return 'bool'
        return 'N/A'

    def update_device_info(self):
        collision_count = len((self.layout_in.collisions if self.layout_in else [])) + len((self.layout_out.collisions if self.layout_out else []))
        lines = [
            f"Device: {self.device_info.get('device_name', 'N/A')}",
            f"Product: {self.device_info.get('product_name', 'N/A')}",
            f"Vendor: {self.device_info.get('vendor', 'N/A')}",
            f"Family: {self.device_info.get('device_family', 'N/A')}",
            f"IODD: {self.device_info.get('file_path', '')}",
            (f"Kollisionen gesamt: {collision_count}" if self.current_ui_language == 'de' else f"Collisions total: {collision_count}"),
        ]
        self.info_text.delete('1.0', tk.END)
        self.info_text.insert('1.0', '\n'.join(lines))

    def update_tables(self):
        self._fill_tree(self.in_tree, self.layout_in.fields if self.layout_in else [])
        self._fill_tree(self.out_tree, self.layout_out.fields if self.layout_out else [])

    def _fill_tree(self, tree, fields: List[FieldInfo]):
        for item in tree.get_children():
            tree.delete(item)
        for field in fields:
            tree.insert('', 'end', values=(
                field.name,
                field.data_type,
                field.unit,
                field.lower_value,
                field.upper_value,
                field.value_list_text,
                field.description,
                BitLayoutBuilder.format_positions(field.raw_positions),
                BitLayoutBuilder.format_positions(field.logical_positions),
                BitLayoutBuilder.format_positions(field.mirrored_positions),
            ))

    def update_maps(self):
        mapping = {
            'in_raw': self.layout_in.raw_map if self.layout_in else [],
            'in_logical': self.layout_in.logical_map if self.layout_in else [],
            'in_mirrored': self.layout_in.mirrored_map if self.layout_in else [],
            'out_raw': self.layout_out.raw_map if self.layout_out else [],
            'out_logical': self.layout_out.logical_map if self.layout_out else [],
            'out_mirrored': self.layout_out.mirrored_map if self.layout_out else [],
        }
        for key, bit_map in mapping.items():
            widget = self.map_texts[key]
            widget.delete('1.0', tk.END)
            widget.insert('1.0', BitLayoutBuilder.format_map(bit_map) if bit_map else 'Keine Daten')

    def update_collisions(self):
        for item in self.collision_tree.get_children():
            self.collision_tree.delete(item)
        for direction, layout in [('IN', self.layout_in), ('OUT', self.layout_out)]:
            if not layout:
                continue
            for collision in layout.collisions:
                self.collision_tree.insert('', 'end', values=(direction, collision.map_name, collision.bit_position, ', '.join(collision.labels)))

    def export_csv_bundle(self):
        if not self.layout_in and not self.layout_out:
            _mb.showwarning(self.tr('msg_title_notice'), self.tr('msg_load_iodd_first'))
            return
        device = self.device_info.get('device_name', 'device')
        safe = ''.join(ch for ch in device if ch.isalnum() or ch in ('_', '-')).strip() or 'device'
        files_written = []
        try:
            if self.layout_in:
                files_written.extend(self._export_layout_csv(self.layout_in, safe))
            if self.layout_out:
                files_written.extend(self._export_layout_csv(self.layout_out, safe))
            self.status_var.set((f'CSV exportiert: {len(files_written)} Dateien' if self.current_ui_language == 'de'
                                 else f'CSV exported: {len(files_written)} files'))
            _mb.showinfo(self.tr('msg_title_export'),
                         self.tr('msg_csv_export_done').format(files='\n'.join(Path(p).name for p in files_written)))
        except Exception as exc:
            _mb.showerror(self.tr('msg_title_error'), self.tr('msg_csv_export_failed').format(error=exc))

    def _export_layout_csv(self, layout: TelegramLayout, safe_device: str) -> List[str]:
        files = []
        base = Path(self.downloads_path)
        prefix = f'{safe_device}_{layout.direction.lower()}'

        fields_path = base / f'{prefix}_fields.csv'
        with fields_path.open('w', newline='', encoding='utf-8-sig') as f:
            writer = csv.writer(f, delimiter=';')
            writer.writerow(['direction', 'name', 'subindex', 'bit_offset_raw', 'bit_length', 'logical_start', 'byte_range_raw', 'data_type', 'unit', 'lower_value', 'upper_value', 'value_list_text', 'enum_pairs', 'raw_positions', 'logical_positions', 'mirrored_positions', 'description'])
            for field in layout.fields:
                enum_pairs = '|'.join(
                    f'{e.value}={e.name}' if not e.description else f'{e.value}={e.name} ({e.description})'
                    for e in field.enum_values
                )
                writer.writerow([
                    field.direction, field.name, field.subindex, field.bit_offset_raw, field.bit_length,
                    field.logical_start, field.byte_range_raw, field.data_type, field.unit,
                    field.lower_value, field.upper_value, field.value_list_text, enum_pairs,
                    '|'.join(map(str, field.raw_positions)), '|'.join(map(str, field.logical_positions)),
                    '|'.join(map(str, field.mirrored_positions)), field.description,
                ])
        files.append(str(fields_path))

        bits_path = base / f'{prefix}_bits.csv'
        bit_rows = max(len(layout.raw_map), len(layout.logical_map), len(layout.mirrored_map))
        with bits_path.open('w', newline='', encoding='utf-8-sig') as f:
            writer = csv.writer(f, delimiter=';')
            writer.writerow(['bit_position', 'raw_label', 'logical_label', 'mirrored_label'])
            for i in range(bit_rows):
                writer.writerow([
                    i,
                    layout.raw_map[i] if i < len(layout.raw_map) else '.',
                    layout.logical_map[i] if i < len(layout.logical_map) else '.',
                    layout.mirrored_map[i] if i < len(layout.mirrored_map) else '.',
                ])
        files.append(str(bits_path))

        collisions_path = base / f'{prefix}_collisions.csv'
        with collisions_path.open('w', newline='', encoding='utf-8-sig') as f:
            writer = csv.writer(f, delimiter=';')
            writer.writerow(['direction', 'map_name', 'bit_position', 'labels'])
            for collision in layout.collisions:
                writer.writerow([layout.direction, collision.map_name, collision.bit_position, '|'.join(collision.labels)])
        files.append(str(collisions_path))
        return files

    def export_udt_bundle(self):
        if not self.layout_in and not self.layout_out:
            _mb.showwarning(self.tr('msg_title_notice'), self.tr('msg_load_iodd_first'))
            return
        try:
            created = self._export_udt_files()
            self.status_var.set((f'UDT exportiert: {len(created)} Dateien' if self.current_ui_language == 'de'
                                 else f'UDT exported: {len(created)} files'))
            _mb.showinfo(self.tr('msg_title_export'), self.tr('msg_udt_export_done').format(files='\n'.join(created))
                         + self._pqi_message([self._pqi_export_info()]))
        except Exception as exc:
            _mb.showerror(self.tr('msg_title_error'), self.tr('msg_udt_export_failed').format(error=exc))

    def _split_identifier_words(self, text_value: str) -> List[str]:
        normalized = unicodedata.normalize('NFKD', (text_value or '').strip())
        ascii_text = normalized.encode('ascii', 'ignore').decode('ascii')
        ascii_text = ''.join(ch if ch.isalnum() else ' ' for ch in ascii_text)
        buffer = []
        previous = ''
        for ch in ascii_text:
            if ch == ' ':
                if buffer and buffer[-1] != ' ':
                    buffer.append(' ')
                previous = ''
                continue
            if previous:
                boundary = (
                    (previous.islower() and ch.isupper()) or
                    (previous.isalpha() and ch.isdigit()) or
                    (previous.isdigit() and ch.isalpha())
                )
                if boundary and buffer and buffer[-1] != ' ':
                    buffer.append(' ')
            buffer.append(ch)
            previous = ch
        return [part for part in ''.join(buffer).split() if part]

    def _apply_naming_style(self, text_value: str, default_name: str = 'Field') -> str:
        style = self.naming_style_var.get() if self.naming_style_var.get() in self.naming_style_options else 'PascalCase'
        words = self._split_identifier_words(text_value)
        if not words:
            words = self._split_identifier_words(default_name) or ['Field']
        lowered = [word.lower() for word in words]
        if style == 'camelCase':
            result = lowered[0] + ''.join(word.capitalize() for word in lowered[1:])
        elif style == 'snake_case':
            result = '_'.join(lowered)
        elif style == 'Snake_Case':
            result = '_'.join(word.capitalize() for word in lowered)
        else:
            result = ''.join(word.capitalize() for word in lowered)
        if result and result[0].isdigit():
            prefix = {
                'PascalCase': 'Field',
                'camelCase': 'field',
                'snake_case': 'field',
                'Snake_Case': 'Field',
            }.get(style, 'Field')
            separator = '_' if style in ('snake_case', 'Snake_Case') else ''
            result = f'{prefix}{separator}{result}'
        return result or default_name

    def _prefix_for_field(self, data_type: str, bit_length: int) -> str:
        s7_type, _, is_array, _ = DataTypeMapper.map_iodd_to_s7(data_type, bit_length)
        if is_array:
            return 'arr'
        prefix_map = {
            'BOOL': 'x',
            'SINT': 'si',
            'USINT': 'usi',
            'INT': 'i',
            'UINT': 'ui',
            'DINT': 'di',
            'UDINT': 'udi',
            'LINT': 'li',
            'ULINT': 'uli',
            'REAL': 'r',
            'LREAL': 'lr',
            'BYTE': 'by',
        }
        return prefix_map.get(s7_type, 'val')

    def _format_udt_field_name(self, name: str, data_type: str = '', bit_length: int = 0, add_prefix: bool = False) -> str:
        base_name = self._apply_naming_style(name, 'Field')
        if not add_prefix or not self.use_type_prefix_var.get():
            return base_name
        prefix = self._prefix_for_field(data_type, bit_length)
        separator = '_' if self.naming_style_var.get() in ('snake_case', 'Snake_Case') else ''
        if not separator and base_name:
            # V2.8: Praefix + camelCase -> xSwitchPoint1 (vorher xswitchPoint1)
            base_name = base_name[0].upper() + base_name[1:]
        return f'{prefix}{separator}{base_name}'

    def _ensure_unique_identifier(self, candidate: str, used_names) -> str:
        # TIA identifiers must not differ only by case. Preserve prefix on suffixing.
        existing = {name.casefold() for name in used_names}
        result = candidate
        suffix = 2
        while result.casefold() in existing:
            result = f'{candidate}_{suffix}'
            suffix += 1
        used_names.add(result)
        return result

    def _sanitize_identifier(self, text_value: str) -> str:
        cleaned = ''.join(ch if ch.isalnum() else '_' for ch in (text_value or '').strip())
        cleaned = cleaned.strip('_')
        if not cleaned:
            return 'Device'
        if cleaned[0].isdigit():
            cleaned = f'Device_{cleaned}'
        return cleaned

    def _should_export_bitwise(self, field: FieldInfo) -> bool:
        if field.bit_length == 1:
            return True
        if 1 < field.bit_length < 8:
            return True
        if 8 < field.bit_length < 16:
            return True
        if field.logical_start % 8 != 0:
            return True
        if field.bit_length % 8 != 0:
            return True
        return False

    def _expand_udt_fields(self, layout: TelegramLayout):
        expanded = []
        grouped = self._affected_multibit_bytes(layout) if self.multibit_byte_mode_var.get() == 'byte' else set()
        for byte_no in sorted(grouped):
            name = self._format_udt_field_name(f'ProcessDataByte{byte_no}', 'UIntegerT', 8, add_prefix=True)
            expanded.append({
                'name': name, 'udt_bit_offset': byte_no * 8, 'bit_length': 8, 'data_type': 'ByteT',
                'unit': 'N/A', 'description': '', 'lower_value': 'N/A', 'upper_value': 'N/A',
                'value_list_text': 'N/A', 'enum_values': [], 'is_bit_part': False,
                'original_name': name, 'original_bit_idx': None,
                'force_comment': self._byte_layout_comment(layout, byte_no), 'force_type': 'BYTE',
            })
        for field in layout.fields:
            if grouped and {p // 8 for p in field.logical_positions} & grouped:
                continue
            base_name = self._format_udt_field_name(field.name, field.data_type, field.bit_length, add_prefix=True)
            common = {
                'gradient': field.gradient, 'offset': field.offset,
                'unit': field.unit, 'description': field.description, 'lower_value': field.lower_value,
                'upper_value': field.upper_value, 'value_list_text': field.value_list_text,
                'enum_values': field.enum_values, 'original_name': field.name,
            }
            if self._should_export_bitwise(field):
                if field.bit_length == 1 and field.mirrored_positions:
                    expanded.append(dict(common, name=base_name, udt_bit_offset=field.mirrored_positions[0], bit_length=1,
                                         data_type='BooleanT', is_bit_part=False, original_bit_idx=None))
                else:
                    for idx, udt_bit in enumerate(field.mirrored_positions):
                        logical_bit_idx = field.bit_length - 1 - idx
                        expanded.append(dict(common,
                                             name=self._format_udt_field_name(f'{field.name} Bit {logical_bit_idx}', 'BooleanT', 1, add_prefix=True),
                                             udt_bit_offset=udt_bit, bit_length=1, data_type='BooleanT',
                                             is_bit_part=True, original_bit_idx=logical_bit_idx))
            else:
                expanded.append(dict(common, name=base_name, udt_bit_offset=field.logical_start, bit_length=field.bit_length,
                                     data_type=field.data_type, is_bit_part=False, original_bit_idx=None))
        return sorted(expanded, key=lambda x: (x['udt_bit_offset'], x['name'].lower()))

    def _build_udt_attributes(self) -> str:
        accessible = 'True' if self.external_accessible_var.get() else 'False'
        visible = 'True' if self.external_accessible_var.get() and self.external_visible_var.get() else 'False'
        writable = 'True' if self.external_accessible_var.get() and self.external_writable_var.get() else 'False'
        return f" {{ ExternalAccessible := '{accessible}'; ExternalVisible := '{visible}'; ExternalWritable := '{writable}'}}"

    def _build_udt_comment(self, entry: dict) -> str:
        return self._build_comment_from_config(entry)

    def _make_not_used_bit_name(self, bit_offset: int, used_names=None) -> str:
        byte_no = bit_offset // 8
        bit_no = bit_offset % 8
        raw_base_name = f'NotUsedByte{byte_no}Bit{bit_no}'
        base_name = self._format_udt_field_name(raw_base_name, add_prefix=False)
        if used_names is None:
            return base_name
        return self._ensure_unique_identifier(base_name, used_names)

    def _validate_export_layout(self, layout: TelegramLayout):
        if layout.total_bits <= 0 or not layout.fields:
            raise ValueError('Leeres Prozessdatenlayout / Empty process-data layout.')
        occupied = set()
        for item in layout.fields:
            if (item.bit_length <= 0 or item.bit_offset_raw < 0 or
                    item.bit_offset_raw + item.bit_length > layout.total_bits):
                raise ValueError(f'Ungueltiger Bitbereich / Invalid bit range: {item.name}')
            positions = set(range(item.bit_offset_raw, item.bit_offset_raw + item.bit_length))
            if occupied & positions:
                raise ValueError(f'Ueberlappende Prozessdaten / Overlapping process data: {item.name}')
            occupied.update(positions)

    def _append_pqi_padding(self, lines, used_names, start_byte: int, pqi_byte: int):
        """Leere Bytes zwischen Geraetedaten und PQI. Im S7-Standardlayout beginnt ein ARRAY auf einem geraden Byte und
        belegt eine gerade Byteanzahl; daher ungerade Anfangs-/Endbytes als einzelnes BYTE, dazwischen ARRAY OF BYTE."""
        if pqi_byte <= start_byte:
            return
        lines.append(f' // Submodul mit {pqi_byte} Byte Eingangsdaten: leere Bytes {start_byte}..{pqi_byte - 1}. PQI-Position im TIA Portal pruefen.'
                     if self._export_lang() == 'de' else
                     f' // Submodule with {pqi_byte} input bytes: empty bytes {start_byte}..{pqi_byte - 1}. Verify the PQI position in TIA Portal.')

        def add(raw_name, type_text):
            name = self._ensure_unique_identifier(self._format_udt_field_name(raw_name, add_prefix=False), used_names)
            lines.append(f'  {name}{self._build_udt_attributes()} : {type_text};')

        current = start_byte
        if current % 2:
            add(f'NotUsedByte{current}', 'BYTE')
            current += 1
        pairs = (pqi_byte - current) // 2 * 2
        if pairs:
            add(f'NotUsedByte{current}To{current + pairs - 1}', f'ARRAY[0..{pairs - 1}] OF BYTE')
            current += pairs
        if current < pqi_byte:
            add(f'NotUsedByte{current}', 'BYTE')

    def _append_pqi_fields(self, lines, used_names, byte_no):
        # Image mapping: declaration order is bit 0 -> bit 7, not 7 -> 0.
        # PQI is master/port metadata, never a sensor ProcessDataOut field.
        lang = self._export_lang()   # V3.1: Exportsprache statt GUI-Sprache
        descriptions = {
            'de': [
                'Reserviert', 'Reserviert',
                'Aktualisierung des Data Storage: 0=keine Aktualisierung; 1=Aktualisierung erkannt, Data Storage aktualisiert und neues IO-Link Device Backup-Objekt verfuegbar',
                'Tausch des IO-Link Devices (Vergleich der Seriennummern): 0=kein Austausch erkannt; 1=Austausch erkannt',
                'Port-Status: 0=Port ueber Port-Funktion deaktiviert; 1=Port aktiviert',
                'Verfuegbarkeit des IO-Link Devices: 0=nicht verfuegbar; 1=verfuegbar, Zustand PREOPERATE oder OPERATE',
                'Fehler/Warnung vom IO-Link Device oder Port: 0=kein Fehler/keine Warnung; 1=Fehler/Warnung',
                'Status der Prozess-Eingangsdaten am IO-Link Port: 0=ungueltige Daten; 1=gueltige Daten',
            ],
            'en': [
                'Reserved', 'Reserved',
                'Data Storage update: 0=no update; 1=update detected, Data Storage updated and new IO-Link device backup object available',
                'IO-Link device replacement (serial number comparison): 0=no replacement detected; 1=replacement detected',
                'Port status: 0=port disabled via port function; 1=port enabled',
                'IO-Link device availability: 0=not available; 1=available, state PREOPERATE or OPERATE',
                'Error/warning from IO-Link device or port: 0=no error/no warning; 1=error/warning',
                'Process input data status at IO-Link port: 0=invalid data; 1=valid data',
            ],
        }
        labels = ('Reserved0', 'Reserved1', 'NewPar', 'SubstDev', 'PortActive', 'DevCom', 'DevErr', 'PQ')
        lines.append(f' // PQI - Port Qualifier Information, Byte {byte_no}')
        if self.pqi_format_var.get() == 'byte':
            name = self._ensure_unique_identifier(self._format_udt_field_name('PQI', 'UIntegerT', 8, add_prefix=True), used_names)
            comment = ('Port Qualifier Information als BYTE; Bit 7=PQ, 6=DevErr, 5=DevCom, 4=PortActive, 3=SubstDev, 2=NewPar, 1..0=reserviert'
                       if lang == 'de' else
                       'Port Qualifier Information as BYTE; bit 7=PQ, 6=DevErr, 5=DevCom, 4=PortActive, 3=SubstDev, 2=NewPar, 1..0=reserved')
            lines.append(f'  {name}{self._build_udt_attributes()} : BYTE; // {comment}')
            return
        for bit, label in enumerate(labels):
            name = self._format_udt_field_name(f'PQI_{label}', 'BooleanT', 1, add_prefix=True)
            name = self._ensure_unique_identifier(name, used_names)
            comment = descriptions.get(lang, descriptions['en'])[bit]
            lines.append(f'  {name}{self._build_udt_attributes()} : BOOL; // PQI Byte {byte_no} Bit {bit}: {comment}')

    def generate_udt_code(self, type_name: str, layout: TelegramLayout, description: str = '') -> str:
        self._validate_export_layout(layout)
        expanded = self._expand_udt_fields(layout)
        device_name = self.device_info.get('device_name', '')
        vendor = self.device_info.get('vendor', '')
        family = self.device_info.get('device_family', '')

        lines = [f'TYPE "{type_name}"', 'VERSION : 0.1']
        if device_name:
            lines.append(' // Device: ' + str(device_name).replace('\r', ' ').replace('\n', ' '))
        if vendor:
            lines.append(' // Vendor: ' + str(vendor).replace('\r', ' ').replace('\n', ' '))
        if family:
            lines.append(' // Family: ' + str(family).replace('\r', ' ').replace('\n', ' '))
        if description:
            lines.append(' // ' + str(description).replace('\r', ' ').replace('\n', ' '))
        lines.append(' STRUCT')

        current_bit = 0
        used_names = set()
        for entry in expanded:
            start_bit = int(entry['udt_bit_offset'])
            bit_length = int(entry['bit_length'])
            if start_bit < current_bit:
                raise ValueError('Ueberlappende UDT-Felder / Overlapping UDT fields.')
            while current_bit < start_bit:
                remaining = start_bit - current_bit
                if current_bit % 8 == 0 and remaining >= 8:
                    byte_no = current_bit // 8
                    byte_name = self._ensure_unique_identifier(self._format_udt_field_name(f'NotUsedByte{byte_no}', add_prefix=False), used_names)
                    lines.append(f'  {byte_name}{self._build_udt_attributes()} : BYTE;')
                    current_bit += 8
                else:
                    lines.append(f'  {self._make_not_used_bit_name(current_bit, used_names)}{self._build_udt_attributes()} : BOOL;')
                    current_bit += 1

            if entry.get('force_type'):
                type_str = entry['force_type']
            elif bit_length == 1:
                type_str = 'BOOL'
            else:
                tia_type, _, is_array, array_info = DataTypeMapper.map_iodd_to_s7(entry['data_type'], bit_length)
                if is_array:
                    nbytes, base_type = array_info
                    type_str = f'ARRAY[0..{nbytes - 1}] OF {base_type}'
                else:
                    type_str = tia_type

            comment = entry.get('force_comment') or self._build_udt_comment(entry)
            entry_name = self._ensure_unique_identifier(entry['name'], used_names)
            line = f'  {entry_name}{self._build_udt_attributes()} : {type_str};'
            if comment:
                line += ' // ' + comment.replace('\r', ' ').replace('\n', ' ')
            lines.append(line)
            current_bit = start_bit + bit_length

        while current_bit < layout.total_bits:
            remaining = layout.total_bits - current_bit
            if current_bit % 8 == 0 and remaining >= 8:
                byte_no = current_bit // 8
                byte_name = self._ensure_unique_identifier(self._format_udt_field_name(f'NotUsedByte{byte_no}', add_prefix=False), used_names)
                lines.append(f'  {byte_name}{self._build_udt_attributes()} : BYTE;')
                current_bit += 8
            else:
                lines.append(f'  {self._make_not_used_bit_name(current_bit, used_names)}{self._build_udt_attributes()} : BOOL;')
                current_bit += 1

        if self.with_pqi_var.get() and layout.direction == 'IN':
            # Complete the final process-data byte before appending PQI.
            while current_bit % 8:
                name = self._make_not_used_bit_name(current_bit, used_names)
                lines.append(f'  {name}{self._build_udt_attributes()} : BOOL;')
                current_bit += 1
            pqi_byte = self._pqi_byte_no(layout)
            self._append_pqi_padding(lines, used_names, current_bit // 8, pqi_byte)
            self._append_pqi_fields(lines, used_names, pqi_byte)

        lines.append(' END_STRUCT;')
        lines.append('END_TYPE')
        return '\n'.join(lines)


def main():
    root = tk.Tk()
    BitLayoutApp(root)
    root.mainloop()


if __name__ == '__main__':
    main()
