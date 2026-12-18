"""GUI-Verdrahtungstest ohne Bildschirm (Ersatz-Widgets). Prueft Aufbau, Layout-Positionen,
Zentrierung aller Popups und Bulk-Ansicht. Ersetzt KEINEN visuellen Test unter Windows."""
import importlib.util
import sys
import tempfile
import types
import unittest
from pathlib import Path
from unittest.mock import MagicMock

ROOT_GEOM = dict(x=100, y=50, w=1600, h=1000)
SCREEN = (2560, 1440)
created = []   # alle erzeugten Widgets: (klasse, widget)


class Var:
    def __init__(self, master=None, value=None, **kw): self._v = value; self._t = {}; self._n = 0
    def get(self): return self._v
    def set(self, v):
        self._v = v
        for cb in list(self._t.values()): cb()
    def trace_add(self, mode, cb): self._n += 1; self._t[self._n] = cb; return self._n
    def trace_remove(self, mode, tid): self._t.pop(tid, None)


def factory(kind):
    def make(*a, **k):
        w = MagicMock(name=kind); w._kind = kind; w._args = a; w._kw = k
        w.get_children.return_value = []; w.curselection.return_value = (); w.size.return_value = 0
        w.winfo_children.return_value = []
        w.winfo_rootx.return_value = ROOT_GEOM['x']; w.winfo_rooty.return_value = ROOT_GEOM['y']
        w.winfo_width.return_value = ROOT_GEOM['w']; w.winfo_height.return_value = ROOT_GEOM['h']
        w.winfo_reqwidth.return_value = 600; w.winfo_reqheight.return_value = 400
        w.winfo_screenwidth.return_value = SCREEN[0]; w.winfo_screenheight.return_value = SCREEN[1]
        created.append((kind, w)); return w
    return make


tk = types.ModuleType('tkinter'); ttk = types.ModuleType('tkinter.ttk')
for n in ('Tk', 'Toplevel', 'Text', 'Listbox', 'Canvas', 'Label'): setattr(tk, n, factory(n))
tk.StringVar = tk.BooleanVar = tk.IntVar = Var
tk.END = 'end'; tk.SUNKEN = 'sunken'; tk.FLAT = 'flat'
for n in ('Frame', 'Label', 'Button', 'Entry', 'Combobox', 'Checkbutton', 'Radiobutton', 'LabelFrame',
          'Notebook', 'Treeview', 'Scrollbar', 'Style'):
    setattr(ttk, n, factory('ttk.' + n))
fd = types.ModuleType('tkinter.filedialog'); mb = types.ModuleType('tkinter.messagebox')
for n in ('showinfo', 'showwarning', 'showerror'): setattr(mb, n, MagicMock())
fd.askopenfilenames = MagicMock(return_value=())
tk.ttk, tk.filedialog, tk.messagebox = ttk, fd, mb
sys.modules.update({'tkinter': tk, 'tkinter.ttk': ttk, 'tkinter.filedialog': fd, 'tkinter.messagebox': mb})

path = Path(__file__).with_name('IODD_to_UDT_Builder_V35.py')
spec = importlib.util.spec_from_file_location('gui_builder', path); m = importlib.util.module_from_spec(spec)
spec.loader.exec_module(m)


def toplevels():
    return [w for kind, w in created if kind == 'Toplevel']


def assert_centered(test, dialog):
    calls = [c.args[0] for c in dialog.geometry.call_args_list]
    test.assertTrue(calls, 'Popup ohne Positionierung')
    geo = calls[-1]
    size, _, pos = geo.rpartition('+')[0], None, geo
    parts = geo.replace('x', '+').split('+')
    if geo.startswith('+'):
        w, h = 600, 400; x, y = int(parts[1]), int(parts[2])
    else:
        w, h, x, y = map(int, parts)
    cx, cy = x + w // 2, y + h // 2
    test.assertAlmostEqual(cx, ROOT_GEOM['x'] + ROOT_GEOM['w'] // 2, delta=2)
    test.assertAlmostEqual(cy, ROOT_GEOM['y'] + ROOT_GEOM['h'] // 2, delta=2)
    return w, h


class GuiSmoke(unittest.TestCase):
    def setUp(self):
        created.clear()
        self.tmp = tempfile.TemporaryDirectory()
        orig = m.Path.home
        m.Path.home = staticmethod(lambda: Path(self.tmp.name))
        try:
            self.root = factory('Tk')()
            self.app = m.BitLayoutApp(self.root)
        finally:
            m.Path.home = orig
        self.app.comment_config_path = Path(self.tmp.name) / 'cfg.json'

    def tearDown(self): self.tmp.cleanup()

    def test_build_and_language_switch(self):
        self.app.set_ui_language('en'); self.app.set_ui_language('de')

    def test_layout_preview_below_separator_fields(self):
        self.app.preview_frame.grid.assert_called_with(row=2, column=0, columnspan=2, sticky='nsew', pady=(8, 0))

    def test_three_separate_groups(self):
        # V2.9: UDT-Kommentar, TIA Attribute und Export sind eigenstaendige Gruppen
        self.assertIs(self.app.comment_frame._args[0], self.app.builder_row)
        self.assertIs(self.app.udt_attr_frame._args[0], self.app.side_frame)
        self.assertIs(self.app.export_frame._args[0], self.app.side_frame)
        self.assertIs(self.app.side_frame._args[0], self.app.builder_row)
        self.assertEqual(self.app.comment_frame.grid.call_args.kwargs['column'], 0)
        self.assertEqual(self.app.side_frame.grid.call_args.kwargs['column'], 1)
        self.assertEqual(self.app.udt_attr_frame.grid.call_args.kwargs['row'], 0)
        self.assertEqual(self.app.export_frame.grid.call_args.kwargs['row'], 1)
        for kind, w in created:
            if w is self.app.separator_editor_frame:
                break
        self.assertIs(self.app.separator_editor_frame._args[0], self.app.comment_frame)

    def test_export_survives_comment_rebuild(self):
        self.app._refresh_comment_builder_ui()
        self.app.export_frame.destroy.assert_not_called()
        self.app.preview_frame.destroy.assert_not_called()

    def test_info_button_separate_from_language_frame(self):
        parent = self.app.tool_info_button._args[0]
        self.assertIsNot(parent, self.app.ui_language_frame)

    def test_messageboxes_get_main_window_as_parent(self):
        m._mb.showinfo('t', 'x')
        self.assertIs(mb.showinfo.call_args.kwargs['parent'], self.root)

    def test_popup_tool_info_centered(self):
        n = len(toplevels()); self.app.show_tool_info(); assert_centered(self, toplevels()[n])

    def test_popup_startup_notice_centered(self):
        self.app.startup_notice_shown = False; n = len(toplevels())
        self.app.show_startup_notice(); assert_centered(self, toplevels()[n])

    def test_disclaimer_in_startup_and_info(self):
        for lang in ('de', 'en'):
            self.app.current_ui_language = lang
            self.assertIn('not an official ifm product', self.app.tr('msg_startup_notice_bilingual'))
            self.assertIn('kein offizielles ifm-Produkt', self.app.tr('msg_startup_notice_bilingual'))
            self.assertEqual(self.app.tr('msg_startup_quit'), 'Beenden / Quit')
        self.assertIn('not an official ifm product', self.app._build_tool_info_text())

    def _open_disclaimer(self):
        self.app._disclaimer_accept = MagicMock()
        self.app.root.destroy.reset_mock()
        self.app.startup_notice_shown = False; n_w = len(created)
        self.app.show_startup_notice()
        new = created[n_w:]
        dialog = [w for k, w in new if k == 'Toplevel'][0]
        buttons = {w._kw.get('text'): w for k, w in new if k == 'ttk.Button'}
        return dialog, buttons, new

    def test_disclaimer_has_ack_and_quit_buttons(self):
        dialog, buttons, new = self._open_disclaimer()
        self.assertEqual(set(buttons), {'Beenden / Quit', 'Gelesen und verstanden / Read and understood'})
        self.assertFalse([w for k, w in new if k == 'ttk.Checkbutton'], 'kein Haken mehr im Disclaimer')

    def test_disclaimer_ack_button_closes_only_dialog(self):
        dialog, buttons, _ = self._open_disclaimer()
        buttons['Gelesen und verstanden / Read and understood']._kw['command']()
        dialog.destroy.assert_called()
        self.app._disclaimer_accept.assert_called_once()
        self.app.root.destroy.assert_not_called()

    def test_disclaimer_quit_button_closes_tool(self):
        dialog, buttons, _ = self._open_disclaimer()
        buttons['Beenden / Quit']._kw['command']()
        self.app.root.destroy.assert_called_once()
        self.app._disclaimer_accept.assert_not_called()

    def test_disclaimer_window_close_quits_tool(self):
        dialog, _, _ = self._open_disclaimer()
        dialog.protocol.call_args.args[1]()
        self.app.root.destroy.assert_called_once()
        self.app._disclaimer_accept.assert_not_called()

    def test_popup_language_prompt_centered(self):
        n = len(toplevels()); self.app._prompt_language_selection(['de', 'en'], 'en'); assert_centered(self, toplevels()[n])

    def test_popup_export_settings_centered_and_traces_removed(self):
        before = len(self.app.filename_separator_var._t)
        n = len(toplevels()); self.app.show_export_settings(); dialog = toplevels()[n]
        assert_centered(self, dialog)
        self.assertEqual(len(self.app.filename_separator_var._t), before + 1)
        self.app.filename_separator_lang_var.set('-')       # ungueltig -> wird bereinigt
        self.assertEqual(self.app.filename_separator_lang_var.get(), '')
        self.app.pqi_export_mode_var.set('without')
        close = dialog.protocol.call_args.args[1]; close()  # Abbrechen -> Werte zurueck
        self.assertEqual(len(self.app.filename_separator_var._t), before)
        self.assertEqual(self.app.pqi_export_mode_var.get(), 'both')
        self.assertEqual(self.app.filename_separator_lang_var.get(), '_')

    def test_separator_entries_between_checkboxes(self):
        n_widgets = len(created); self.app.show_export_settings()
        new = created[n_widgets:]
        order = [(w._kw.get('text') or ('SEP' if w._kw.get('textvariable') in (self.app.filename_separator_var, self.app.filename_separator_lang_var) else None),
                  w.grid.call_args.kwargs.get('column')) for k, w in new if k in ('ttk.Checkbutton', 'ttk.Entry') and w.grid.call_args
                 and w.grid.call_args.kwargs.get('row') == 1]
        seq = [t for t, c in sorted(order, key=lambda x: x[1]) if t in ('Herstellername', 'Sensorname', 'Sprache', 'SEP')]
        self.assertEqual(seq, ['Herstellername', 'SEP', 'Sensorname', 'SEP', 'Sprache'])

    def test_popup_bulk_centered_width_and_labels(self):
        langs = ['en', 'de', 'es', 'fr', 'it', 'ja', 'ko', 'pt', 'ru', 'zh']
        pkgs = [{'zip': 'ifm-0001BE.zip', 'main': 'a.xml', 'languages': {c: '' for c in langs},
                 'vendor': 'ifm electronic gmbh', 'product': 'PG1704', 'revision': '1.1'},
                {'zip': 'ifm-00069f.zip', 'main': 'b.xml', 'languages': {c: '' for c in langs if c != 'ru'},
                 'vendor': 'ifm electronic gmbh', 'product': 'SM6420', 'revision': '1.1'}]
        n = len(toplevels()); n_widgets = len(created)
        action, choices = self.app._select_bulk_languages(pkgs)
        self.assertEqual((action, choices), ('', []))
        w, h = assert_centered(self, toplevels()[n])
        toplevels()[n].protocol.call_args.args[1]()      # Fenster schliessen -> Traces entfernt
        self.assertEqual(len(self.app.filename_separator_var._t), 0)
        self.assertLessEqual(w, SCREEN[0] - 80); self.assertGreaterEqual(w, 900)
        texts = [wd._kw.get('text') for kind, wd in created[n_widgets:] if kind in ('ttk.Button', 'ttk.Label', 'ttk.LabelFrame', 'ttk.Radiobutton')]
        self.assertNotIn('In GUI laden', texts)
        for section in ('PQI – Port Qualifier Information', 'Zusammenhängende Mehrbit-Felder', 'Datei- und Typname'):
            self.assertIn(section, texts)
        self.assertGreaterEqual(h, 640)
        for code in ('EN', 'DE', 'ZH'):
            self.assertIn(code, texts)
        self.assertFalse([t for t in texts if isinstance(t, str) and t.startswith('Alle ')])
        for header in ('Hersteller', 'Produkt', 'IO-Link', 'PG1704', '1.1'):
            self.assertIn(header, texts)
        self.assertNotIn('Paket', texts)

    def test_bulk_width_capped_on_small_screen(self):
        global SCREEN
        old = SCREEN; SCREEN = (1280, 720)
        try:
            pkgs = [{'zip': 'x.zip', 'main': 'a.xml', 'languages': {f'l{i}': '' for i in range(30)},
                     'vendor': 'V' * 40, 'product': 'P' * 40, 'revision': '1.1'}]
            n = len(toplevels()); self.app._select_bulk_languages(pkgs)
            geo = toplevels()[n].geometry.call_args.args[0]; w = int(geo.split('x')[0])
            self.assertLessEqual(w, 1280 - 80)
        finally:
            SCREEN = old

    def test_bulk_result_view_clears_details(self):
        self.app._show_bulk_result([{'vendor': 'ifm', 'product': 'PG1704', 'revision': '1.1', 'language': 'de',
                                     'files': ['a.udt'], 'error': ''},
                                    {'vendor': 'ifm', 'product': 'SM6420', 'revision': '1.1', 'language': 'en',
                                     'files': [], 'error': 'kaputt'}])
        inserted = self.app.info_text.insert.call_args.args[1]
        self.assertIn('PG1704', inserted); self.assertIn('SM6420', inserted); self.assertIn('FEHLER: kaputt', inserted)
        self.assertIsNone(self.app.layout_in)
        self.assertIn('Bulk-Export', self.app.in_tree.insert.call_args.kwargs['values'][0])

    def test_browse_routes_multiple_zips_to_bulk(self):
        called = {}
        self.app._handle_zip_files = lambda p: called.setdefault('paths', p)
        fd.askopenfilenames.return_value = ('x/A.zip', 'x/B.zip')
        self.app.browse_files()
        self.assertEqual(called['paths'], ['x/A.zip', 'x/B.zip'])
        self.assertIs(fd.askopenfilenames.call_args.kwargs['parent'], self.root)

    # ---- V2.8
    def test_window_title_without_underscores(self):
        self.root.title.assert_called_with('IODD to UDT Builder')
    def test_export_column_is_one_third(self):
        calls = {c.args[0]: c.kwargs for c in self.app.builder_row.columnconfigure.call_args_list}
        self.assertEqual((calls[0]['weight'], calls[1]['weight']), (2, 1))
        self.assertEqual(calls[0]['uniform'], calls[1]['uniform'])

    def test_naming_example_updates_in_gui(self):
        self.assertEqual(self.app.naming_example_var.get(), 'z. B. SwitchPoint1, Temperature')
        self.app.use_type_prefix_var.set(True); self.app._on_prefix_option_changed()
        self.assertEqual(self.app.naming_example_var.get(), 'z. B. xSwitchPoint1, iTemperature')
        self.app.naming_style_var.set('camelCase'); self.app._on_naming_style_changed()
        self.assertEqual(self.app.naming_example_var.get(), 'z. B. xSwitchPoint1, iTemperature')
    def test_download_wait_is_toggle(self):
        self.app._candidate_download_files = lambda: []
        self.app.wait_for_ioddfinder_download()
        self.assertIsNotNone(self.app._download_wait)
        self.app.wait_download_button.configure.assert_called_with(text='Warten abbrechen')
        self.app.wait_for_ioddfinder_download()        # zweiter Klick beendet
        self.assertIsNone(self.app._download_wait)
        self.app.wait_download_button.configure.assert_called_with(text='Auf neuen Download warten')
        self.root.after_cancel.assert_called()
    def test_download_timeout_shows_exactly_one_popup(self):
        self.app._candidate_download_files = lambda: []
        self.app._find_new_download = lambda *a: None
        mb.showinfo.reset_mock()
        self.app.wait_for_ioddfinder_download()
        self.app.open_ioddfinder_browser()             # darf keine zweite Ueberwachung starten
        for call in self.root.after.call_args_list:
            if call.args and getattr(call.args[1], '__name__', '') == '_start_download_wait':
                call.args[1]()
        self.app._download_wait['start'] -= self.app.DOWNLOAD_TIMEOUT_S + 1
        self.app._poll_download(); self.app._poll_download(); self.app._poll_download()
        self.assertEqual(mb.showinfo.call_count, 1)
        self.assertIsNone(self.app._download_wait)
    def test_download_found_routes_to_processing(self):
        found = Path(self.tmp.name) / 'x.zip'
        self.app._candidate_download_files = lambda: []
        self.app._find_new_download = lambda *a: found
        handled = []
        self.app._prepare_download_content = lambda p: handled.append(p)
        self.app.wait_for_ioddfinder_download()
        self.assertEqual(handled, [found]); self.assertIsNone(self.app._download_wait)

    # ---- V3.0
    def test_udt_export_settings_button(self):
        b = self.app.export_settings_button
        self.assertEqual(b._kw.get('style'), 'AccentOutline.TButton')
        self.assertIs(b._args[0], self.app.export_frame)               # eigene Zeile im Export-Rahmen
        self.assertEqual(b.grid.call_args.kwargs['row'], 4)
        self.assertLess(b.grid.call_args.kwargs['row'], self.app.export_udt_button.grid.call_args.kwargs['row'])
        self.app.set_ui_language('de'); b.configure.assert_called_with(text='UDT-Export-Einstellungen')
        self.app.set_ui_language('en'); b.configure.assert_called_with(text='UDT export settings')
    def test_settings_dialog_title(self):
        n = len(toplevels()); self.app.show_export_settings()
        toplevels()[n].title.assert_called_with('UDT-Export-Einstellungen')
    def test_language_prompt_bilingual(self):
        self.app.set_ui_language('de'); n = len(toplevels())
        self.app._prompt_language_selection(['de', 'en'], 'en')
        toplevels()[n].title.assert_called_with('IODD-Sprache')

    # ---- V3.2
    def test_gui_starts_with_default_config(self):
        a = self.app
        self.assertEqual(a.pqi_export_mode_var.get(), 'both'); self.assertEqual(a.filename_prefix_var.get(), 'type_')
        self.assertEqual(a.comment_config['parts'], ['unit', 'description', 'range', 'values', 'data_type', 'scaling'])
        self.assertEqual(a.comment_config['separators'], [' ', ' | ', ' | ', ' | ', ' | '])
        self.assertIn('Scaling: value × 0.1', a.comment_preview_var.get())   # ohne IODD: Exportsprache en


    # ---- V3.4: STEP 7 Symboltabelle
    def test_s7_button_next_to_excel(self):
        b = self.app.export_s7_button
        self.assertIs(b._args[0], self.app.export_excel_button._args[0])
        self.assertEqual(b.grid.call_args.kwargs['column'], 2)
        self.assertEqual(b._kw['command'], self.app.show_s7_symbol_export)
        self.app.set_ui_language('en'); b.configure.assert_called_with(text='STEP 7 symbols')
        self.app.set_ui_language('de'); b.configure.assert_called_with(text='STEP 7 Symbole')

    def _open_s7_dialog(self):
        self.app.layout_in = m.TelegramLayout('IN', 16); self.app.layout_out = None
        self.app.export_s7_symbols = MagicMock(return_value=['x_S7_Symbole.xlsx', 'x_S7_Symbole.sdf'])
        n_w = len(created); self.app.show_s7_symbol_export()
        new = created[n_w:]
        dialog = [w for k, w in new if k == 'Toplevel'][0]
        buttons = {w._kw.get('text'): w for k, w in new if k == 'ttk.Button'}
        return dialog, buttons

    def test_s7_dialog_centered_and_exports(self):
        dialog, buttons = self._open_s7_dialog()
        assert_centered(self, dialog)
        dialog.title.assert_called_with('STEP 7 Symboltabelle (SIMATIC Manager V5.7)')
        self.app.s7_start_in_var.set('256'); self.app.s7_prefix_var.set(' B1_ ')
        buttons['Exportieren']._kw['command']()
        self.app.export_s7_symbols.assert_called_once_with(256, 0, 'de', 'B1_')
        dialog.destroy.assert_called()

    def test_s7_dialog_rejects_invalid_start(self):
        dialog, buttons = self._open_s7_dialog()
        mb.showerror.reset_mock()
        self.app.s7_start_in_var.set('70000')
        buttons['Exportieren']._kw['command']()
        self.app.export_s7_symbols.assert_not_called(); mb.showerror.assert_called_once()

    def test_s7_without_iodd_only_warns(self):
        self.app.layout_in = self.app.layout_out = None
        mb.showwarning.reset_mock(); n = len(toplevels())
        self.app.show_s7_symbol_export()
        self.assertEqual(len(toplevels()), n); mb.showwarning.assert_called_once()

    def test_s7_button_in_bulk_popup(self):
        pkgs = [{'zip': 'x.zip', 'main': 'a.xml', 'languages': {'en': ''}, 'vendor': 'ifm', 'product': 'PG1704', 'revision': '1.1'}]
        n_w = len(created)
        self.app._select_bulk_languages(pkgs)
        new = created[n_w:]
        self.assertFalse([w for k, w in new if k == 'ttk.Checkbutton' and 'STEP 7' in str(w._kw.get('text'))])
        buttons = {w._kw.get('text'): w for k, w in new if k == 'ttk.Button'}
        s7 = buttons['STEP 7 Symbole exportieren (SIMATIC Manager)']
        self.assertEqual(s7._kw.get('style'), 'AccentOutline.TButton')
        self.assertEqual(buttons['Ausgewählte UDTs exportieren']._kw.get('style'), 'Accent.TButton')
        for text in ('STEP 7 Symbole exportieren (SIMATIC Manager)', 'Ausgewählte UDTs exportieren', 'EN', 'Alles', 'Nichts'):
            events = [c.args[0] for c in buttons[text].bind.call_args_list]
            self.assertIn('<Enter>', events, text); self.assertIn('<Leave>', events, text)
        states = [c.kwargs.get('state') for c in s7.configure.call_args_list]
        self.assertTrue(states and states[-1] == 'normal')    # an die Auswahlzahl gekoppelt wie der UDT-Button

    # ---- V3.5: PQI-Position und Master-/Submodul-Tabelle
    SUBS = [{'name': 'IO-Link 4 I Byte + PQI', 'input': 4, 'output': 0, 'pqi_byte': 4},
            {'name': 'IO-Link 8 I / 2 O Byte + PQI', 'input': 8, 'output': 2, 'pqi_byte': 8}]
    DEVS = [{'main': 'x/A.xml', 'vendor': 'ifm', 'product': 'A', 'in_bits': 24, 'out_bits': 0},
            {'main': 'x/B.xml', 'vendor': 'ifm', 'product': 'B', 'in_bits': 72, 'out_bits': 0},
            {'main': 'x/C.xml', 'vendor': 'ifm', 'product': 'C', 'in_bits': 0, 'out_bits': 8}]

    def _open_table(self, devices):
        self.app.gsdml_catalog = {'AL16xx': {'family': 'AL16xx', 'masters': {'AL1602': self.SUBS}}}
        n = len(created); closed = []; self.app.show_pqi_master_table(devices, on_close=lambda: closed.append(1)); new = created[n:]
        dialog = [w for k, w in new if k == 'Toplevel'][0]; boxes = [w for k, w in new if k == 'ttk.Combobox']
        buttons = {w._kw.get('text'): w._kw['command'] for k, w in new if k == 'ttk.Button'}
        return dialog, boxes, buttons, closed

    def test_master_table_select_apply_and_reopen(self):
        dialog, boxes, buttons, closed = self._open_table(self.DEVS[:1] + self.DEVS[2:])
        assert_centered(self, dialog); self.assertEqual(len(boxes), 3)      # alle + Master/Submodul A; C ohne Eingang
        all_box, master, sub = boxes
        all_box._kw['textvariable'].set('AL16xx – AL1602'); all_box.bind.call_args.args[1](None)
        self.assertEqual(master._kw['textvariable'].get(), 'AL16xx – AL1602')
        self.assertEqual(sub._kw['textvariable'].get(), 'IO-Link 4 I Byte + PQI')      # kleinstes passendes
        sub._kw['textvariable'].set('IO-Link 8 I / 2 O Byte + PQI'); buttons['Übernehmen']()
        self.assertEqual(self.app.pqi_submodule_choice, {'a.xml': {'master': 'AL16xx – AL1602',
                         'submodule': 'IO-Link 8 I / 2 O Byte + PQI', 'pqi_byte': 8}}); self.assertEqual(closed, [1])
        _, boxes, buttons, _ = self._open_table(self.DEVS[:1])
        self.assertEqual(boxes[2]._kw['textvariable'].get(), 'IO-Link 8 I / 2 O Byte + PQI')
        boxes[1]._kw['textvariable'].set('– Einstellung verwenden –'); boxes[1].bind.call_args.args[1](None); buttons['Übernehmen']()
        self.assertEqual(self.app.pqi_submodule_choice, {})

    def test_master_table_rejects_device_without_match(self):
        dialog, boxes, buttons, closed = self._open_table(self.DEVS); mb.showerror.reset_mock()
        boxes[0]._kw['textvariable'].set('AL16xx – AL1602'); boxes[0].bind.call_args.args[1](None)
        buttons['Übernehmen'](); self.assertIn('B', mb.showerror.call_args.args[1])
        self.assertEqual((self.app.pqi_submodule_choice, closed), ({}, [])); buttons['Abbrechen'](); self.assertEqual(closed, [1])

    def test_master_table_without_device_warns(self):
        mb.showwarning.reset_mock(); n = len(toplevels()); self.app.show_pqi_master_table([])
        self.assertEqual(len(toplevels()), n); mb.showwarning.assert_called_once()

    def test_gsdml_import_is_remembered_without_saving_open_settings(self):
        import json
        g = Path(self.tmp.name) / 'GSDML-V2.43-ifm-AL99xx-20260714.xml'; g.write_text('x', encoding='utf-8')
        old = m.load_gsdml_file; m.load_gsdml_file = lambda path: [{'family': 'AL99xx', 'masters': {'AL9999': self.SUBS}}]
        fd.askopenfilenames.return_value = (str(g),)
        try:
            _, boxes, buttons, _ = self._open_table(self.DEVS[:1]); self.app.pqi_export_mode_var.set('without')
            buttons['GSDML importieren …']()
        finally:
            m.load_gsdml_file = old; fd.askopenfilenames.return_value = ()
        cfg = json.loads(self.app.comment_config_path.read_text(encoding='utf-8'))
        self.assertEqual((cfg['gsdml_files'], cfg['pqi_export_mode']), ([str(g)], 'both'))
        self.assertIn('AL99xx – AL9999', boxes[0].configure.call_args.kwargs['values'])

    def test_pqi_position_panel_and_cancel_restores(self):
        for opener in (self.app.show_export_settings,
                       lambda: self.app._select_bulk_languages([{'zip': 'x.zip', 'main': 'a.xml', 'languages': {'en': ''}, 'vendor': 'ifm',
                                                                 'product': 'P', 'revision': '1.1', 'in_bits': 24, 'out_bits': 0}])):
            n, n_w = len(toplevels()), len(created); opener(); new = created[n_w:]
            texts = [str(w._kw.get('text')) for _, w in new]
            for expected in ('PQI-Position (Eingangslänge des Submoduls im TIA Portal)', 'Automatisch', 'Master / Submodul je Gerät (GSDML) …'):
                self.assertIn(expected, texts)
            self.assertTrue(any('PQI-Position unbedingt prüfen' in t for t in texts))
            self.app.pqi_input_mode_var.set('fixed'); self.app.pqi_input_length_var.set('16')
            self.app.pqi_submodule_choice['a.xml'] = {'master': 'm', 'submodule': 's', 'pqi_byte': 8}
            toplevels()[n].protocol.call_args.args[1]()
            self.assertEqual((self.app.pqi_input_mode_var.get(), self.app.pqi_input_length_var.get(), self.app.pqi_submodule_choice), ('auto', '8', {}))
            self.assertEqual(len(self.app.pqi_input_mode_var._t), 0)

    def test_card_styles_only_inside_groups_and_title_text(self):
        class W:
            def __init__(self, kind, *children, style='', text=''):
                self.kind, self.children, self.opt = kind, children, {'style': style, 'text': text}
            def winfo_children(self): return self.children
            def winfo_class(self): return self.kind
            def winfo_exists(self): return True
            def cget(self, key): return self.opt[key]
            def configure(self, **kw): self.opt.update(kw)
        inner = W('TLabel', style='Hint.TLabel'); button = W('TButton', style='Accent.TButton')
        group = W('TLabelframe', W('TFrame', inner), button, text='Export'); group.card_title = W('TLabel', style='CardTitle.TLabel')
        outside = W('TLabel'); root = W('Tk', group, outside)
        for _ in range(2):      # mehrfacher Aufruf aendert nichts weiter
            m._apply_card_styles(root)
            self.assertEqual((inner.opt['style'], button.opt['style'], outside.opt['style']), ('Card.Hint.TLabel', 'Accent.TButton', ''))
            self.assertEqual(group.card_title.opt['text'], 'Export')
        group.opt['text'] = 'English'; m._apply_card_styles(root); self.assertEqual(group.card_title.opt['text'], 'English')

if __name__ == '__main__':
    unittest.main(verbosity=2)
