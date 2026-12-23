"""Kern-Regressionstests IODD to UDT Builder V3.5 (ohne Bildschirm; Tk-Import wird bei Bedarf ersetzt)."""
import importlib.util
import sys
import tempfile
import types
import unittest
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

try:
    import tkinter  # noqa: F401
except ImportError:
    tk = types.ModuleType('tkinter'); tk.Tk = object
    ttk = types.ModuleType('tkinter.ttk'); ttk.Frame = object; tk.ttk = ttk
    for name in ('filedialog', 'messagebox'):
        sub = types.ModuleType('tkinter.' + name); setattr(tk, name, sub); sys.modules['tkinter.' + name] = sub
    sys.modules['tkinter'] = tk; sys.modules['tkinter.ttk'] = ttk

path = Path(__file__).with_name('IODD_to_UDT_Builder_V35.py')
spec = importlib.util.spec_from_file_location('builder', path)
m = importlib.util.module_from_spec(spec); sys.modules['builder'] = m; spec.loader.exec_module(m)
m.messagebox.showinfo = lambda *a, **k: None
m.messagebox.showerror = lambda *a, **k: None


class Var:
    def __init__(self, value=None): self.value = value
    def get(self): return self.value
    def set(self, value): self.value = value


def app(pqi=False, lang='de', style='PascalCase', prefix=False):
    a = m.BitLayoutApp.__new__(m.BitLayoutApp)
    a.with_pqi_var = Var(pqi)
    a.pqi_export_mode_var = Var('with' if pqi else 'without')
    a.pqi_format_var = Var('bits'); a.multibit_byte_mode_var = Var('bits')
    a.pqi_input_mode_var = Var(m.BitLayoutApp.DEFAULT_CONFIG['pqi_input_mode']); a.pqi_input_length_var = Var('8')
    a.pqi_submodule_choice = {}; a.gsdml_catalog = {}; a.gsdml_loaded_paths = set()
    a.filename_prefix_var = Var('type'); a.filename_separator_var = Var('_'); a.filename_separator_lang_var = Var('_')
    a.filename_vendor_var = Var(True); a.filename_sensor_var = Var(True); a.filename_language_var = Var(True)
    a.current_ui_language = lang
    a.naming_style_options = ('PascalCase', 'camelCase', 'snake_case', 'Snake_Case')
    a.naming_style_var = Var(style); a.use_type_prefix_var = Var(prefix); a.unit_brackets_var = Var(True)
    a.external_accessible_var = Var(False); a.external_visible_var = Var(False); a.external_writable_var = Var(False)
    a.comment_part_labels = dict.fromkeys(('unit', 'original_name', 'original_name_bit', 'description', 'range',
                                           'values', 'data_type', 'export_name', 'scaling'))
    a.default_comment_parts = list(m.BitLayoutApp.DEFAULT_COMMENT_PARTS)  # echte Standardwerte, kein Stub
    a.default_comment_separators = list(m.BitLayoutApp.DEFAULT_CONFIG['separators']); a.default_separator = ' | '
    a.comment_config = a._normalize_comment_config({})
    a.device_info = {}; a.iodd_ns = dict(m.IODD_NS); a.current_language_code = 'en'
    a.translation_map = {}; a.use_embedded_language_texts = False; a.datatype_map = {}
    a.ui_texts = {'de': {}, 'en': {}}
    return a


def layout(direction='IN', bits=16, length=16, offset=0, **kw):
    f = m.FieldInfo(direction, 'Temperature', 'Value', 'IntegerT', '°C', 1, offset, length, bits, **kw)
    return m.BitLayoutBuilder.build_layout(direction, bits, [f])


NS = 'http://www.io-link.com/IODD/2010/10'


def iodd_xml(name='PG1704', vendor='ifm electronic gmbh', rev='V1.1', gradient='0.1'):
    return f"""<IODevice xmlns="{NS}" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><ProfileBody>
<DeviceIdentity vendorName="{vendor}" deviceId="1"><DeviceName textId="TN"/>
<DeviceVariantCollection><DeviceVariant productId="{name}"><ProductName textId="TN"/></DeviceVariant></DeviceVariantCollection></DeviceIdentity>
<DeviceFunction><ProcessDataCollection><ProcessData>
<ProcessDataIn bitLength="16" id="P"><Datatype xsi:type="RecordT" bitLength="16">
<RecordItem subindex="1" bitOffset="0"><SimpleDatatype xsi:type="IntegerT" bitLength="16"/><Name textId="T1"/></RecordItem>
</Datatype></ProcessDataIn></ProcessData></ProcessDataCollection>
<UserInterface><MenuCollection><Menu id="M1">
<RecordItemRef variableId="V_ProcessDataInput" subindex="1" gradient="1" offset="0"/>
<RecordItemRef variableId="V_ProcessDataInput" subindex="1" gradient="{gradient}" offset="0" unitCode="1001"/>
</Menu></MenuCollection></UserInterface></DeviceFunction></ProfileBody>
<CommNetworkProfile xsi:type="IOLinkCommNetworkProfileT" iolinkRevision="{rev}"/>
<ExternalTextCollection><PrimaryLanguage xml:lang="en"><Text id="T1" value="Temperature"/><Text id="TN" value="{name}"/></PrimaryLanguage></ExternalTextCollection></IODevice>"""


def make_zip(folder, stem, langs=('de', 'fr'), **kw):
    p = Path(folder) / f'{stem}.zip'
    with zipfile.ZipFile(p, 'w') as z:
        z.writestr(f'{stem}.xml', iodd_xml(name=stem, **kw))
        for code in langs:
            z.writestr(f'{stem}-{code}.xml', iodd_xml(name=stem, **kw))
    return p


def bulk_app(folder):
    a = app(); a.cache_dir = Path(folder) / 'cache'; a.cache_dir.mkdir(); a.downloads_path = folder
    a.iodd_file_path = Var(''); a.translation_file_path = Var(''); a.language_var = Var('')
    a.language_combo = {}; a.status_var = Var(''); a._refresh_views = lambda: None
    a.shown_bulk = None
    a._show_bulk_result = lambda results: setattr(a, 'shown_bulk', results)
    return a


class Core(unittest.TestCase):
    def test_syntax(self): compile(path.read_text(encoding='utf-8'), str(path), 'exec')

    # ---- Einheiten (IODD-StandardUnitDefinitions1.1)
    def test_unit_codes_match_official_list(self):
        expected = {'1001': '°C', '1006': "'", '1302': 'mS/cm', '1349': 'm³/h', '1352': 'L/min', '1417': '1/J·m³',
                    '1419': 'm³/C', '1422': 'pH', '1423': 'ppm', '1520': 'kl/d', '1552': 'µS/cm', '1563': 'ml/min',
                    '1590': 'm³/h normal', '1611': 'Pag', '1634': 'hl/min', '1635': 'hl/h', '1658': 'g',
                    '1691': '°/s', '1719': 'nS/cm', '1997': ''}
        for code, unit in expected.items():
            self.assertEqual(m.UnitMapper.get_unit(code), unit, code)
    def test_unassigned_unit_codes_stay_visible(self):
        for code in ('1418', '1521', '1550', '1565', '1571'):
            self.assertEqual(m.UnitMapper.get_unit(code), f'Unit_{code}')

    # ---- PQI
    def test_pqi_off(self): self.assertNotIn('PQI', app().generate_udt_code('T', layout()))
    def test_pqi_bits_order(self):
        rows = [r for r in app(True).generate_udt_code('T', layout()).splitlines() if '// PQI Byte' in r]
        self.assertEqual(len(rows), 8)
        for bit, (row, label) in enumerate(zip(rows, ('reserved0', 'reserved1', 'newpar', 'substdev', 'portactive', 'devcom', 'deverr', 'pq'))):
            self.assertIn(f'Byte 2 Bit {bit}:', row); self.assertIn(label, row.split('{')[0].lower())
    def test_pqi_only_in(self): self.assertNotIn('PQI', app(True).generate_udt_code('T', layout('OUT')))
    def test_pqi_byte(self):
        a = app(True); a.pqi_format_var.set('byte')
        self.assertEqual(a.generate_udt_code('T', layout()).count('Port Qualifier Information as BYTE'), 1)
        a.current_language_code = 'de'
        self.assertEqual(a.generate_udt_code('T', layout()).count('Port Qualifier Information als BYTE'), 1)
    def test_pqi_partial_byte(self): self.assertIn('PQI Byte 2 Bit 0:', app(True).generate_udt_code('T', layout(bits=10, length=10)))

    # ---- Validierung
    def test_overlap_rejected(self):
        l = layout(); l.fields.append(l.fields[0])
        with self.assertRaises(ValueError): app().generate_udt_code('T', l)
    def test_out_of_range_rejected(self):
        with self.assertRaises(ValueError): app().generate_udt_code('T', layout(length=17))
    def test_case_insensitive_unique(self): self.assertEqual(app()._ensure_unique_identifier('Value', {'VALUE'}), 'Value_2')
    def test_trailing_reserve_attributes(self):
        self.assertIn("ExternalWritable := 'False'} : BYTE;", app().generate_udt_code('T', layout(bits=24, length=16, offset=8)))
    def test_zip_traversal_rejected(self):
        with tempfile.TemporaryDirectory() as d:
            a = bulk_app(d); p = Path(d) / 'bad.zip'
            with zipfile.ZipFile(p, 'w') as z: z.writestr('../escape.xml', '<root/>')
            with self.assertRaises(ValueError): a._discover_zip_package(p)

    # ---- Mehrbit-Regel (Nutzerbeispiel)
    def mixed(self):
        f = [m.FieldInfo('IN', 'Ssc21Temp', '', 'BooleanT', 'bool', 1, 8, 1, 16),
             m.FieldInfo('IN', 'Ssc22Temp', '', 'BooleanT', 'bool', 2, 9, 1, 16),
             m.FieldInfo('IN', 'Geratestatus', '', 'UIntegerT', 'N/A', 3, 12, 3, 16, value_list_text='0=OK | 1=Wartung'),
             m.FieldInfo('IN', 'PdoutInvalid', '', 'BooleanT', 'bool', 4, 15, 1, 16),
             m.FieldInfo('IN', 'NextByte', '', 'UIntegerT', 'N/A', 5, 0, 8, 16)]
        return m.BitLayoutBuilder.build_layout('IN', 16, f)
    def test_independent_bools_no_byte(self):
        f = [m.FieldInfo('IN', f'B{i}', '', 'BooleanT', 'bool', i, 7 - i, 1, 8) for i in range(8)]
        a = app(); a.multibit_byte_mode_var.set('byte')
        self.assertNotIn(': BYTE;', a.generate_udt_code('T', m.BitLayoutBuilder.build_layout('IN', 8, f)))
    def test_multibit_groups_only_affected_byte(self):
        a = app(); a.current_language_code = 'de'; a.multibit_byte_mode_var.set('byte'); code = a.generate_udt_code('T', self.mixed())
        self.assertEqual(code.count(': BYTE;'), 1); self.assertIn('NextByte', code)
        for t in ('Bit 0: Ssc21Temp', 'Bit 2: Nicht verwendet', 'Bit 4: Geratestatus Bit 0', 'Bit 7: PdoutInvalid', 'Values: 0=OK ; 1=Wartung'):
            self.assertIn(t, code)
    def test_multibit_bits_mode_order(self):
        decl = [l.split('{')[0].strip() for l in app().generate_udt_code('T', self.mixed()).splitlines() if ': BOOL;' in l]
        self.assertEqual(decl[:8], ['Ssc21Temp', 'Ssc22Temp', 'NotUsedByte0Bit2', 'NotUsedByte0Bit3',
                                    'GeratestatusBit0', 'GeratestatusBit1', 'GeratestatusBit2', 'PdoutInvalid'])

    # ---- V2.6: Trennzeichen Dateiname
    def named(self, sep='_', vendor=True, sensor=True, lang=True, prefix='type', sep2=None):
        a = app(); a.device_info = {'vendor_name_raw': 'ifm electronic gmbh', 'device_name': 'SM6420'}
        a.filename_separator_var.set(sep); a.filename_separator_lang_var.set(sep if sep2 is None else sep2); a.filename_vendor_var.set(vendor); a.filename_sensor_var.set(sensor)
        a.filename_language_var.set(lang); a.filename_prefix_var.set(prefix); return a
    def test_separator_default_underscore(self):
        self.assertEqual(self.named()._build_export_basename(layout(), False), 'typeIfm_SM6420PdIn_en')
    def test_separator_with_prefix_underscore(self):
        self.assertEqual(self.named(prefix='type_')._build_export_basename(layout(), False), 'type_Ifm_SM6420PdIn_en')
    def test_separator_empty(self):
        self.assertEqual(self.named(sep='')._build_export_basename(layout(), False), 'typeIfmSM6420PdInen')
    def test_separator_custom_and_pqi(self):
        self.assertEqual(self.named(sep='X')._build_export_basename(layout(), True), 'typeIfmXSM6420PdIn_2I+PQIXen')
    def test_separator_no_vendor_no_lang(self):
        self.assertEqual(self.named(vendor=False, lang=False)._build_export_basename(layout(), False), 'typeSM6420PdIn')
    def test_separators_independent(self):
        self.assertEqual(self.named(sep='', sep2='_')._build_export_basename(layout(), False), 'typeIfmSM6420PdIn_en')
        self.assertEqual(self.named(sep='_', sep2='')._build_export_basename(layout(), False), 'typeIfm_SM6420PdInen')
    def test_separator_lang_config_fallback(self):
        a = app()
        self.assertEqual(a._normalize_comment_config({'filename_separator': 'X'})['filename_separator_lang'], 'X')
        self.assertEqual(a._normalize_comment_config({'filename_separator': 'X', 'filename_separator_lang': ''})['filename_separator_lang'], '')
    def test_separator_cleaning(self):
        self.assertEqual(m.BitLayoutApp._clean_name_separator('-#_ab'), '_ab')
        self.assertEqual(m.BitLayoutApp._clean_name_separator(''), '')
    def test_separator_config_roundtrip(self):
        a = app()
        self.assertEqual(a._normalize_comment_config({'filename_separator': ''})['filename_separator'], '')
        self.assertEqual(a._normalize_comment_config({})['filename_separator'], '_')
        with tempfile.TemporaryDirectory() as d:
            a.comment_config_path = Path(d) / 'c.json'; a.filename_separator_var.set('X'); a._save_comment_config()
            a.filename_separator_var.set('_'); a._load_comment_config()
            self.assertEqual(a.filename_separator_var.get(), 'X')

    # ---- V2.6: Skalierung
    def test_scaling_comment(self):
        a = app(); a.current_language_code = 'de'; a.comment_config['parts'] = ['scaling']
        self.assertIn('Skalierung: Wert × 0.1', a.generate_udt_code('T', m.BitLayoutBuilder.build_layout('IN', 16, [m.FieldInfo('IN', 'Temperature', '', 'IntegerT', '°C', 1, 0, 16, 16, gradient='0.1', offset='0')])))
        self.assertIn('× 0.5 - 40', a._get_comment_part_value({'gradient': '0.5', 'offset': '-40'}, 'scaling'))
        self.assertEqual(a._get_comment_part_value({}, 'scaling'), '')
    def test_scaling_parsed_from_iodd_prefers_non_identity(self):
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / 'x.xml'; p.write_text(iodd_xml(), encoding='utf-8')
            a = app(); a.parse_iodd_file(str(p)); f = a.layout_in.fields[0]
            self.assertEqual((f.gradient, f.offset), ('0.1', '0'))
    def test_scaling_identity_ignored(self):
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / 'x.xml'; p.write_text(iodd_xml(gradient='1'), encoding='utf-8')
            a = app(); a.parse_iodd_file(str(p)); self.assertEqual(a.layout_in.fields[0].gradient, '')
    def test_scaling_is_default_part_v32(self):
        a = app(); self.assertIn('scaling', a.comment_config['parts'])
        self.assertEqual(a.comment_config['parts'], list(m.BitLayoutApp.DEFAULT_COMMENT_PARTS))

    # ---- V3.0: Sprache der UDT-Kommentare folgt der Exportsprache
    def _scaled(self):
        return m.BitLayoutBuilder.build_layout('IN', 16, [m.FieldInfo('IN', 'Temperature', '', 'IntegerT', '°C', 1, 0, 16, 16, gradient='0.1', offset='0')])
    def test_scaling_english_by_default_even_with_german_ui(self):
        for export_lang in ('en', 'fr', '', 'zh'):
            a = app(lang='de'); a.current_language_code = export_lang; a.comment_config['parts'] = ['scaling']
            code = a.generate_udt_code('T', self._scaled())
            self.assertIn('Scaling: value × 0.1', code, export_lang); self.assertNotIn('Skalierung', code)
    def test_scaling_german_only_for_german_export(self):
        a = app(lang='en'); a.current_language_code = 'de'; a.comment_config['parts'] = ['scaling']
        self.assertIn('Skalierung: Wert × 0.1', a.generate_udt_code('T', self._scaled()))
    def test_byte_layout_comment_follows_export_language(self):
        a = app(lang='de'); a.current_language_code = 'en'; a.multibit_byte_mode_var.set('byte')
        code = a.generate_udt_code('T', self.mixed())
        self.assertIn('Bit 2: Not used', code); self.assertNotIn('Nicht verwendet', code)
    def test_bulk_scaling_language_per_export(self):
        with tempfile.TemporaryDirectory() as d:
            a = bulk_app(d); a.current_ui_language = 'de'; a.comment_config['parts'] = ['scaling']
            a._select_bulk_languages = lambda pk: ('export', [(pk[0], 'en'), (pk[0], 'de')])
            a._handle_zip_files([str(make_zip(d, 'PG1704'))])
            en = (Path(d) / 'typeIfm_PG1704PdIn_en.udt').read_text(encoding='utf-8-sig')
            de = (Path(d) / 'typeIfm_PG1704PdIn_de.udt').read_text(encoding='utf-8-sig')
            self.assertIn('Scaling: value', en); self.assertIn('Skalierung: Wert', de)
    def test_no_direct_messagebox_calls(self):
        src = path.read_text(encoding='utf-8'); cls = src[src.index('class BitLayoutApp'):]
        self.assertNotIn('messagebox.show', cls.replace('_mb.show', ''))
    def test_freeze_reference_in_module(self):
        self.assertIn('ARCHITECTURE_FREEZE_V35.md', m.__doc__); self.assertIn('_export_lang', m.__doc__)

    # ---- V2.6: Bulk
    def test_package_identity(self):
        with tempfile.TemporaryDirectory() as d:
            pkg = bulk_app(d)._discover_zip_package(make_zip(d, 'PG1704', rev='V1.1'))
            self.assertEqual((pkg['vendor'], pkg['product'], pkg['revision']), ('ifm electronic gmbh', 'PG1704', '1.1'))
            self.assertEqual(sorted(pkg['languages']), ['de', 'en', 'fr'])
    def test_identity_does_not_touch_state(self):
        with tempfile.TemporaryDirectory() as d:
            a = bulk_app(d); a.translation_map = {'x': 'y'}
            a._discover_zip_package(make_zip(d, 'PG1704')); self.assertEqual(a.translation_map, {'x': 'y'})
    def test_bulk_export_and_result_view(self):
        with tempfile.TemporaryDirectory() as d:
            a = bulk_app(d); a.pqi_export_mode_var.set('both')
            a._select_bulk_languages = lambda pk: ('export', [(p, c) for p in pk for c in ('en', 'de')])
            a._handle_zip_files([str(make_zip(d, 'PG1704')), str(make_zip(d, 'PN7092'))])
            files = sorted(p.name for p in Path(d).glob('*.udt'))
            self.assertEqual(len(files), 8); self.assertIn('typeIfm_PG1704PdIn_2I+PQI_de.udt', files)
            self.assertEqual(len(a.shown_bulk), 4); self.assertEqual(a.shown_bulk[0]['product'], 'PG1704')
    def test_single_choice_export_keeps_device_loaded(self):
        with tempfile.TemporaryDirectory() as d:
            a = bulk_app(d); a._select_bulk_languages = lambda pk: ('export', [(pk[0], 'de')])
            a._handle_zip_files([str(make_zip(d, 'PG1704'))])
            self.assertEqual(a.current_language_code, 'de'); self.assertIsNotNone(a.layout_in)
            self.assertIsNone(a.shown_bulk); self.assertEqual(len(list(Path(d).glob('*.udt'))), 1)
    def test_no_load_action_left(self):
        src = path.read_text(encoding='utf-8')
        self.assertNotIn('In GUI laden', src); self.assertNotIn("'load'", src)

    # ---- Excel
    def test_excel_sheets_with_scaling(self):
        with tempfile.TemporaryDirectory() as d:
            a = bulk_app(d); a._load_package_language(a._discover_zip_package(make_zip(d, 'PG1704')), 'en')
            header, rows = a._excel_sheets()['ProcessData IN']
            self.assertEqual(rows[0][header.index('Gradient')], '0.1')

    # ---- V3.5: PQI-Position / Submodul / GSDML
    @staticmethod
    def _bytes_layout(count):
        fields = [m.FieldInfo('IN', f'V{i}', '', 'UIntegerT', '', i + 1, 8 * (count - 1 - i), 8, 8 * count) for i in range(count)]
        return m.BitLayoutBuilder.build_layout('IN', 8 * count, fields)
    @staticmethod
    def _s7_offsets(code):
        """Bitoffsets im S7-Standardlayout: BOOL packt, BYTE ab Bytegrenze, ARRAY gerader Anfang und gerade Laenge."""
        import re
        pos, result = 0, {}
        for name, kind in re.findall(r"^ +(\w+) \{.*?\} : ([^;]+);", code, re.M):
            if kind == 'BOOL':
                result[name] = pos; pos += 1; continue
            pos = (pos + 7) // 8 * 8
            array = re.match(r'ARRAY\[0\.\.(\d+)\] OF BYTE', kind)
            if array:
                pos = (pos + 15) // 16 * 16; result[name] = pos
                pos = (pos + 8 * (int(array.group(1)) + 1) + 15) // 16 * 16
            else:
                result[name] = pos; pos += 8
        return result
    def test_pqi_auto_length(self):
        a = app(True)
        for used, expected in ((1, 1), (2, 2), (3, 4), (5, 6), (8, 8), (17, 18), (20, 24), (25, 32), (32, 32)):
            self.assertEqual(a._pqi_byte_no(self._bytes_layout(used)), expected)
    def test_pqi_offset_correct_for_all_lengths(self):
        a = app(True); a.pqi_format_var.set('byte'); a.pqi_input_mode_var.set('fixed')
        for used in range(1, 33):
            lay = self._bytes_layout(used)
            for length in range(used, 41):
                a.pqi_input_length_var.set(str(length))
                self.assertEqual(self._s7_offsets(a.generate_udt_code('T', lay))['Pqi'], 8 * length, (used, length))
    def test_pqi_padding_text(self):
        a = app(True); a.pqi_input_mode_var.set('fixed')
        code = a.generate_udt_code('T', self._bytes_layout(3))
        self.assertIn('Notusedbyte3', code.title()); self.assertIn('ARRAY[0..3] OF BYTE', code)
        self.assertIn('PQI Byte 8 Bit 7:', code); self.assertIn('Verify the PQI position in TIA Portal', code)
        a.current_language_code = 'de'
        self.assertIn('PQI-Position im TIA Portal pruefen', a.generate_udt_code('T', self._bytes_layout(3)))
    def test_pqi_exact_length_unchanged(self):
        auto, device = app(True), app(True); device.pqi_input_mode_var.set('device')
        self.assertEqual(auto.generate_udt_code('T', layout()), device.generate_udt_code('T', layout()))
        self.assertNotIn('Verify', auto.generate_udt_code('T', layout()))
        self.assertEqual(auto._build_export_basename(layout(), True), device._build_export_basename(layout(), True))
    def test_pqi_name_suffix_always_with_length(self):
        a = app(True); a.device_info = {'device_name': 'X1'}
        self.assertTrue(a._build_export_basename(self._bytes_layout(3), True).endswith('PdIn_4I+PQI_en'))
        self.assertTrue(a._build_export_basename(self._bytes_layout(4), True).endswith('PdIn_4I+PQI_en'))
        a.filename_language_var.set(False); self.assertTrue(a._build_export_basename(self._bytes_layout(20), True).endswith('PdIn_24I+PQI'))
        a.filename_language_var.set(True)
        self.assertTrue(a._build_export_basename(self._bytes_layout(3), False).endswith('PdIn_en'))
    def test_pqi_fixed_too_small_or_invalid_writes_nothing(self):
        with tempfile.TemporaryDirectory() as d:
            a = app(True); a.downloads_path = d; a.pqi_export_mode_var.set('both'); a.pqi_input_mode_var.set('fixed')
            a.layout_in, a.layout_out = self._bytes_layout(4), None
            for value in ('2', '', '0', 'abc', '999'):
                a.pqi_input_length_var.set(value)
                with self.assertRaises(ValueError): a._export_udt_files()
            self.assertFalse(list(Path(d).glob('*.udt')))
    def test_pqi_config_validation(self):
        c = app()._normalize_comment_config({'pqi_input_mode': 'x', 'pqi_input_length': '-3', 'gsdml_files': 'kaputt'})
        self.assertEqual((c['pqi_input_mode'], c['pqi_input_length'], c['gsdml_files']), ('auto', 8, []))
        c = app()._normalize_comment_config({'pqi_input_mode': 'fixed', 'pqi_input_length': '16', 'gsdml_files': ['a.xml', 5]})
        self.assertEqual((c['pqi_input_mode'], c['pqi_input_length'], c['gsdml_files']), ('fixed', 16, ['a.xml']))
    def test_s7_symbols_use_same_pqi_byte(self):
        a = app(True); a.layout_in, a.layout_out = self._bytes_layout(3), None
        addresses = [r[1] for r in a._s7_symbol_rows(100) if r[0].lower().startswith('pqi')]
        self.assertEqual(addresses[-1], 'E 104.7')
    def test_choice_wins_over_setting_and_needs_fitting_submodule(self):
        a = app(True); a.device_info = {'device_name': 'X1', 'file_path': '/cache_1/Dev.xml'}
        a.pqi_submodule_choice = {'dev.xml': {'master': 'AL16xx – AL1602', 'submodule': 'S', 'pqi_byte': 8}}
        self.assertEqual(a._pqi_byte_no(self._bytes_layout(3)), 8)
        a.layout_in, a.layout_out = self._bytes_layout(3), None
        self.assertIn('AL1602', a._pqi_export_info()); self.assertIn('Byte 8', a._pqi_export_info())
        with self.assertRaises(ValueError): a._pqi_byte_no(self._bytes_layout(9))
        a.device_info['file_path'] = '/cache_2/Other.xml'; self.assertEqual(a._pqi_byte_no(self._bytes_layout(3)), 4)
    @staticmethod
    def _gsdml(item='Port qualifier information (PQI)', suffix=' + PQI', pqi_first=False):
        pqi = '<DataItem DataType="Unsigned8" TextId="TP"/>'
        def sub(i, o):
            data = f'<DataItem DataType="OctetString" Length="{i}" TextId="TD"/>'
            out = f'<Output><DataItem DataType="OctetString" Length="{o}" TextId="TO"/></Output>' if o else ''
            return (f'<SubmoduleItem ID="S{i}_{o}"><IOData><Input>{pqi + data if pqi_first else data + pqi}</Input>{out}</IOData>'
                    f'<ModuleInfo><Name TextId="N{i}_{o}"/></ModuleInfo></SubmoduleItem>')
        subs = ((8, 2), (4, 0), (4, 2), (2, 0))
        names = ''.join(f'<Text TextId="N{i}_{o}" Value="IO-Link  {i} I / {o} O Byte{suffix}"/>' for i, o in subs)
        refs = ''.join(f'<SubmoduleItemRef SubmoduleItemTarget="S{i}_{o}"/>' for i, o in subs)
        return (f'<ISO15745Profile xmlns="http://www.profibus.com/GSDML/2003/11/DeviceProfile"><DeviceAccessPointItem ID="D"><ModuleInfo>'
                f'<Name TextId="TM"/></ModuleInfo><UseableModules><ModuleItemRef ModuleItemTarget="M"/></UseableModules></DeviceAccessPointItem>'
                f'<ModuleItem ID="M"><UseableSubmodules>{refs}</UseableSubmodules></ModuleItem>{"".join(sub(*x) for x in subs)}'
                f'<PrimaryLanguage><Text TextId="TM" Value="AL1602"/><Text TextId="TP" Value="{item}"/><Text TextId="TD" Value="Input data"/>'
                f'{names}</PrimaryLanguage></ISO15745Profile>').encode()
    def test_gsdml_parse_masters_and_submodules(self):
        g = m.parse_gsdml(self._gsdml(), 'GSDML-V2.43-ifm-AL16xx-20260714.xml')
        self.assertEqual(g['family'], 'AL16xx')
        subs = g['masters']['AL1602']
        self.assertEqual([(x['input'], x['output'], x['pqi_byte']) for x in subs], [(2, 0, 2), (4, 0, 4), (4, 2, 4), (8, 2, 8)])
        self.assertEqual(subs[-1]['name'], 'IO-Link 8 I / 2 O Byte + PQI')
        fit = m.BitLayoutApp._matching_submodules
        self.assertEqual(fit(subs, 3, 0)[0]['name'], 'IO-Link 4 I / 0 O Byte + PQI')
        self.assertEqual(fit(subs, 3, 1)[0]['name'], 'IO-Link 4 I / 2 O Byte + PQI'); self.assertEqual(fit(subs, 9, 0), [])
    def test_gsdml_old_port_status_and_unsupported(self):
        self.assertEqual(len(m.parse_gsdml(self._gsdml(item='Port Status'), 'x.xml')['masters']['AL1602']), 4)
        for data in (self._gsdml(item='Status', suffix=''), self._gsdml(pqi_first=True), b'<root/>'):
            with self.assertRaises(ValueError): m.parse_gsdml(data, 'x.xml')
    def test_gsdml_zip_and_errors(self):
        with tempfile.TemporaryDirectory() as d:
            z = Path(d) / 'g.zip'
            with zipfile.ZipFile(z, 'w') as f:
                f.writestr('sub/GSDML-V2.43-ifm-AL16xx-20260714.xml', self._gsdml()); f.writestr('sub/andere.xml', '<a/>')
            bad = Path(d) / 'bad.xml'; bad.write_text('kein xml', encoding='utf-8')
            a = app(); errors = a._add_gsdml_files([str(z), str(bad)])
            self.assertEqual(list(a._gsdml_masters()), ['AL16xx – AL1602'])
            self.assertEqual(len(errors), 1); self.assertIn('bad.xml', errors[0]); self.assertNotIn(str(bad), a.gsdml_loaded_paths)
    def test_package_identity_has_lengths(self):
        with tempfile.TemporaryDirectory() as d:
            pkg = bulk_app(d)._discover_zip_package(make_zip(d, 'PG1704'))
            self.assertEqual((pkg['in_bits'], pkg['out_bits']), (16, 0))
    def test_bulk_message_contains_pqi_check_hint(self):
        with tempfile.TemporaryDirectory() as d:
            shown = []; old = m.messagebox.showinfo; m.messagebox.showinfo = lambda *x, **k: shown.append(x[1])
            try:
                for mode in ('both', 'without'):
                    a = bulk_app(d) if mode == 'both' else a
                    a.pqi_export_mode_var.set(mode); a.pqi_submodule_choice = {'pg1704.xml': {'master': 'M', 'submodule': 'S', 'pqi_byte': 8}}
                    a._select_bulk_languages = lambda pk: ('export', [(pk[0], 'en')]); a._handle_zip_files([str(make_zip(d, 'PG1704'))])
            finally:
                m.messagebox.showinfo = old
            self.assertIn('PQI-Position unbedingt prüfen', shown[0]); self.assertIn('PQI = Byte 8', shown[0]); self.assertIn('leere Bytes, PQI', shown[0])
            self.assertNotIn('PQI-Position', shown[1]); self.assertTrue(list(Path(d).glob('*_8I+PQI_en.udt')))

    # ---- V3.4: STEP 7 V5.x Symboltabelle
    def _s7_app(self, fields_in=None, fields_out=None, bits_in=16, bits_out=16, pqi=False):
        a = app(pqi)
        a.layout_in = m.BitLayoutBuilder.build_layout('IN', bits_in, fields_in) if fields_in else None
        a.layout_out = m.BitLayoutBuilder.build_layout('OUT', bits_out, fields_out) if fields_out else None
        return a
    @staticmethod
    def _f(name, dtype, offset, length, bits=16, direction='IN'):
        return m.FieldInfo(direction, name, '', dtype, '', 1, offset, length, bits)
    def test_s7_word_address_with_start(self):
        a = self._s7_app([self._f('Temperature', 'IntegerT', 0, 16)])
        self.assertEqual(a._s7_symbol_rows(256)[0][:3], ['Temperature', 'EW 256', 'INT'])
        self.assertEqual(a._s7_symbol_rows(256, mnemonic='en')[0][1], 'IW 256')
    def test_s7_bits_follow_udt_position(self):
        # IODD bitOffset 0 = niederwertigstes Bit des letzten Bytes -> UDT Byte 1 Bit 0
        a = self._s7_app([self._f('Switch 1', 'BooleanT', 0, 1), self._f('Switch 2', 'BooleanT', 9, 1)])
        rows = {r[0]: r for r in a._s7_symbol_rows(10)}
        self.assertEqual(rows['Switch1'][1:3], ['E 11.0', 'BOOL'])
        self.assertEqual(rows['Switch2'][1], 'E 10.1')
        udt = a.generate_udt_code('T', a.layout_in).splitlines()
        names = [l.split('{')[0].strip() for l in udt if '{' in l]
        self.assertEqual(names.index('Switch2'), 1); self.assertEqual(names.index('Switch1'), 8)
    def test_s7_classic_types(self):
        a = self._s7_app([self._f('U16', 'UIntegerT', 96, 16, 128), self._f('F32', 'Float32T', 64, 32, 128),
                          self._f('U32', 'UIntegerT', 32, 32, 128), self._f('Big', 'IntegerT', 0, 32, 128),
                          self._f('B8', 'UIntegerT', 120, 8, 128)], bits_in=128)
        rows = {r[0]: r for r in a._s7_symbol_rows()}
        self.assertEqual(rows['U16'][1:3], ['EW 2', 'WORD'])
        self.assertEqual(rows['F32'][1:3], ['ED 4', 'REAL'])
        self.assertEqual(rows['U32'][1:3], ['ED 8', 'DWORD'])
        self.assertEqual(rows['Big'][1:3], ['ED 12', 'DINT'])
        self.assertEqual(rows['B8'][1:3], ['EB 0', 'BYTE'])
    def test_s7_unsupported_type_as_byte_with_note(self):
        a = self._s7_app([self._f('Counter', 'IntegerT', 0, 64, 64)], bits_in=64)
        row = a._s7_symbol_rows()[0]
        self.assertEqual(row[1:3], ['EB 0', 'BYTE']); self.assertTrue(row[3].startswith('[8 bytes from here, LINT]'))
    def test_s7_output_mnemonics(self):
        a = self._s7_app(fields_out=[self._f('Setpoint', 'IntegerT', 0, 16, direction='OUT')])
        self.assertEqual(a._s7_symbol_rows(start_out=4)[0][1], 'AW 4')
        self.assertEqual(a._s7_symbol_rows(start_out=4, mnemonic='en')[0][1], 'QW 4')
    def test_s7_pqi_bits_after_process_data(self):
        a = self._s7_app([self._f('Temperature', 'IntegerT', 0, 16)], pqi=True)
        rows = a._s7_symbol_rows(100)
        pqi = [r for r in rows if r[0].lower().startswith('pqi')]
        self.assertEqual(len(pqi), 6)
        self.assertEqual([r[1] for r in pqi], [f'E 102.{b}' for b in range(2, 8)])
        a.pqi_format_var.set('byte')
        self.assertEqual([r[1:3] for r in a._s7_symbol_rows(100) if r[0].lower() == 'pqi'], [['EB 102', 'BYTE']])
        a.pqi_export_mode_var.set('without')
        self.assertFalse([r for r in a._s7_symbol_rows(100) if r[0].lower().startswith('pqi')])
    def test_s7_names_24_chars_unique_and_prefix(self):
        a = self._s7_app([self._f('Very long process value name one', 'BooleanT', 0, 1),
                          self._f('Very long process value name two', 'BooleanT', 1, 1)])
        names = [r[0] for r in a._s7_symbol_rows(prefix='B1_')]
        self.assertTrue(all(len(n) <= 24 for n in names)); self.assertEqual(len({n.casefold() for n in names}), 2)
        self.assertTrue(all(n.startswith('B1_') for n in names)); self.assertTrue(names[1].endswith('_2') or names[0].endswith('_2'))
    def test_s7_comment_limits(self):
        f = self._f('Temperature', 'IntegerT', 0, 16); f.description = 'Sehr "lange" Beschreibung ' * 10
        row = self._s7_app([f])._s7_symbol_rows()[0]
        self.assertLessEqual(len(row[3]), 80); self.assertNotIn('"', row[3])
    def test_s7_address_range_checked(self):
        with self.assertRaises(ValueError):
            self._s7_app([self._f('Temperature', 'IntegerT', 0, 16)])._s7_symbol_rows(65535)
    def test_s7_sdf_fixed_widths(self):
        text = m.BitLayoutApp._s7_sdf_text([['Temperature', 'EW 256', 'INT', 'Wert'], ['X', 'E 0.0', 'BOOL', '']])
        lines = text.split(chr(13) + chr(10))
        self.assertEqual(lines[-1], '')
        for line in lines[:-1]:
            fields = line[1:-1].split('","')
            self.assertEqual([len(x) for x in fields], [24, 12, 10, 80])
        self.assertTrue(lines[0].startswith('"Temperature             ","EW 256      ","INT       ","Wert'))
    def test_s7_export_files(self):
        with tempfile.TemporaryDirectory() as d:
            a = bulk_app(d); a._load_package_language(a._discover_zip_package(make_zip(d, 'PG1704')), 'en')
            created = a.export_s7_symbols(20, 0, 'de', '')
            self.assertTrue(any(n.endswith('_S7_Symbole.sdf') for n in created))
            sdf = next(Path(d).glob('*_S7_Symbole.sdf')).read_bytes().decode('cp1252')
            self.assertIn('"EW 20       "', sdf)
            try:
                import openpyxl
            except ImportError:
                return
            ws = openpyxl.load_workbook(next(Path(d).glob('*_S7_Symbole.xlsx'))).worksheets[0]
            self.assertEqual(ws['B1'].value, 20); self.assertEqual(ws['B2'].value, 0)
            row = [c.value for c in ws[5]]
            self.assertEqual(row[:3], ['Temperature', '="EW "&($B$1+0)', 'INT'])
            self.assertTrue(row[4].startswith('Value * 0.1')); self.assertEqual(row[5], 0.1); self.assertEqual(row[6], 0)
    def test_s7_bulk_action_mnemonic_by_language(self):
        with tempfile.TemporaryDirectory() as d:
            a = bulk_app(d)
            a._select_bulk_languages = lambda pk: ('s7', [(pk[0], 'en'), (pk[0], 'de')])
            a._handle_zip_files([str(make_zip(d, 'PG1704'))])
            sdf = sorted(x.name for x in Path(d).glob('*.sdf'))
            self.assertEqual(sdf, ['typeIfm_PG1704_de_S7_Symbole.sdf', 'typeIfm_PG1704_en_S7_Symbole.sdf'])
            self.assertIn('"EW 0        "', (Path(d) / sdf[0]).read_bytes().decode('cp1252'))
            self.assertIn('"IW 0        "', (Path(d) / sdf[1]).read_bytes().decode('cp1252'))
            self.assertFalse(list(Path(d).glob('*.udt')))          # STEP 7 Button erzeugt keine UDTs
    def test_s7_bulk_udt_export_without_symbols(self):
        with tempfile.TemporaryDirectory() as d:
            a = bulk_app(d); a._select_bulk_languages = lambda pk: ('export', [(pk[0], 'en')])
            a._handle_zip_files([str(make_zip(d, 'PG1704'))])
            self.assertFalse(list(Path(d).glob('*.sdf'))); self.assertFalse(list(Path(d).glob('*.xlsx')))
            self.assertEqual(len(list(Path(d).glob('*.udt'))), 1)
    def test_s7_address_formula(self):
        f = m.BitLayoutApp._s7_address_formula
        self.assertEqual(f({'operand': 'E', 'byte': 3, 'bit': 5, 'size': 0}, '$B$1'), '="E "&($B$1+3)&".5"')
        self.assertEqual(f({'operand': 'AW', 'byte': 2, 'bit': 0, 'size': 2}, '$B$2'), '="AW "&($B$2+2)')
    def test_s7_entries_relative_and_scaling(self):
        f = self._f('Speed', 'IntegerT', 0, 16); f.gradient = '0.01'; f.unit = 'mm/s'
        e = self._s7_app([f])._s7_symbol_entries()[0]
        self.assertEqual((e['operand'], e['byte'], e['type']), ('EW', 0, 'INT'))
        self.assertEqual(e['scaling'], 'Value * 0.01 = mm/s')
        a = self._s7_app([f]); a.current_language_code = 'de'
        f.offset = '-5'
        self.assertEqual(a._s7_symbol_entries()[0]['scaling'], 'Wert * 0.01 - 5 = mm/s')
    def test_s7_scaling_only_for_values(self):
        b = self._f('Switch', 'BooleanT', 0, 1); b.gradient = '2'; b.unit = 'mm'
        t = self._f('Temp', 'IntegerT', 8, 8, 16); t.unit = '°C'
        rows = {e['symbol']: e for e in self._s7_app([b, t])._s7_symbol_entries()}
        self.assertEqual(rows['Switch']['scaling'], ''); self.assertEqual(rows['Temp']['scaling'], 'Value = °C')

    # ---- V2.8
    def test_app_name_without_underscores(self):
        self.assertEqual(m.APP_NAME, 'IODD to UDT Builder')
        src = path.read_text(encoding='utf-8'); cls = src[src.index('class BitLayoutApp'):]
        self.assertNotIn("'IODD_to_UDT_Builder", cls)
    def test_no_blocking_wait_loop(self):
        src = path.read_text(encoding='utf-8'); cls = src[src.index('class BitLayoutApp'):]
        self.assertNotIn('root.update()', cls); self.assertNotIn('time.sleep', cls)
    def test_ki_description_in_module(self):
        doc = m.__doc__
        for key in ('KI_ARCHITECTURE', 'LADEPFADE', 'REGELN FUER AENDERUNGEN', 'FACHREGELN', 'TESTS', '_center_window', 'APP_NAME'):
            self.assertIn(key, doc)
    def test_naming_example_follows_style_and_prefix(self):
        a = app(); a.naming_example_var = Var('')
        a._update_naming_example(); self.assertEqual(a.naming_example_var.get(), 'z. B. SwitchPoint1, Temperature')
        a.naming_style_var.set('snake_case'); a._update_naming_example()
        self.assertEqual(a.naming_example_var.get(), 'z. B. switch_point_1, temperature')
        a.use_type_prefix_var.set(True); a._update_naming_example()
        self.assertEqual(a.naming_example_var.get(), 'z. B. x_switch_point_1, i_temperature')
        a.naming_style_var.set('PascalCase'); a._update_naming_example()
        self.assertEqual(a.naming_example_var.get(), 'z. B. xSwitchPoint1, iTemperature')
        a.naming_style_var.set('camelCase'); a._update_naming_example()
        self.assertEqual(a.naming_example_var.get(), 'z. B. xSwitchPoint1, iTemperature')
        a.use_type_prefix_var.set(False); a._update_naming_example()
        self.assertEqual(a.naming_example_var.get(), 'z. B. switchPoint1, temperature')
    def _xml_app(self, d):
        a = bulk_app(d); a.language_combo = {}; a.browser_main_iodd_path = ''
        a.parse_iodd = lambda: a.parse_iodd_file(a.iodd_file_path.get())
        return a
    def test_two_xml_uses_translation(self):
        with tempfile.TemporaryDirectory() as d:
            main = Path(d) / 'PG1704.xml'; main.write_text(iodd_xml(), encoding='utf-8')
            tr = Path(d) / 'PG1704-de.xml'
            tr.write_text(iodd_xml().replace('value="Temperature"', 'value="Temperatur"'), encoding='utf-8')
            a = self._xml_app(d); a._load_xml_selection([str(tr), str(main)])
            self.assertEqual(a.iodd_file_path.get(), str(main)); self.assertEqual(a.translation_file_path.get(), str(tr))
            self.assertEqual(a.current_language_code, 'de'); self.assertEqual(a.layout_in.fields[0].name, 'Temperatur')
    def test_single_xml_stays_english(self):
        with tempfile.TemporaryDirectory() as d:
            main = Path(d) / 'PG1704.xml'; main.write_text(iodd_xml(), encoding='utf-8')
            a = self._xml_app(d); a._prompt_language_selection = lambda *x: 'en'
            a._load_xml_selection([str(main)])
            self.assertEqual(a.translation_file_path.get(), ''); self.assertEqual(a.layout_in.fields[0].name, 'Temperature')
    def test_mismatched_translation_warned(self):
        with tempfile.TemporaryDirectory() as d:
            main = Path(d) / 'PG1704.xml'; main.write_text(iodd_xml(), encoding='utf-8')
            other = Path(d) / 'XY9999-de.xml'
            other.write_text(iodd_xml(name='XY9999', vendor='other gmbh').replace('deviceId="1"', 'deviceId="99"'), encoding='utf-8')
            warned = []; m.messagebox.showwarning = lambda *x, **k: warned.append(x)
            a = self._xml_app(d); a._prompt_language_selection = lambda *x: 'en'
            a._load_xml_selection([str(main), str(other)])
            self.assertTrue(warned); self.assertEqual(a.translation_file_path.get(), '')

    # ---- V3.1: PQI folgt der Exportsprache
    def test_pqi_bits_follow_export_language(self):
        for ui in ('de', 'en'):
            a = app(True, lang=ui); a.current_language_code = 'en'
            code = a.generate_udt_code('T', layout())
            self.assertIn('0=invalid data; 1=valid data', code); self.assertNotIn('ungueltige', code)
            a.current_language_code = 'de'
            code = a.generate_udt_code('T', layout())
            self.assertIn('0=ungueltige Daten; 1=gueltige Daten', code); self.assertNotIn('invalid data', code)
    def test_pqi_other_export_language_is_english(self):
        for export_lang in ('fr', 'zh', ''):
            a = app(True, lang='de'); a.current_language_code = export_lang
            self.assertIn('Process input data status', a.generate_udt_code('T', layout()), export_lang)
    def test_pqi_byte_follows_export_language(self):
        a = app(True, lang='de'); a.pqi_format_var.set('byte'); a.current_language_code = 'en'
        code = a.generate_udt_code('T', layout())
        self.assertIn('1..0=reserved', code); self.assertNotIn('reserviert', code)
    def test_bulk_pqi_language_per_file(self):
        with tempfile.TemporaryDirectory() as d:
            a = bulk_app(d); a.current_ui_language = 'de'; a.pqi_export_mode_var.set('with')
            a._select_bulk_languages = lambda pk: ('export', [(pk[0], 'en'), (pk[0], 'de')])
            a._handle_zip_files([str(make_zip(d, 'PG1704'))])
            en = (Path(d) / 'typeIfm_PG1704PdIn_2I+PQI_en.udt').read_text(encoding='utf-8-sig')
            de = (Path(d) / 'typeIfm_PG1704PdIn_2I+PQI_de.udt').read_text(encoding='utf-8-sig')
            self.assertIn('0=invalid data', en); self.assertNotIn('ungueltige', en)
            self.assertIn('0=ungueltige Daten', de); self.assertNotIn('invalid data', de)
    def test_no_ui_language_in_udt_generation(self):
        src = path.read_text(encoding='utf-8')
        for name in ('_append_pqi_fields', '_byte_layout_comment'):
            body = src[src.index('def ' + name):]
            body = body[:body.index('\n    def ', 10)]
            self.assertNotIn('current_ui_language', body, name)

    # ---- V3.2: Standardkonfiguration
    USER_DEFAULT = {'parts': ['unit', 'description', 'range', 'values', 'data_type', 'scaling'], 'separators': [' ', ' | ', ' | ', ' | ', ' | '], 'unit_with_brackets': True, 'external_accessible': False, 'external_visible': False, 'external_writable': False, 'ui_language': 'de', 'naming_style': 'PascalCase', 'use_type_prefix': False, 'with_pqi': False, 'pqi_export_mode': 'both', 'pqi_format': 'bits', 'pqi_input_mode': 'auto', 'pqi_input_length': 8, 'gsdml_files': [], 'multibit_byte_mode': 'bits', 'filename_prefix': 'type_', 'filename_separator': '_', 'filename_separator_lang': '_', 'filename_vendor': True, 'filename_sensor': True, 'filename_language': True}
    def test_default_config_matches_user_spec(self):
        self.assertEqual(m.BitLayoutApp.DEFAULT_CONFIG, self.USER_DEFAULT)
    def test_normalize_empty_gives_default_config(self):
        self.assertEqual(app()._normalize_comment_config({}), self.USER_DEFAULT)
    def test_invalid_values_fall_back_to_default(self):
        c = app()._normalize_comment_config({'pqi_export_mode': 'xx', 'filename_prefix': '   '})
        self.assertEqual((c['pqi_export_mode'], c['filename_prefix']), ('both', 'type_'))
    def test_existing_config_still_wins(self):
        c = app()._normalize_comment_config({'pqi_export_mode': 'without', 'filename_prefix': 'type',
                                              'parts': ['unit', 'description', 'range', 'values', 'data_type']})
        self.assertEqual((c['pqi_export_mode'], c['filename_prefix']), ('without', 'type'))
        self.assertNotIn('scaling', c['parts'])
    def test_default_saved_file_equals_user_spec(self):
        import json
        a = app(); a.pqi_export_mode_var.set('both'); a.filename_prefix_var.set('type_')
        a.comment_config = a._normalize_comment_config({})
        with tempfile.TemporaryDirectory() as d:
            a.comment_config_path = Path(d) / 'c.json'; a._save_comment_config()
            self.assertEqual(json.loads(a.comment_config_path.read_text(encoding='utf-8')), self.USER_DEFAULT)
    def test_default_filenames(self):
        a = app(); a.filename_prefix_var.set('type_'); a.current_language_code = 'en'
        a.device_info = {'vendor_name_raw': 'ifm electronic gmbh', 'device_name': 'SM6420'}
        self.assertEqual(a._build_export_basename(layout(), True), 'type_Ifm_SM6420PdIn_2I+PQI_en')
        self.assertEqual(a._build_export_basename(layout(), False), 'type_Ifm_SM6420PdIn_en')
    def test_default_comment_with_scaling_and_5_separators(self):
        a = app(); a.current_language_code = 'en'
        f = m.FieldInfo('IN', 'Temperature', 'Process value', 'IntegerT', '°C', 1, 0, 16, 16,
                        lower_value='-200', upper_value='1500', gradient='0.1', offset='0')
        code = a.generate_udt_code('T', m.BitLayoutBuilder.build_layout('IN', 16, [f]))
        self.assertIn('// [°C] Process value | Range: -200 .. 1500 | IntegerT | Scaling: value × 0.1', code)
    # ---- Review-Fixes
    def test_numeric_format_keeps_text_values(self):
        a = app()
        for text in ('Yes', 'ENABLE', 'None', 'Level', 'Off'):
            self.assertEqual(a._format_enum_numeric_value(text), text)
        self.assertEqual(a._format_enum_numeric_value('1.50e3'), '1.5E+3')
        self.assertEqual(a._format_enum_numeric_value('2E-02'), '2E-2')
        self.assertEqual(a._format_enum_numeric_value('0.10'), '0.1')
    def test_config_path_next_to_exe_when_frozen(self):
        import sys as _sys
        self.assertEqual(m._app_base_dir(), path.resolve().parent)
        _sys.frozen = True
        try:
            self.assertEqual(m._app_base_dir(), Path(_sys.executable).resolve().parent)
        finally:
            del _sys.frozen
    def test_load_translations_restores_namespace_on_error(self):
        a = app(); a.iodd_ns = {'iodd': 'X'}; a.current_language_code = 'de'
        with tempfile.TemporaryDirectory() as d:
            bad = Path(d) / 'broken-de.xml'; bad.write_text('<IODevice xmlns="urn:y"><', encoding='utf-8')
            self.assertEqual(a.load_translations(str(bad)), {})
        self.assertEqual(a.iodd_ns, {'iodd': 'X'})
    def test_disclaimer_text_like_al15(self):
        self.assertIn('kein offizielles ifm-Produkt', m.DISCLAIMER_DE); self.assertIn('nicht digital', m.DISCLAIMER_DE)
        self.assertIn('not an official ifm product', m.DISCLAIMER_EN); self.assertIn('own risk', m.DISCLAIMER_EN)
        src = path.read_text(encoding='utf-8')
        self.assertEqual(src.count("'msg_startup_notice_bilingual': DISCLAIMER_DE + "), 2)   # de- und en-Tabelle
        self.assertGreaterEqual(src.count("' + DISCLAIMER_EN,"), 2)
        self.assertEqual(src.count("'msg_startup_title_bilingual': 'Haftungsausschluss / Disclaimer'"), 2)
    def test_disclaimer_accepted_once_per_version(self):
        a = app(); original = m._app_base_dir
        with tempfile.TemporaryDirectory() as d:
            m._app_base_dir = lambda: Path(d)
            try:
                self.assertFalse(a._disclaimer_accepted())
                a._disclaimer_accept(); self.assertTrue(a._disclaimer_accepted())
                (Path(d) / 'disclaimer_ok.txt').write_text('3.1', encoding='utf-8')
                self.assertFalse(a._disclaimer_accepted())   # neue Version -> erneut anzeigen
            finally:
                m._app_base_dir = original
    def test_no_hardcoded_old_defaults(self):
        src = path.read_text(encoding='utf-8'); cls = src[src.index('class BitLayoutApp'):]
        for bad in ("or 'type'", "'filename_prefix', 'type'", "'pqi_export_mode', 'without'"):
            self.assertNotIn(bad, cls)


if __name__ == '__main__':
    unittest.main(verbosity=2)
