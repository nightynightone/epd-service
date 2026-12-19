"""Regression and end-to-end tests for #51 (access keys & letter profiles) and #31 (remove «форма ЭПЭ»)."""

from __future__ import annotations

import hashlib
import hmac
import io
import json
import shutil
import subprocess
import time
import zipfile
from xml.etree import ElementTree as ET

import pytest
from fastapi.testclient import TestClient
from openpyxl import load_workbook

from epd_service.adapters.excel import excel_to_card
from epd_service.api.main import app
from epd_service.auth import COOKIE, session_user
from epd_service.intake.directory import TEMPLATE_PATH

KEY_ALPHA = 'sample-key-alpha-001'
KEY_BETA = 'sample-key-beta-002'
LEGACY_KEY = 'sample-legacy-key-000'


def _sample_intake_body(doc_number: str = 'ОБР-51') -> dict:
    return {
        'doc_number': doc_number,
        'doc_date': '2026-12-19',
        'parties': {
            'client': {'name': 'ООО «ПРИМЕР-ЗАКАЗЧИК»', 'short_name': 'ПРИМЕР-ЗАКАЗЧИК', 'inn': '0000000025'},
            'consignee': {'name': 'ООО «ПРИМЕР-ПОЛУЧАТЕЛЬ»', 'short_name': 'ПРИМЕР-ПОЛУЧАТЕЛЬ', 'inn': '0000000032'},
            'forwarder': {
                'name': 'ООО «ПРИМЕР-ЭКСПЕДИТОР»',
                'short_name': 'ПРИМЕР-ЭКСПЕДИТОР',
                'inn': '0000000001',
                'phone': '+7-000-000-00-99',
                'signatory_position': 'Генеральный директор',
                'signatory_fio': 'Образцов Пётр Учебнович',
                'signatory_short': 'Образцов П.У.',
            },
        },
        'driver': {'last_name': 'Образцов', 'first_name': 'Иван', 'plate': 'А000АА00'},
        'shipment': {
            'cargo.name': 'Образец груза',
            'load.address': 'г. Примерск, ул. Тестовая, д. 1',
            'unload.address': 'г. Образцов, ул. Учебная, д. 2',
        },
    }


def _letter_cells(blob: bytes) -> dict[str, str]:
    wb = load_workbook(io.BytesIO(blob), data_only=False)
    try:
        ws = wb['1. Поручение']
        return {coord: (ws[coord].value or '') for coord in ('A44', 'A48', 'A49', 'A50', 'A51', 'A52')}
    finally:
        wb.close()


def test_multi_keys_v2_cookie_and_two_distinct_letter_signatures(monkeypatch, tmp_path):
    monkeypatch.setenv('EPD_DIRECTORY_PATH', str(tmp_path / 'directory.json'))
    monkeypatch.delenv('EPD_AUTH_TOKEN', raising=False)
    monkeypatch.setenv('EPD_AUTH_TOKENS', json.dumps({'mgr_a': KEY_ALPHA, 'mgr_b': KEY_BETA}))

    client_a = TestClient(app)
    client_b = TestClient(app)
    try:
        # Unauthenticated profile access is refused
        assert client_a.get('/intake/profile').status_code == 401
        assert client_a.put('/intake/profile', json={'greeting_name': 'Анна'}).status_code == 401

        # Login key A
        res_a = client_a.post('/login', data={'password': KEY_ALPHA})
        assert res_a.status_code == 200
        assert res_a.json() == {'mode': 'work', 'user': 'mgr_a', 'profile_empty': True}
        cookie_a = client_a.cookies.get(COOKIE)
        assert cookie_a and cookie_a.startswith('v2.mgr_a.')
        assert session_user(cookie_a) == 'mgr_a'

        # Tampered user id or signature is rejected
        parts = cookie_a.split('.')
        assert session_user(f'v2.mgr_b.{parts[2]}.{parts[3]}') is None
        assert session_user(f'v2.mgr_a.{parts[2]}.0000') is None

        # Session reports empty profile before saving
        sess_a = client_a.get('/intake/session').json()
        assert sess_a['mode'] == 'work' and sess_a['user'] == 'mgr_a' and sess_a['profile_empty'] is True

        # Save profile for key A
        prof_a = {
            'greeting_name': 'Анна',
            'sender_name': 'Иван Образцов',
            'sender_position': 'Менеджер по логистике',
            'company': 'ООО «ПРИМЕР-А»',
            'phone': '+7 (000) 000-00-01',
            'email': 'alpha@example.test',
        }
        put_a = client_a.put('/intake/profile', json=prof_a)
        assert put_a.status_code == 200
        assert put_a.json()['empty'] is False
        assert client_a.get('/intake/session').json()['profile_empty'] is False

        # Login key B and save different profile
        res_b = client_b.post('/login', data={'password': KEY_BETA})
        assert res_b.status_code == 200
        assert res_b.json() == {'mode': 'work', 'user': 'mgr_b', 'profile_empty': True}
        prof_b = {
            'greeting_name': 'Мария',
            'sender_name': 'Елена Примерная',
            'sender_position': 'Старший логист',
            'company': 'ООО «ПРИМЕР-Б»',
            'phone': '+7 (000) 000-00-02',
            'email': 'beta@example.test',
        }
        assert client_b.put('/intake/profile', json=prof_b).status_code == 200

        # Verify profiles stay isolated
        assert client_a.get('/intake/profile').json()['profile'] == prof_a
        assert client_b.get('/intake/profile').json()['profile'] == prof_b

        # Generate UFZ for both keys and compare accountant letter cells
        xlsm_a = client_a.post('/intake/xlsm', json=_sample_intake_body('ОБР-А'))
        xlsm_b = client_b.post('/intake/xlsm', json=_sample_intake_body('ОБР-Б'))
        assert xlsm_a.status_code == 200 and xlsm_b.status_code == 200

        cells_a = _letter_cells(xlsm_a.content)
        cells_b = _letter_cells(xlsm_b.content)
        assert cells_a['A44'] == 'Добрый день, Анна!'
        assert cells_a['A49'] == 'С уважением,'
        assert cells_a['A50'] == 'Менеджер по логистике, ООО «ПРИМЕР-А»'
        assert cells_a['A51'] == 'Иван Образцов'
        assert cells_a['A52'] == '+7 (000) 000-00-01, alpha@example.test'

        assert cells_b['A44'] == 'Добрый день, Мария!'
        assert cells_b['A49'] == 'С уважением,'
        assert cells_b['A50'] == 'Старший логист, ООО «ПРИМЕР-Б»'
        assert cells_b['A51'] == 'Елена Примерная'
        assert cells_b['A52'] == '+7 (000) 000-00-02, beta@example.test'
    finally:
        client_a.close()
        client_b.close()


def test_legacy_single_token_and_v1_cookie_compatibility(monkeypatch, tmp_path):
    monkeypatch.setenv('EPD_DIRECTORY_PATH', str(tmp_path / 'directory.json'))
    monkeypatch.setenv('EPD_AUTH_TOKEN', LEGACY_KEY)
    monkeypatch.setenv('EPD_AUTH_TOKENS', json.dumps({'mgr_a': KEY_ALPHA}))

    # Legacy v1 cookie signed with EPD_AUTH_TOKEN still validates as 'default'
    expiry = int(time.time()) + 3600
    payload = f'v1.{expiry}'
    sig = hmac.new(LEGACY_KEY.encode('utf-8'), payload.encode('utf-8'), hashlib.sha256).hexdigest()
    v1_cookie = f'{payload}.{sig}'
    assert session_user(v1_cookie) == 'default'

    with TestClient(app) as client:
        client.cookies.set(COOKIE, v1_cookie)
        sess = client.get('/intake/session').json()
        assert sess['mode'] == 'work' and sess['user'] == 'default'

        # Empty profile falls back to generic greeting and forwarder signatory
        xlsm = client.post('/intake/xlsm', json=_sample_intake_body('ОБР-ПУСТ'))
        assert xlsm.status_code == 200
        cells = _letter_cells(xlsm.content)
        assert cells['A44'] == 'Добрый день!'
        assert cells['A49'] == 'С уважением,'
        assert cells['A50'] == ''
        assert 'Образцов' in cells['A51']
        assert cells['A52'] == '+7-000-000-00-99'

        # Logging in with legacy EPD_AUTH_TOKEN works alongside EPD_AUTH_TOKENS
        login = client.post('/login', data={'password': LEGACY_KEY})
        assert login.status_code == 200
        assert login.json()['user'] == 'default'


def test_intake_page_contains_letter_signature_form():
    with TestClient(app) as client:
        html = client.get('/intake').text
        assert 'id="profile-panel"' in html
        assert 'Подпись для писем' in html
        assert '/intake/profile' in html


def test_rendered_ufz_has_no_epe_sheet_and_shifted_defined_names(monkeypatch, tmp_path):
    monkeypatch.setenv('EPD_DIRECTORY_PATH', str(tmp_path / 'directory.json'))
    monkeypatch.setenv('EPD_AUTH_TOKENS', json.dumps({'mgr_a': KEY_ALPHA}))
    with TestClient(app) as client:
        assert client.post('/login', data={'password': KEY_ALPHA}).status_code == 200
        resp = client.post('/intake/xlsm', json=_sample_intake_body('ОБР-31-Т'))
        assert resp.status_code == 200
    blob = resp.content
    with zipfile.ZipFile(TEMPLATE_PATH, 'r') as tmpl_zf:
        orig_vba = tmpl_zf.read('xl/vbaProject.bin')
    with zipfile.ZipFile(io.BytesIO(blob), 'r') as zf:
        names = zf.namelist()
        assert 'xl/worksheets/sheet3.xml' not in names
        assert 'xl/vbaProject.bin' in names and zf.read('xl/vbaProject.bin') == orig_vba
        for name in names:
            if name.endswith('.xml') or name.endswith('.rels'):
                text = zf.read(name).decode('utf-8', errors='ignore')
                assert 'форма ЭПЭ' not in text, f'stale reference in {name}'
                assert 'sheet3.xml' not in text, f'stale sheet3 ref in {name}'

        wb_xml = ET.fromstring(zf.read('xl/workbook.xml'))
        ns = {'s': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
        sheet_names = [s.attrib['name'] for s in wb_xml.findall('.//s:sheets/s:sheet', ns)]
        assert 'форма ЭПЭ' not in sheet_names
        assert sheet_names == [
            'ДАННЫЕ', '1. Поручение', '2. Эксп.расписка', '3. Доверенность',
            '4. ТН стр.1-2', 'Договор-заявка ТЭ', 'Договор-заявка ИПК',
            'Заявление', '.', 'Контрагенты', 'Водители_и_ТС',
        ]

        dot_index = sheet_names.index('.')
        dot_names = [
            dn.attrib['name']
            for dn in wb_xml.findall('.//s:definedNames/s:definedName', ns)
            if dn.attrib.get('localSheetId') == str(dot_index)
        ]
        assert len(dot_names) == 9

    wb = load_workbook(io.BytesIO(blob), keep_vba=True)
    try:
        expected_print_areas = {
            '1. Поручение': "'1. Поручение'!$A$1:$D$43",
            '2. Эксп.расписка': "'2. Эксп.расписка'!$A$1:$D$36",
            '3. Доверенность': "'3. Доверенность'!$A$1:$D$59",
            '4. ТН стр.1-2': "'4. ТН стр.1-2'!$A$1:$DG$122",
            'Договор-заявка ТЭ': "'Договор-заявка ТЭ'!$A$1:$D$46",
            'Договор-заявка ИПК': "'Договор-заявка ИПК'!$A$1:$D$44",
            'Заявление': "'Заявление'!$A$1:$K$67",
        }
        for sheet_name, expected_area in expected_print_areas.items():
            assert wb[sheet_name].print_area == expected_area
    finally:
        wb.close()


@pytest.mark.skipif(shutil.which('soffice') is None, reason='LibreOffice not installed')
def test_rendered_ufz_recalculates_in_libreoffice_and_reads_via_excel_to_card(monkeypatch, tmp_path):
    monkeypatch.setenv('EPD_DIRECTORY_PATH', str(tmp_path / 'directory.json'))
    monkeypatch.setenv('EPD_AUTH_TOKENS', json.dumps({'mgr_a': KEY_ALPHA}))
    with TestClient(app) as client:
        assert client.post('/login', data={'password': KEY_ALPHA}).status_code == 200
        assert client.put('/intake/profile', json={'greeting_name': 'Анна', 'sender_name': 'Иван Образцов'}).status_code == 200
        resp = client.post('/intake/xlsm', json=_sample_intake_body('ОБР-31'))
        assert resp.status_code == 200

    out_xlsm = tmp_path / 'UFZ_test.xlsm'
    out_xlsm.write_bytes(resp.content)

    cp = subprocess.run(
        ['soffice', '--headless', '--convert-to', 'pdf', '--outdir', str(tmp_path), str(out_xlsm)],
        capture_output=True,
        text=True,
        check=False,
    )
    assert cp.returncode == 0, cp.stderr
    assert (tmp_path / 'UFZ_test.pdf').exists()

    card = excel_to_card(str(out_xlsm))
    assert card.number == 'ОБР-31'
    assert card.customer.inn == '0000000025'
