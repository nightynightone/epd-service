"""Regression tests for tab-separated Word copy-paste parsers, IP normalization, order INN enrichment, and Russian address country defaults."""

from __future__ import annotations

from epd_service.company_rules import fill_check_values, _is_russian_address
from epd_service.intake.carrier_parser import parse_carrier_text
from epd_service.intake.driver_parser import parse_driver_text
from epd_service.intake.order_parser import _enrich_matching_order_parties


def test_driver_tab_separated_word_table_parses_fio_passport_license_and_make():
    text = "\n".join([
        "Данные по автомобилю №1",
        "наименование\tГАЗель",
        "год выпуска\t2024",
        "государственный регистрационный номер\tА 123 ВС 77",
        "модель\tGAZ SAMPLE NEXT",
        "VIN код\tX96A21R32R0000001",
        "цвет\tБелый",
        "кузов\tЕвротент с воротами",
        "грузоподъемность\t980 кг (фактическая 1500 кг)",
        "объем кузова\t20,3 м3",
        "собственник\tОбразцов И.У.",
        "Водитель\tОбразцов Иван Учебнович, 05.06.1989 г.р.",
        "паспорт\t40 01 №123456",
        "выдан\t01.12.09, ТП №10 ОУФМС по г. Примерску",
        "права\t№99 01 654321 до 25.12.31",
        "Тел\t+70000000001",
    ])
    parsed = parse_driver_text(text)
    d = parsed["driver"]
    assert d["make"] == "ГАЗель"
    assert "наименование" not in d["make"].lower()
    assert d["plate"] == "А123ВС77"
    assert d["last_name"] == "Образцов"
    assert d["first_name"] == "Иван"
    assert d["middle_name"] == "Учебнович"
    assert d["birth_date"] == "1989-06-05"
    assert d["passport_series"] == "4001"
    assert d["passport_number"] == "123456"
    assert d["passport_issued_date"] == "2009-12-01"
    assert "ОУФМС" in d["passport_issued_by"]
    assert d["license_series"] == "9901"
    assert d["license_number"] == "654321"
    assert "license_date" not in d  # expiry date after "до" must not become issue date
    assert d["capacity_t"] == "0.98"
    assert d["volume_m3"] == "20.3"
    assert d["phone"] == "+70000000001"


def test_driver_heuristic_fallback_handles_spaced_passport_and_short_license():
    text = "Водитель\tПримернов Пётр Сергеевич\nпаспорт 40 02 654321\nправа №77 05 112233\nмашина: наименование КАМАЗ А001АА77"
    parsed = parse_driver_text(text)
    d = parsed["driver"]
    assert d["last_name"] == "Примернов"
    assert d["passport_series"] == "4002"
    assert d["passport_number"] == "654321"
    assert d["license_series"] == "7705"
    assert d["license_number"] == "112233"
    assert d["make"].startswith("КАМАЗ") and "наименование" not in d["make"].lower()


def test_carrier_ip_tab_separated_word_card_normalizes_name_type_address_and_phone():
    text = "\n".join([
        "КАРТОЧКА ПРЕДПРИЯТИЯ",
        "Полное наименование предприятия\tИндивидуальный предприниматель Образцов Иван Учебнович",
        "Сокращенное наименование предприятия\tИП Образцов И.У.",
        "ИНН\t000000000184",
        "ОГРН\t318000000000001",
        "Юридический адрес\t190001, г. Примерск, ул. Учебная, д. 10, кв. 5",
        "Фактический адрес (для отправки корреспонденции)\t190002, г. Примерск, пр. Тестовый, д. 20",
        "Номер расчетного счета\t40802810000000000001",
        "Наименование учреждения банка\tООО «Банк Пример»",
        "Корр.счет банка\t30101810000000000001",
        "БИК\t044525000",
        "ЭДО СБИС\tID 2BE0000000000000000000000000000001",
        "Транспортный ЭДО\tID 2MH0000000000000000000000000000002",
        "Телефон (руководитель)\t+7 (000) 111-22-33 Иван",
        "Телефон (бухгалтерия)\t+7 (000) 444-55-66 Анна",
        "Индивидуальный предприниматель работает без печати",
    ])
    parsed = parse_carrier_text(text)
    assert len(parsed["entities"]) == 1
    e = parsed["entities"][0]
    assert e["type"] == "ИП"
    assert e["name"] == "ИП Образцов Иван Учебнович"
    assert e["short_name"] == "ИП Образцов И.У."
    assert e["signatory_fio"] == "Образцов Иван Учебнович"
    assert e["signatory_position"] == "Индивидуальный предприниматель"
    assert e["address"] == "190001, г. Примерск, ул. Учебная, д. 10, кв. 5"
    assert e["index"] == "190001"
    assert e["phone"] == "+7 (000) 111-22-33"
    assert "(руководитель)" not in e["phone"]
    assert e["bank_account"] == "40802810000000000001"
    assert e["bank_corr"] == "30101810000000000001"
    assert e["edo_id"] == "2MH0000000000000000000000000000002"


def test_order_party_enrichment_shares_inn_by_edo_or_normalized_name():
    parties = {
        "client": {"name": "АО «ОБРАЗЕЦ-ВОСТОК»", "edo_id": "2BE0000000000000000000000000000099"},
        "shipper": {"name": "АО “ОБРАЗЕЦ-ВОСТОК”, Россия", "inn": "0000000025", "kpp": "000001001", "edo_id": "2BE0000000000000000000000000000099"},
        "consignee": {"name": "АО «ОБРАЗЕЦ-ВОСТОК»"},
    }
    _enrich_matching_order_parties(parties)
    assert parties["client"]["inn"] == "0000000025"
    assert parties["client"]["kpp"] == "000001001"
    assert parties["consignee"]["inn"] == "0000000025"
    assert parties["consignee"]["kpp"] == "000001001"


def test_russian_address_allows_latin_brand_and_rejects_foreign_country():
    assert _is_russian_address("190000, г. Примерск, наб. Тестовая, д. 28, Лаборатория АО «Образец» (Группа ACME)")
    assert not _is_russian_address("Berlin, Alexanderplatz 1, Germany")
    assert not _is_russian_address("г. Алматы, Казахстан, ул. Абая, д. 1")

    filled = {
        "load.address": "183000, г. Северск, ул. Учебная, д. 8",
        "unload.address": "г. Примерск, наб. Тестовая, д. 28, Склад ООО «Образец» (Группа ACME)",
    }
    out = fill_check_values(filled)
    assert out["address.country_code"] == "643"
    assert out["address.country_name"] == "Россия"
