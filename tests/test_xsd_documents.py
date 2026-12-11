"""The three official documents: valid XML, or a 400 that names the gap."""

from datetime import date

import pytest
from fastapi.testclient import TestClient

from epd_service.api.main import app, shipments
from epd_service.generators.etrn import generate_etrn
from epd_service.generators.ezz import generate_ezz
from epd_service.generators.fns_xml import DocumentIncomplete
from epd_service.generators.pe1 import generate_pe1
from epd_service.models.shipment import CargoItem, Party, ShipmentCard
from epd_service.xsd_check import validate_xml
from tests.session_login import login_work


def _party(name, inn, kpp=None, *, individual=False):
    data = {
        "name": name,
        "inn": inn,
        "kpp": kpp,
        "is_individual": individual,
        "address": "г. Образцов, ул. Учебная, д. 1",
        "phone": "+7-000-000-00-01",
        "signer": "Образцов Артём Учебнович",
        "signer_position": "Генеральный директор",
    }
    if individual:
        data.update({
            "last_name": "Образцов",
            "first_name": "Пётр",
            "middle_name": "Учебнович",
            "signer": "Образцов Пётр Учебнович",
            "signer_position": "Индивидуальный предприниматель",
        })
    return Party(**data)


def _card(**overrides) -> ShipmentCard:
    data = {
        "number": "ОБРАЗЕЦ-1",
        "date": date(2026, 11, 25),
        "customer": _party("ИП Образцов Пётр Учебнович", "969600018425", individual=True),
        "forwarder": _party("ООО «Образец-экспедитор»", "9696000180", "969601001"),
        "shipper": _party("ООО «Образец-склад»", "9696000575", "969605001"),
        "consignee": _party("ООО «Образец-получатель»", "9696000328", "969603001"),
        "carrier": _party("ООО «Образец-перевозчик»", "9696000409", "969604001"),
        "loading_address": "г. Примерск, ул. Образцовая, д. 8",
        "unloading_address": "г. Образцов, ул. Учебная, д. 2",
        "loading_date": date(2026, 11, 23),
        "loading_time_from": "09:30",
        "unloading_date": date(2026, 11, 24),
        "unloading_time_from": "09:00",
        "unloading_time_to": "10:00",
        "pickup_address": "склад Образец",
        "pickup_datetime": "23.11.2026 09:30",
        "loading_arrived_at": "23.11.2026 10:00",
        "loading_departed_at": "23.11.2026 12:00",
        "contract_number": "ТЕО-ОБРАЗЕЦ",
        "contract_date": date(2026, 10, 26),
        "special_conditions": "ремни",
        "vehicle_body_type": "тент",
        "vehicle_make": "ГАЗ 3302",
        "vehicle_plate": "А000АА00",
        "vehicle_type": "1",
        "vehicle_kind": "1",
        "vehicle_ownership": "1",
        "contract_name": "Договор транспортной экспедиции",
        "address_country_code": "643",
        "address_country_name": "Россия",
        "cargo_docs": "0",
        "transport_sign": "0",
        "signer_authority": "1",
        "signer_status": "1",
        "doc_func": "Заказ",
        "go_is_forwarder": False,
        "notify_on_arrival": False,
        "operation_text": "Передача груза водителю",
        "fact_title": "Транспортная накладная, информация грузоотправителя",
        "vehicle_capacity_t": 20,
        "vehicle_volume_m3": 82,
        "driver_last_name": "Образцов",
        "driver_first_name": "Дмитрий",
        "driver_middle_name": "Учебнович",
        "driver_phone": "+7-000-000-00-03",
        "redirect_party": "Грузоотправитель",
        "loader_same_as_go": "1",
        "owner_same_as_go": "1",
        "cargo_items": [CargoItem(
            name="оборудование",
            places=4,
            weight_net=1000.25,
            weight_gross=1234.5,
            volume=40,
            packaging="паллеты",
            package_code="PX",
            marking="Отсутствует",
            condition="Без видимых повреждений",
            food_flag="нет",
            height_m=1.7,
            length_m=1.2,
            width_m=0.8,
            mass_method="01",
            distributable="0",
            divisible="0",
            country_code="643",
            origin_country_name="Россия",
            dangerous="0",
            restricted="0",
            state_system="0",
            has_packaging="0",
            has_hs_code="0",
        )],
    }
    data.update(overrides)
    return ShipmentCard(**data)


def test_three_documents_match_the_official_schemas():
    card = _card()
    documents = (
        ("pe1", generate_pe1(card, "", "2BM-OBRAZEC-SENDER"), "utf-8", "1110486"),
        ("ezz", generate_ezz(card), "windows-1251", "1110361"),
        ("etrn", generate_etrn(card, "", "", "2BM-OBRAZEC-SENDER"), "windows-1251", "1110339"),
    )
    for name, xml, encoding, knd in documents:
        result = validate_xml(name, xml, encoding)
        assert result["ok"] is True, result["errors"]
        assert knd in xml
        assert "0000000000" not in xml
        assert "000000000000" not in xml
        assert "PLACEHOLDER" not in xml
        assert 'КПП="000000000"' not in xml
        file_id = xml.split('ИдФайл="', 1)[1].split('"', 1)[0]
        assert file_id.startswith("ON_")
        assert "_000_" not in file_id
        assert "2BM-OBRAZEC-SENDER" in file_id or name == "ezz"


def test_empty_recipient_is_an_empty_segment_and_zeros_are_not_invented():
    xml = generate_pe1(_card(), expeditor_box_id="000", client_box_id="2BM-OBRAZEC-SENDER")
    file_id = xml.split('ИдФайл="', 1)[1].split('"', 1)[0]
    assert file_id.startswith("ON_POREXPKLT__2BM-OBRAZEC-SENDER_0_")
    assert "000" not in file_id.split("_0_")[0]

    bare = _card(customer=Party(name="ООО «Образец»", inn="", kpp=""))
    with pytest.raises(DocumentIncomplete) as exc:
        generate_pe1(bare)
    assert "ИНН заказчика" in str(exc.value)
    assert "0000000000" not in str(exc.value)

    invalid = _card(forwarder=_party("ООО «Образец-экспедитор»", "0000000018", "000000001"))
    with pytest.raises(DocumentIncomplete) as bad:
        generate_pe1(invalid)
    assert "0000000018" in str(bad.value)
    assert "не проходит шаблон XSD" in str(bad.value)


def test_pe1_without_required_fields_is_400(monkeypatch):
    shipments.clear()
    with TestClient(app) as client:
        login_work(client, monkeypatch)
        card = _card(
            contract_number=None,
            contract_date=None,
            cargo_items=[CargoItem(name="оборудование", weight_gross=1234.5, places=4)],
            customer=Party(name="ООО «Образец-заказчик»", signer=""),
        )
        created = client.post("/shipments", json=card.model_dump(mode="json"))
        assert created.status_code == 200, created.text
        response = client.post(f"/shipments/{created.json()['id']}/documents/pe1")
    assert response.status_code == 400
    detail = response.json()["detail"]
    assert "Не заполнены обязательные поля" in detail
    assert "вес нетто" in detail
    assert "договор" in detail
    assert "подписанта" in detail
    assert "ИНН заказчика" in detail
    shipments.clear()
