"""Fictional directory for the public page.

Names are marked as samples. There are no tax ids, bank accounts, ЭДО ids,
passport numbers, or licence numbers: those are not invented here.
"""

from __future__ import annotations

from copy import deepcopy


def demo_directory() -> dict:
    return deepcopy(_DEMO)


_DEMO = {
    "counterparties": [
        {
            "short_name": "Образец-заказчик",
            "type": "ЮЛ",
            "name": "ООО «Образец-заказчик»",
            "address": "Город Пример, улица Образцовая, дом 1",
            "note": "ОБРАЗЕЦ. Вымышленная организация, не из рабочего справочника.",
        },
        {
            "short_name": "Образец-экспедитор",
            "type": "ЮЛ",
            "name": "ООО «Образец-экспедитор»",
            "address": "Город Пример, улица Образцовая, дом 2",
            "note": "ОБРАЗЕЦ. Вымышленная организация, не из рабочего справочника.",
        },
    ],
    "drivers": [
        {
            "key": "Образцов П.П. А000АА00",
            "last_name": "Образцов",
            "first_name": "Пётр",
            "middle_name": "Петрович",
            "plate": "А000АА00",
            "make": "ОБРАЗЕЦ",
            "note": "ОБРАЗЕЦ. Вымышленный водитель, госномер не настоящий.",
        }
    ],
}
