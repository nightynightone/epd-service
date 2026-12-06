# Official schemas

Download checks a generated file against an XSD only when that file was published by the Federal Tax Service and is stored under `epd_service/schemas/official/`. This project does not ship a schema of its own and does not call one official.

## ЭЗЗ

Taken from the attachments on the FNS page for приказ ФНС России от 13.02.2023 № ЕД-7-26/108@ (https://www.nalog.gov.ru/rn77/about_fts/docs/13196711/):

- `ON_ZAKZVGO_1_969_01_05_01_01.xsd` — shipper title, from the zip «xsd-схемы (версия от 25.12.2024)». This is the document the service generates. A download is refused when this schema rejects the XML.
- `ON_ZAKZVPER_1_969_02_05_01_02.xsd` — carrier title from the same zip.
- `ON_ZAKZVPER_1_969_02_05_01_03.xsd` — the file the same page links as the schema effective from 01.01.2026. It is the carrier title, not the shipper title, so it is not applied to the XML this service builds.

Schematron annotations inside those files are not executed. The check is the XSD.

## ПЭ

Приказ ФНС России от 28.04.2026 № ЕД-1-26/277@ names the schema `ON_POREXPKLT_1_958_05_05_01_xx.xsd`. That file is not in the repository. The FNS file path returned 404, and format.nalog.ru did not return a schema. Nothing here is substituted for it.

Until that file is added under the official name, a ПЭ download is not an XSD validation. The readiness list follows the order's tables: `ДогТрЭксп` (number and date), `ВесНетто`, and the signer's surname and name are required. `ВрДостГр` is optional; when the order gives both ends of the window it is written as `ЧЧ:ММ-ЧЧ:ММ+03:00`. `+03:00` is the Moscow offset this generator writes, not a value read from the order.

## ЭТрН

Приказ ФНС России от 09.12.2021 № ЕД-7-26/1065@ names `ON_TRNACLGROT_1_973_01_05_01_xx.xsd`. That file was not found. An ЭТрН download is not checked against an official schema.
