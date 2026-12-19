from datetime import date as date_type, datetime
from typing import Optional, List
from pydantic import BaseModel, Field


class Party(BaseModel):
    """Сторона (заказчик, экспедитор, ГО, ГП)."""
    name: str = Field(..., description="Наименование или ФИО")
    inn: Optional[str] = None
    kpp: Optional[str] = None
    ogrn: Optional[str] = None
    ogrn_date: Optional[date_type] = None
    address: Optional[str] = None
    phone: Optional[str] = None
    is_individual: bool = False
    last_name: Optional[str] = None
    first_name: Optional[str] = None
    middle_name: Optional[str] = None
    # Separate from the legal name: the person who signs, plus the EDO participant id.
    edo_id: Optional[str] = None
    email: Optional[str] = None
    contact_person: Optional[str] = None
    signer: Optional[str] = None
    signer_position: Optional[str] = None
    signer_basis: Optional[str] = None
    ati_code: Optional[str] = None
    postal_index: Optional[str] = None
    region_code: Optional[str] = None
    party_type: Optional[str] = None


class CargoItem(BaseModel):
    name: str
    places: Optional[int] = None
    weight_net: Optional[float] = None
    weight_gross: Optional[float] = None
    volume: Optional[float] = None
    country_code: str = ""
    origin_country_name: Optional[str] = None
    dangerous: Optional[str] = None
    restricted: Optional[str] = None
    state_system: Optional[str] = None
    has_packaging: Optional[str] = None
    has_hs_code: Optional[str] = None
    packaging: Optional[str] = None
    dimensions: Optional[str] = None
    package_code: Optional[str] = None
    marking: Optional[str] = None
    condition: Optional[str] = None
    hs_code: Optional[str] = None
    currency_code: Optional[str] = None
    food_flag: Optional[str] = None
    sanitary_notes: Optional[str] = None
    # Numeric cargo facts the ЭЗЗ and ЭТрН schemas require and the text
    # "dimensions" cell does not carry.
    height_m: Optional[float] = None
    length_m: Optional[float] = None
    width_m: Optional[float] = None
    mass_method: Optional[str] = None
    distributable: Optional[str] = None
    divisible: Optional[str] = None


class ShipmentCard(BaseModel):
    """Карточка перевозки — единый источник данных для всех документов."""
    number: str = Field(..., description="Номер поручения / заявки")
    date: Optional[date_type] = None
    customer: Party
    forwarder: Party
    shipper: Party
    consignee: Party
    loading_address: str
    unloading_address: str
    loading_date: Optional[date_type] = None
    unloading_date: Optional[date_type] = None
    cargo_items: List[CargoItem] = Field(default_factory=list)
    contract_number: Optional[str] = None
    contract_date: Optional[date_type] = None
    vehicle_type: str = ""
    address_country_code: Optional[str] = None
    address_country_name: Optional[str] = None
    cargo_docs: Optional[str] = None
    transport_sign: Optional[str] = None
    signer_authority: Optional[str] = None
    signer_status: Optional[str] = None
    operation_text: Optional[str] = None
    fact_title: Optional[str] = None
    lease_doc_name: Optional[str] = None
    lease_doc_number: Optional[str] = None
    lease_doc_date: Optional[date_type] = None
    # Filled by the old contract sheet and by EPD-SHEET v1. Absent on the old flat template.
    carrier: Optional[Party] = None
    route: Optional[str] = None
    vehicle_count: Optional[int] = None
    vehicle_note: Optional[str] = None
    temperature_mode: Optional[str] = None
    seal: Optional[str] = None
    special_conditions: Optional[str] = None
    loading_window: Optional[str] = None
    unloading_window: Optional[str] = None
    loading_method: Optional[str] = None
    cargo_value: Optional[float] = None
    insurance_policy: Optional[str] = None
    accompanying_documents: Optional[str] = None
    freight_rate: Optional[float] = None
    payment_terms: Optional[str] = None
    vehicle: Optional[str] = None
    driver_name: Optional[str] = None
    driver_passport: Optional[str] = None
    driver_phone: Optional[str] = None
    shipper_contact: Optional[str] = None
    consignee_contact: Optional[str] = None
    customer_signatory: Optional[str] = None
    carrier_signatory: Optional[str] = None
    # Filled by the EPD-SHEET v1 key-value sheet. Absent on the old templates.
    schema_version: Optional[str] = None
    template_version: Optional[str] = None
    trn_number: Optional[str] = None
    doc_func: Optional[str] = None
    doc_city: Optional[str] = None
    contract_name: Optional[str] = None
    go_is_forwarder: Optional[bool] = None
    loader_same_as_go: Optional[str] = None
    owner_same_as_go: Optional[str] = None
    notify_on_arrival: Optional[bool] = None
    forwarder_takes_cargo: Optional[bool] = None
    loading_time_from: Optional[str] = None
    loading_time_to: Optional[str] = None
    loading_date_to: Optional[date_type] = None
    unloading_time_from: Optional[str] = None
    unloading_time_to: Optional[str] = None
    load_lat: Optional[float] = None
    load_lon: Optional[float] = None
    pickup_address: Optional[str] = None
    pickup_datetime: Optional[str] = None
    loading_arrived_at: Optional[str] = None
    loading_departed_at: Optional[str] = None
    redirect_party: Optional[str] = None
    vehicle_make: Optional[str] = None
    vehicle_model: Optional[str] = None
    vehicle_vin: Optional[str] = None
    vehicle_color: Optional[str] = None
    vehicle_body_type: Optional[str] = None
    vehicle_plate: Optional[str] = None
    trailer_plate: Optional[str] = None
    trailer_type: Optional[str] = None
    vehicle_ownership: Optional[str] = None
    trailer_ownership: Optional[str] = None
    vehicle_capacity_t: Optional[float] = None
    vehicle_volume_m3: Optional[float] = None
    vehicle_sts: Optional[str] = None
    vehicle_kind: Optional[str] = None
    driver_last_name: Optional[str] = None
    driver_first_name: Optional[str] = None
    driver_middle_name: Optional[str] = None
    driver_passport_series: Optional[str] = None
    driver_passport_number: Optional[str] = None
    driver_passport_issued_by: Optional[str] = None
    driver_passport_issued_date: Optional[date_type] = None
    driver_license_series: Optional[str] = None
    driver_license_number: Optional[str] = None
    driver_license_date: Optional[date_type] = None
    driver_waybill: Optional[str] = None
    rate_vat_percent: Optional[float] = None
    insurance_premium_percent: Optional[float] = None
    insurance_premium_rub: Optional[float] = None
    insurance_policy_date: Optional[date_type] = None
    insurance_insurer: Optional[str] = None
    warnings: List[str] = Field(default_factory=list)
    # Sheet keys that were present, used to tell a later document which fields are still empty.
    source_keys: dict[str, str] = Field(default_factory=dict, exclude=True)
    key_labels: dict[str, str] = Field(default_factory=dict, exclude=True)
    key_cells: dict[str, str] = Field(default_factory=dict, exclude=True)
