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


class CargoItem(BaseModel):
    name: str
    places: int = 1
    weight_net: Optional[float] = None
    weight_gross: Optional[float] = None
    volume: Optional[float] = None
    country_code: str = "643"
    packaging: Optional[str] = None
    dimensions: Optional[str] = None


class ShipmentCard(BaseModel):
    """Карточка перевозки — единый источник данных для всех документов."""
    number: str = Field(..., description="Номер поручения / заявки")
    date: date_type = Field(default_factory=date_type.today)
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
    vehicle_type: str = "1"
    # Filled only by the Образец-линия contract sheet. Absent on the old template.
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
