from __future__ import annotations

from typing import Any

from pydantic import BaseModel, Field


class ModulePayload(BaseModel):
    quote_ref: str = ""
    module_name: str
    description: str = ""
    instruction_text: str = ""
    estimated_hours: float = 0
    stock_on_hand: float = 0
    status: str = "Draft"
    existing_module_code: str | None = None
    expected_updated_on: str = ""


class ProductPayload(BaseModel):
    quote_ref: str = ""
    product_name: str
    description: str = ""
    revision: str = "R0"
    status: str = "Draft"
    existing_product_code: str | None = None
    expected_updated_on: str = ""


class ProjectPayload(BaseModel):
    quote_ref: str = ""
    project_name: str
    client_name: str = ""
    location: str = ""
    description: str = ""
    linked_product_code: str = ""
    status: str = "Planned"
    start_date: str = ""
    due_date: str = ""
    existing_project_code: str | None = None
    expected_updated_on: str = ""


class PartPayload(BaseModel):
    part_name: str
    part_number: str = ""
    qty: float = 0
    soh_qty: float = 0
    preferred_supplier: str = ""
    lead_time_days: int = 0
    unit_price: float = 0
    notes: str = ""


class TableUpsertPayload(BaseModel):
    key_name: str
    row: dict[str, Any] = Field(default_factory=dict)


class TablePatchPayload(BaseModel):
    key_name: str
    key_value: str
    updates: dict[str, Any] = Field(default_factory=dict)

