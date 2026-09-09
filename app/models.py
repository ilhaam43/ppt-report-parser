from __future__ import annotations

from typing import Literal

from pydantic import BaseModel, Field, model_validator


class KPI(BaseModel):
    total_ticket: float
    ticket_down: float
    ticket_others: float
    mttr_all: float
    mttr_down: float
    mttr_gross: float | None = None
    average_pending: float | None = None
    travel_time: float | None = None


class SLA(BaseModel):
    average_mttr: float
    total_achievement: float
    resolution_achievement: float | None = None
    regular_update_achievement: float | None = None
    ticket_comply: str | None = None


class Narrative(BaseModel):
    operational_concern: str = "-"
    improvement: str = "-"


class ChartAssets(BaseModel):
    ticket_category: str = Field(description="PNG dalam base64 atau data URI")
    travel_category: str
    trend_all: str
    trend_down: str
    long_contributor: str
    average_contributor: str


class TableAssets(BaseModel):
    all_ticket_table: str = Field(description="PNG dalam base64 atau data URI")
    down_ticket_table: str
    long_contributor_table: str
    pending_category_table: str
    travel_summary_table: str
    sla_summary_table: str
    top10_table: str


class NativeTable(BaseModel):
    headers: list[str]
    rows: list[list[str]]


class TableData(BaseModel):
    all_ticket: NativeTable
    down_ticket: NativeTable
    long_contributor: NativeTable
    pending_category: NativeTable
    travel_summary: NativeTable
    sla_summary: NativeTable
    top10: NativeTable


class WeeklyPptRequest(BaseModel):
    schema_version: str = "1.0"
    report_type: Literal["WEEKLY"] = "WEEKLY"
    period_label: str
    period_short: str
    week_label: str
    output_file_name: str = "WeeklyPerformance_Report.pptx"
    kpi: KPI
    sla: SLA
    narrative: Narrative
    charts: ChartAssets
    tables: TableAssets | None = None
    table_data: TableData | None = None

    @model_validator(mode="after")
    def validate_table_source(self) -> "WeeklyPptRequest":
        if self.tables is None and self.table_data is None:
            raise ValueError("Payload harus mempunyai tables atau table_data")
        if self.schema_version == "2.0" and self.table_data is None:
            raise ValueError("Payload schema 2.0 wajib mempunyai table_data")
        return self


class MonthlyPptRequest(BaseModel):
    schema_version: str = "1.0"
    report_type: Literal["MONTHLY"] = "MONTHLY"
    period_label: str
    period_short: str
    month_label: str | None = None
    output_file_name: str = "MonthlyPerformance_Report.pptx"
    kpi: KPI
    sla: SLA
    narrative: Narrative
    charts: ChartAssets
    tables: TableAssets | None = None
    table_data: TableData | None = None

    @model_validator(mode="after")
    def validate_table_source(self) -> "MonthlyPptRequest":
        if self.tables is None and self.table_data is None:
            raise ValueError("Payload harus mempunyai tables atau table_data")
        if self.schema_version == "2.0" and self.table_data is None:
            raise ValueError("Payload schema 2.0 wajib mempunyai table_data")
        return self
