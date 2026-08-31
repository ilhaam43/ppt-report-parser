from __future__ import annotations

from typing import Literal

from pydantic import BaseModel, Field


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
    tables: TableAssets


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
    tables: TableAssets
