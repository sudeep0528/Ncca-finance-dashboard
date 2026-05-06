import os
import re
from collections import defaultdict
from datetime import datetime
from pathlib import Path
from typing import Any

from openpyxl import load_workbook


DEFAULT_WORKBOOK = "NCCA 2026 Finance Sheet - Internal.xlsx"


class DashboardLoader:
    def __init__(self, workbook_path: str | None = None) -> None:
        configured_path = workbook_path or os.getenv("NCCA_WORKBOOK_PATH", DEFAULT_WORKBOOK)
        self.workbook_path = Path(configured_path)

    def build_dashboard_context(self) -> dict[str, Any]:
        workbook = load_workbook(self.workbook_path, data_only=True)

        bank_sheet = self._pick_latest_sheet(workbook.sheetnames, r"(\d{4}) Bank Transactions")
        form_sheet = self._pick_latest_sheet(workbook.sheetnames, r"Form Responses(?: (\d+))?")
        balance_sheet = self._pick_latest_sheet(workbook.sheetnames, r"NCCA (\d{4}) Balance Sheet")

        bank_transactions = self._load_bank_transactions(workbook[bank_sheet]) if bank_sheet else []
        expense_claims = self._load_expense_claims(workbook[form_sheet]) if form_sheet else []
        balance_rows = self._load_balance_rows(workbook[balance_sheet]) if balance_sheet else []
        ground_usage = self._load_ground_usage(workbook["ExpensesPerGame"]) if "ExpensesPerGame" in workbook.sheetnames else []

        summary = self._build_summary(bank_transactions, expense_claims, ground_usage)
        monthly_series = self._build_monthly_series(bank_transactions)
        category_breakdown = self._build_category_breakdown(bank_transactions)
        team_breakdown = self._build_team_breakdown(balance_rows)
        expense_type_breakdown = self._build_expense_type_breakdown(expense_claims)

        return {
            "page_title": "NCCA Finance Dashboard",
            "workbook_name": self.workbook_path.name,
            "summary": summary,
            "monthly_series": monthly_series,
            "category_breakdown": category_breakdown,
            "team_breakdown": team_breakdown,
            "expense_type_breakdown": expense_type_breakdown,
            "bank_transactions": bank_transactions[:12],
            "expense_claims": expense_claims[:10],
            "ground_usage": ground_usage[:10],
            "balance_rows": balance_rows[:8],
            "last_updated": datetime.now().strftime("%B %d, %Y at %I:%M %p"),
        }

    def _pick_latest_sheet(self, sheet_names: list[str], pattern: str) -> str | None:
        matches: list[tuple[int, str]] = []
        regex = re.compile(pattern)
        for name in sheet_names:
            match = regex.fullmatch(name)
            if not match:
                continue
            tokens = [int(group) for group in match.groups() if group and group.isdigit()]
            rank = tokens[0] if tokens else 0
            matches.append((rank, name))
        if not matches:
            return None
        return sorted(matches)[-1][1]

    def _load_bank_transactions(self, sheet) -> list[dict[str, Any]]:
        rows: list[dict[str, Any]] = []
        for values in sheet.iter_rows(min_row=2, values_only=True):
            if not values or not values[0]:
                continue
            amount = self._to_number(values[2] if len(values) > 2 else None)
            row = {
                "date": self._format_date(values[0]),
                "season": values[1] or "",
                "amount": amount,
                "amount_display": self._format_currency(amount),
                "type": values[3] or "Uncategorized",
                "team": values[4] or "Shared",
                "category": values[5] or "General",
                "details": values[6] or "",
                "direction": "income" if amount >= 0 else "expense",
            }
            rows.append(row)
        rows.sort(key=lambda item: self._sort_date(item["date"]), reverse=True)
        return rows

    def _load_expense_claims(self, sheet) -> list[dict[str, Any]]:
        rows: list[dict[str, Any]] = []
        for values in sheet.iter_rows(min_row=2, values_only=True):
            if not values or not values[0]:
                continue
            amount = self._to_number(values[4] if len(values) > 4 else None)
            row = {
                "submitted_at": self._format_date(values[0]),
                "email": values[1] or "",
                "name": values[2] or "",
                "expense_date": self._format_date(values[3]) if len(values) > 3 else "",
                "amount": amount,
                "amount_display": self._format_currency(amount),
                "team": values[5] or "Shared",
                "expense_type": values[6] or "Other",
                "description": values[7] or "",
            }
            rows.append(row)
        rows.sort(key=lambda item: self._sort_date(item["submitted_at"]), reverse=True)
        return rows

    def _load_balance_rows(self, sheet) -> list[dict[str, Any]]:
        rows: list[dict[str, Any]] = []
        for values in sheet.iter_rows(min_row=2, values_only=True):
            if not values or not values[0]:
                continue
            rows.append(
                {
                    "line_item": values[0],
                    "club": self._format_currency(self._to_number(values[1] if len(values) > 1 else None)),
                    "c4": self._format_currency(self._to_number(values[2] if len(values) > 2 else None)),
                    "anchors": self._format_currency(self._to_number(values[3] if len(values) > 3 else None)),
                    "budget": self._format_currency(self._to_number(values[5] if len(values) > 5 else None)),
                    "balance": self._format_currency(self._to_number(values[6] if len(values) > 6 else None)),
                    "notes": values[7] or "",
                }
            )
        return rows

    def _load_ground_usage(self, sheet) -> list[dict[str, Any]]:
        rows: list[dict[str, Any]] = []
        for values in sheet.iter_rows(min_row=2, values_only=True):
            if not values:
                continue
            if not any(values[:7]):
                continue
            ump_fee = self._to_number(values[5] if len(values) > 5 else None)
            rows.append(
                {
                    "date": self._format_date(values[0]),
                    "home": values[1] or "",
                    "away": values[2] or "",
                    "ground": values[3] or "",
                    "game_type": values[4] or "",
                    "ump_fee": self._format_currency(ump_fee),
                    "umpire_paid": values[6] or "",
                    "paid_by": values[7] or "",
                }
            )
        return rows

    def _build_summary(
        self,
        bank_transactions: list[dict[str, Any]],
        expense_claims: list[dict[str, Any]],
        ground_usage: list[dict[str, Any]],
    ) -> dict[str, Any]:
        income_total = sum(item["amount"] for item in bank_transactions if item["amount"] > 0)
        expense_total = sum(abs(item["amount"]) for item in bank_transactions if item["amount"] < 0)
        pending_claims = sum(item["amount"] for item in expense_claims)
        return {
            "income_total": self._format_currency(income_total),
            "expense_total": self._format_currency(expense_total),
            "net_balance": self._format_currency(income_total - expense_total),
            "pending_claims": self._format_currency(pending_claims),
            "ground_events": len(ground_usage),
            "transaction_count": len(bank_transactions),
        }

    def _build_monthly_series(self, bank_transactions: list[dict[str, Any]]) -> list[dict[str, Any]]:
        monthly: dict[tuple[int, int], dict[str, float]] = defaultdict(lambda: {"income": 0.0, "expense": 0.0})
        for item in bank_transactions:
            date_key = self._month_key(item["date"])
            if item["amount"] >= 0:
                monthly[date_key]["income"] += item["amount"]
            else:
                monthly[date_key]["expense"] += abs(item["amount"])
        series = []
        for month in sorted(monthly.keys()):
            series.append(
                {
                    "label": datetime(month[0], month[1], 1).strftime("%b %Y"),
                    "income": round(monthly[month]["income"], 2),
                    "expense": round(monthly[month]["expense"], 2),
                }
            )
        return series[-6:]

    def _build_category_breakdown(self, bank_transactions: list[dict[str, Any]]) -> list[dict[str, Any]]:
        totals: dict[str, float] = defaultdict(float)
        for item in bank_transactions:
            key = item["type"] if item["amount"] >= 0 else item["type"]
            totals[key] += abs(item["amount"])
        return self._top_breakdown(totals)

    def _build_team_breakdown(self, balance_rows: list[dict[str, Any]]) -> list[dict[str, Any]]:
        totals = defaultdict(float)
        for row in balance_rows:
            totals["Club"] += self._parse_currency(row["club"])
            totals["C4"] += self._parse_currency(row["c4"])
            totals["Anchors"] += self._parse_currency(row["anchors"])
        return self._top_breakdown(totals)

    def _build_expense_type_breakdown(self, expense_claims: list[dict[str, Any]]) -> list[dict[str, Any]]:
        totals: dict[str, float] = defaultdict(float)
        for item in expense_claims:
            totals[item["expense_type"]] += item["amount"]
        return self._top_breakdown(totals)

    def _top_breakdown(self, totals: dict[str, float]) -> list[dict[str, Any]]:
        rows = [{"label": key, "value": round(value, 2)} for key, value in totals.items() if value]
        rows.sort(key=lambda item: item["value"], reverse=True)
        grand_total = sum(row["value"] for row in rows) or 1
        for row in rows:
            row["value_display"] = self._format_currency(row["value"])
            row["percent"] = round((row["value"] / grand_total) * 100, 1)
        return rows[:6]

    def _format_date(self, value: Any) -> str:
        if value is None or value == "":
            return ""
        if isinstance(value, datetime):
            return value.strftime("%Y-%m-%d")
        text = str(value).strip()
        for fmt in ("%m/%d/%Y", "%m/%d/%y", "%Y-%m-%d", "%m/%d/%Y %H:%M:%S"):
            try:
                return datetime.strptime(text, fmt).strftime("%Y-%m-%d")
            except ValueError:
                continue
        return text

    def _sort_date(self, value: str) -> datetime:
        for fmt in ("%Y-%m-%d", "%m/%d/%Y", "%m/%d/%y"):
            try:
                return datetime.strptime(value, fmt)
            except ValueError:
                continue
        return datetime.min

    def _month_key(self, value: str) -> tuple[int, int]:
        parsed = self._sort_date(value)
        if parsed == datetime.min:
            return (1900, 1)
        return (parsed.year, parsed.month)

    def _to_number(self, value: Any) -> float:
        if value in (None, ""):
            return 0.0
        if isinstance(value, (int, float)):
            return float(value)
        text = str(value).replace("$", "").replace(",", "").strip()
        if not text:
            return 0.0
        try:
            return float(text)
        except ValueError:
            return 0.0

    def _format_currency(self, value: float) -> str:
        return f"${value:,.2f}"

    def _parse_currency(self, value: str) -> float:
        return self._to_number(value)
