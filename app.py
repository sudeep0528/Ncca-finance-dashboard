from flask import Flask, render_template

from dashboard.data_loader import DashboardLoader


app = Flask(__name__)
loader = DashboardLoader()


@app.route("/")
def index():
    try:
        context = loader.build_dashboard_context()
    except FileNotFoundError:
        context = {
            "page_title": "NCCA Finance Dashboard",
            "workbook_name": loader.workbook_path.name,
            "summary": {
                "income_total": "$0.00",
                "expense_total": "$0.00",
                "net_balance": "$0.00",
                "pending_claims": "$0.00",
                "ground_events": 0,
                "transaction_count": 0,
            },
            "monthly_series": [],
            "category_breakdown": [],
            "team_breakdown": [],
            "expense_type_breakdown": [],
            "bank_transactions": [],
            "expense_claims": [],
            "ground_usage": [],
            "balance_rows": [],
            "last_updated": "Workbook not found",
            "load_error": f"Workbook not found: {loader.workbook_path}",
        }
    return render_template("index.html", **context)


if __name__ == "__main__":
    app.run(debug=True)
