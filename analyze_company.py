import argparse
import json
import urllib.request
from openpyxl import Workbook


SEC_TICKERS_URL = "https://www.sec.gov/files/company_tickers.json"
SEC_COMPANYFACTS_URL = "https://data.sec.gov/api/xbrl/companyfacts/CIK{cik}.json"


STATEMENTS = {
    "Income Statement": {
        "Revenue": [
            "RevenueFromContractWithCustomerExcludingAssessedTax",
            "Revenues",
            "SalesRevenueNet",
        ],
        "Cost of Revenue": [
            "CostOfRevenue",
            "CostOfGoodsAndServicesSold",
            "CostOfGoodsSold",
        ],
        "Gross Profit": [
            "GrossProfit",
        ],
        "Research and Development": [
            "ResearchAndDevelopmentExpense",
        ],
        "Operating Income": [
            "OperatingIncomeLoss",
        ],
        "Interest Expense": [
            "InterestExpenseNonOperating",
            "InterestExpense",
        ],
        "Pretax Income": [
            "IncomeLossFromContinuingOperationsBeforeIncomeTaxesExtraordinaryItemsNoncontrollingInterest",
            "IncomeLossFromContinuingOperationsBeforeIncomeTaxesMinorityInterestAndIncomeLossFromEquityMethodInvestments",
            "IncomeLossFromContinuingOperationsBeforeIncomeTaxes",
        ],
        "Income Tax Expense": [
            "IncomeTaxExpenseBenefit",
        ],
        "Net Income": [
            "NetIncomeLoss",
        ],
        "Diluted EPS": [
            "EarningsPerShareDiluted",
        ],
    },
    "Balance Sheet": {
        "Cash and Equivalents": [
            "CashAndCashEquivalentsAtCarryingValue",
        ],
        "Current Assets": [
            "AssetsCurrent",
        ],
        "Total Assets": [
            "Assets",
        ],
        "Current Liabilities": [
            "LiabilitiesCurrent",
        ],
        "Current Debt": [
            "LongTermDebtCurrent",
            "ShortTermBorrowings",
        ],
        "Long-Term Debt": [
            "LongTermDebtNoncurrent",
            "LongTermDebtAndFinanceLeaseObligationsNoncurrent",
        ],
        "Total Liabilities": [
            "Liabilities",
        ],
        "Shareholders Equity": [
            "StockholdersEquity",
            "StockholdersEquityIncludingPortionAttributableToNoncontrollingInterest",
        ],
    },
    "Cash Flow": {
        "Operating Cash Flow": [
            "NetCashProvidedByUsedInOperatingActivities",
        ],
        "Capital Expenditures": [
            "PaymentsToAcquirePropertyPlantAndEquipment",
        ],
        "Depreciation and Amortization": [
            "DepreciationDepletionAndAmortization",
            "DepreciationAndAmortization",
            "DepreciationDepletionAndAmortizationExpense",
            "Depreciation",
            "DepreciationAmortizationAndAccretionNet",
        ],
        "Stock-Based Compensation": [
            "ShareBasedCompensation",
        ],
        "Share Repurchases": [
            "PaymentsForRepurchaseOfCommonStock",
        ],
        "Dividends Paid": [
            "PaymentsOfDividends",
            "PaymentsOfDividendsCommonStock",
        ],
    },
}


def get_json(url, email):
    headers = {
        "User-Agent": f"Value Investing Platform {email}",
        "Accept": "application/json",
        "Accept-Encoding": "identity",
    }

    request = urllib.request.Request(url, headers=headers)

    with urllib.request.urlopen(request, timeout=30) as response:
        raw = response.read()
        text = raw.decode("utf-8")
        return json.loads(text)


def find_cik(ticker, email):
    data = get_json(SEC_TICKERS_URL, email)
    ticker = ticker.upper()

    for item in data.values():
        if item["ticker"].upper() == ticker:
            cik = str(item["cik_str"]).zfill(10)
            company_name = item["title"]
            return cik, company_name

    raise ValueError(f"Ticker not found: {ticker}")


def get_annual_values(facts, possible_tags):
    us_gaap = facts["facts"]["us-gaap"]

    for tag in possible_tags:
        tag_data = us_gaap.get(tag)

        if tag_data is None:
            continue

        units = tag_data.get("units", {})

        preferred_units = ["USD", "shares", "USD/shares", "pure"]

        selected_unit = None
        for unit in preferred_units:
            if unit in units:
                selected_unit = unit
                break

        if selected_unit is None:
            continue

        tag_facts = units[selected_unit]
        annual_values = {}

        for fact in tag_facts:
            if fact.get("form") == "10-K" and fact.get("fp") == "FY":
                value = fact.get("val")
                end_date = fact.get("end")
                filed = fact.get("filed", "")

                if value is None or end_date is None:
                    continue

                year = int(end_date[:4])
                existing = annual_values.get(year)

                if existing is None or filed > existing["filed"]:
                    annual_values[year] = {
                        "value": value,
                        "filed": filed,
                        "tag": tag,
                        "unit": selected_unit,
                    }

        if annual_values:
            return annual_values, tag, selected_unit

    return {}, None, None


def write_statement_sheet(workbook, sheet_name, statement_data, years):
    sheet = workbook.create_sheet(sheet_name)

    sheet.cell(row=1, column=1, value="Line Item")

    for col, year in enumerate(years, start=2):
        sheet.cell(row=1, column=col, value=year)

    sheet.cell(row=1, column=len(years) + 2, value="SEC Tag Used")

    for row, (line_item, data) in enumerate(statement_data.items(), start=2):
        sheet.cell(row=row, column=1, value=line_item)

        annual_values = data["annual_values"]

        for col, year in enumerate(years, start=2):
            value = annual_values.get(year, {}).get("value")

            if sheet_name == "Income Statement" and line_item == "Cost of Revenue" and value is None:
                revenue = statement_data["Revenue"]["annual_values"].get(year, {}).get("value")
                gross_profit = statement_data["Gross Profit"]["annual_values"].get(year, {}).get("value")

                if revenue is not None and gross_profit is not None:
                value = revenue - gross_profit

            if line_item == "Capital Expenditures" and value is not None:
                value = -abs(value)

            sheet.cell(row=row, column=col, value=value)

        sheet.cell(row=row, column=len(years) + 2, value=data["tag_used"])

    for column in sheet.columns:
        max_length = 0
        column_letter = column[0].column_letter

        for cell in column:
            if cell.value is not None:
                max_length = max(max_length, len(str(cell.value)))

        sheet.column_dimensions[column_letter].width = min(max_length + 2, 40)

def add_ratios_sheet(workbook, years):
    ratios = workbook.create_sheet("Ratios")

    ratios.cell(row=1, column=1, value="Metric")

    for col, year in enumerate(years, start=2):
        ratios.cell(row=1, column=col, value=year)

    ratio_rows = [
        "Gross Margin",
        "Net Margin",
        "Free Cash Flow",
        "FCF Margin",
        "Current Ratio",
        "Debt / Equity",
        "ROE",
        "Approx. Invested Capital",
        "ROIC",
        "Risk-Free Rate",
        "Beta",
        "Market Risk Premium",
        "Cost of Equity",
        "Pre-Tax Cost of Debt",
        "Tax Rate",
        "After-Tax Cost of Debt",
        "Equity Weight",
        "Debt Weight",
        "WACC",
        "ROIC - WACC",
        "Owner Earnings",
        "Owner Earnings Margin",
    ]

    for row, metric in enumerate(ratio_rows, start=2):
        ratios.cell(row=row, column=1, value=metric)

    for col in range(2, len(years) + 2):
        letter = ratios.cell(row=1, column=col).column_letter

        # Basic profitability/cash flow
        ratios.cell(row=2, column=col, value=f"=IFERROR('Income Statement'!{letter}4/'Income Statement'!{letter}2,\"\")")
        ratios.cell(row=3, column=col, value=f"=IFERROR('Income Statement'!{letter}10/'Income Statement'!{letter}2,\"\")")
        ratios.cell(row=4, column=col, value=f"='Cash Flow'!{letter}2+'Cash Flow'!{letter}3")
        ratios.cell(row=5, column=col, value=f"=IFERROR({letter}4/'Income Statement'!{letter}2,\"\")")

        # Balance sheet ratios
        ratios.cell(row=6, column=col, value=f"=IFERROR('Balance Sheet'!{letter}3/'Balance Sheet'!{letter}5,\"\")")
        ratios.cell(row=7, column=col, value=f"=IFERROR(('Balance Sheet'!{letter}6+'Balance Sheet'!{letter}7)/'Balance Sheet'!{letter}9,\"\")")
        ratios.cell(row=8, column=col, value=f"=IFERROR('Income Statement'!{letter}10/'Balance Sheet'!{letter}9,\"\")")

        # ROIC approximation
        ratios.cell(row=9, column=col, value=f"=('Balance Sheet'!{letter}9+'Balance Sheet'!{letter}6+'Balance Sheet'!{letter}7)-'Balance Sheet'!{letter}2")
        ratios.cell(row=10, column=col, value=f"=IFERROR(('Income Statement'!{letter}5*(1-{letter}16))/{letter}9,\"\")")

        # WACC assumptions — manually editable
        ratios.cell(row=11, column=col, value=0.0425)  # risk-free rate
        ratios.cell(row=12, column=col, value=1.10)    # beta
        ratios.cell(row=13, column=col, value=0.055)   # market risk premium

        # Cost of equity
        ratios.cell(row=14, column=col, value=f"={letter}11+({letter}12*{letter}13)")

        # Cost of debt / tax
        ratios.cell(row=15, column=col, value=f"=IFERROR('Income Statement'!{letter}6/('Balance Sheet'!{letter}6+'Balance Sheet'!{letter}7),\"\")")
        ratios.cell(row=16, column=col, value=f"=IFERROR(ABS('Income Statement'!{letter}9/'Income Statement'!{letter}8),\"\")")
        ratios.cell(row=17, column=col, value=f"={letter}15*(1-{letter}16)")

        # Weights
        ratios.cell(row=18, column=col, value=f"=IFERROR('Balance Sheet'!{letter}9/('Balance Sheet'!{letter}9+'Balance Sheet'!{letter}6+'Balance Sheet'!{letter}7),\"\")")
        ratios.cell(row=19, column=col, value=f"=IFERROR(('Balance Sheet'!{letter}6+'Balance Sheet'!{letter}7)/('Balance Sheet'!{letter}9+'Balance Sheet'!{letter}6+'Balance Sheet'!{letter}7),\"\")")

        # WACC
        ratios.cell(row=20, column=col, value=f"=({letter}18*{letter}14)+({letter}19*{letter}17)")
        ratios.cell(row=21, column=col, value=f"={letter}10-{letter}20")

        # Owner earnings placeholder
        ratios.cell(row=22, column=col, value=f"='Cash Flow'!{letter}2+'Cash Flow'!{letter}3")
        ratios.cell(row=23, column=col, value=f"=IFERROR({letter}22/'Income Statement'!{letter}2,\"\")")

    percent_rows = [2, 3, 5, 6, 7, 8, 10, 11, 13, 14, 15, 16, 17, 18, 19, 20, 21, 23]

    for row in percent_rows:
        for col in range(2, len(years) + 2):
            ratios.cell(row=row, column=col).number_format = "0.0%"

    dollar_rows = [4, 9, 22]

    for row in dollar_rows:
        for col in range(2, len(years) + 2):
            ratios.cell(row=row, column=col).number_format = "$#,##0"

    ratios.column_dimensions["A"].width = 32

def export_to_excel(ticker, company_name, all_results):
    workbook = Workbook()
    default_sheet = workbook.active
    workbook.remove(default_sheet)

    all_years = set()

    for statement_data in all_results.values():
        for data in statement_data.values():
            all_years.update(data["annual_values"].keys())

    years = sorted(all_years, reverse=True)[:10]

    dashboard = workbook.create_sheet("Dashboard")
    dashboard["A1"] = "Ticker"
    dashboard["B1"] = ticker
    dashboard["A2"] = "Company"
    dashboard["B2"] = company_name

    for sheet_name, statement_data in all_results.items():
        write_statement_sheet(workbook, sheet_name, statement_data, years)

    add_ratios_sheet(workbook, years)

    filename = f"{ticker}_value_model.xlsx"
    workbook.save(filename)

    print()
    print("Created Excel file:", filename)

def print_matching_tags(facts, search_word):
    print()
    print(f"Tags containing '{search_word}':")

    us_gaap = facts["facts"]["us-gaap"]

    for tag in sorted(us_gaap.keys()):
        if search_word.lower() in tag.lower():
            print(tag)

def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("ticker")
    parser.add_argument("--email", required=True)
    args = parser.parse_args()

    ticker = args.ticker.upper()
    email = args.email

    cik, company_name = find_cik(ticker, email)

    print("Ticker:", ticker)
    print("Company:", company_name)
    print("CIK:", cik)

    facts_url = SEC_COMPANYFACTS_URL.format(cik=cik)
    facts = get_json(facts_url, email)

    all_results = {}

    for statement_name, line_items in STATEMENTS.items():
        all_results[statement_name] = {}

        print()
        print(statement_name)

        for line_item, possible_tags in line_items.items():
            annual_values, tag_used, unit_used = get_annual_values(facts, possible_tags)

            all_results[statement_name][line_item] = {
                "annual_values": annual_values,
                "tag_used": tag_used,
                "unit_used": unit_used,
            }

            print(line_item, "|", tag_used)

    export_to_excel(ticker, company_name, all_results)

if __name__ == "__main__":
    main()