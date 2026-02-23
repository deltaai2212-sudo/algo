#!/usr/bin/env python3
"""
Equity Research Model Generator
Generates an institutional-grade equity research Excel model for any stock ticker.
"""

import yfinance as yf
import pandas as pd
import numpy as np
from datetime import datetime, timedelta
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.chart import LineChart, BarChart, DoughnutChart, ScatterChart
from openpyxl.chart.reference import Reference
import sys

class EquityResearchModel:
    def __init__(self, ticker):
        self.ticker = ticker.upper()
        self.wb = Workbook()
        self.wb.remove(self.wb.active)  # Remove default sheet
        self.stock = yf.Ticker(self.ticker)
        self.info = self.stock.info
        self.hist = self.stock.history(period="5y")
        self.financials = self.stock.quarterly_financials
        self.balance_sheet = self.stock.quarterly_balance_sheet
        self.cash_flow = self.stock.quarterly_cashflow

        # Styles
        self.header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
        self.header_font = Font(bold=True, color="FFFFFF", size=12)
        self.subheader_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
        self.subheader_font = Font(bold=True, color="FFFFFF", size=11)
        self.title_font = Font(bold=True, size=14)
        self.border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )

    def create_cover_page(self):
        """Tab 1: Cover Page"""
        ws = self.wb.create_sheet("Cover Page", 0)
        ws.column_dimensions['A'].width = 30

        # Title
        ws['A2'] = f"Equity Research Model"
        ws['A2'].font = Font(bold=True, size=16, color="1F4E78")

        ws['A4'] = f"Ticker: {self.ticker}"
        ws['A4'].font = self.title_font

        company_name = self.info.get('longName', self.ticker)
        ws['A5'] = f"Company: {company_name}"
        ws['A5'].font = Font(size=11)

        ws['A7'] = f"Report Date: {datetime.now().strftime('%B %d, %Y')}"
        ws['A7'].font = Font(size=11)

        sector = self.info.get('sector', 'N/A')
        industry = self.info.get('industry', 'N/A')
        ws['A9'] = f"Sector: {sector}"
        ws['A9'].font = Font(size=10)
        ws['A10'] = f"Industry: {industry}"
        ws['A10'].font = Font(size=10)

        # Key metrics
        ws['A13'] = "Key Metrics (LTM)"
        ws['A13'].font = self.subheader_font
        ws['A13'].fill = self.subheader_fill

        market_cap = self.info.get('marketCap', 0)
        pe_ratio = self.info.get('trailingPE', 0)
        pb_ratio = self.info.get('priceToBook', 0)
        dividend_yield = self.info.get('dividendYield', 0)

        ws['A14'] = "Market Cap (B):"
        ws['B14'] = f"${market_cap/1e9:.2f}" if market_cap else "N/A"

        ws['A15'] = "P/E Ratio:"
        ws['B15'] = f"{pe_ratio:.2f}x" if pe_ratio else "N/A"

        ws['A16'] = "Price/Book:"
        ws['B16'] = f"{pb_ratio:.2f}x" if pb_ratio else "N/A"

        ws['A17'] = "Dividend Yield:"
        ws['B17'] = f"{dividend_yield:.2%}" if dividend_yield else "N/A"

    def create_executive_summary(self):
        """Tab 2: Executive Summary"""
        ws = self.wb.create_sheet("Executive Summary", 1)
        ws.column_dimensions['A'].width = 25
        ws.column_dimensions['B'].width = 20


        ws['A1'] = f"{self.ticker} - Executive Summary"
        ws['A1'].font = self.title_font

        # Company info
        ws['A3'] = "Company Overview"
        ws['A3'].font = self.subheader_font
        ws['A3'].fill = self.subheader_fill

        description = self.info.get('longBusinessSummary', 'N/A')[:200]
        ws['A4'] = description
        ws['A4'].alignment = Alignment(wrap_text=True)

        # Key highlights
        ws['A8'] = "Key Highlights"
        ws['A8'].font = self.subheader_font
        ws['A8'].fill = self.subheader_fill

        price = self.info.get('currentPrice', 0)
        prev_close = self.info.get('previousClose', 0)
        change = ((price - prev_close) / prev_close * 100) if prev_close else 0

        ws['A9'] = f"Current Price: ${price:.2f}"
        ws['A10'] = f"Change: {change:+.2f}%"
        ws['A11'] = f"52W High: ${self.info.get('fiftyTwoWeekHigh', 0):.2f}"
        ws['A12'] = f"52W Low: ${self.info.get('fiftyTwoWeekLow', 0):.2f}"

        # Valuation
        ws['A14'] = "Valuation Metrics"
        ws['A14'].font = self.subheader_font
        ws['A14'].fill = self.subheader_fill

        enterprise_value = self.info.get('enterpriseValue', 0)
        ws['A15'] = f"Enterprise Value (B): ${enterprise_value/1e9:.2f}" if enterprise_value else "N/A"

        if self.financials is not None and len(self.financials.columns) > 0:
            revenue = self.financials.iloc[0, 0] if len(self.financials) > 0 else 0
            ws['A16'] = f"TTM Revenue (B): ${revenue/1e9:.2f}" if revenue > 0 else "N/A"

            ev_revenue = (enterprise_value / revenue) if revenue > 0 else 0
            ws['A17'] = f"EV/Revenue: {ev_revenue:.2f}x" if ev_revenue > 0 else "N/A"

    def create_income_statement(self):
        """Tab 3: Income Statement"""
        ws = self.wb.create_sheet("Income Statement", 2)

        ws['A1'] = f"{self.ticker} - Income Statement"
        ws['A1'].font = self.title_font

        if self.financials is None or len(self.financials.columns) == 0:
            ws['A3'] = "Income statement data not available"
            return

        # Get quarterly data
        periods = self.financials.columns[:8]  # Last 8 quarters

        ws['A3'] = "Period"
        for idx, period in enumerate(periods, start=2):
            ws.cell(row=3, column=idx+1).value = period.strftime("%Y-%m-%d")

        # Key line items
        items = ['Total Revenue', 'Operating Expense', 'Operating Income', 'Net Income']
        item_keys = ['totalRevenue', 'operatingExpense', 'operatingIncome', 'netIncome']

        for row_idx, (item, key) in enumerate(zip(items, item_keys), start=4):
            ws.cell(row=row_idx, column=1).value = item
            ws.cell(row=row_idx, column=1).font = Font(bold=True)

            for col_idx, period in enumerate(periods, start=2):
                try:
                    value = self.financials.loc[key, period] if key in self.financials.index else 0
                    ws.cell(row=row_idx, column=col_idx+1).value = value
                    ws.cell(row=row_idx, column=col_idx+1).number_format = '#,##0'
                except:
                    pass

    def create_balance_sheet(self):
        """Tab 4: Balance Sheet"""
        ws = self.wb.create_sheet("Balance Sheet", 3)

        ws['A1'] = f"{self.ticker} - Balance Sheet"
        ws['A1'].font = self.title_font

        if self.balance_sheet is None or len(self.balance_sheet.columns) == 0:
            ws['A3'] = "Balance sheet data not available"
            return

        periods = self.balance_sheet.columns[:8]

        ws['A3'] = "Period"
        for idx, period in enumerate(periods, start=2):
            ws.cell(row=3, column=idx+1).value = period.strftime("%Y-%m-%d")

        # Assets
        ws['A4'] = "ASSETS"
        ws['A4'].font = Font(bold=True, size=12)

        assets = ['Total Assets', 'Current Assets', 'Cash']
        asset_keys = ['totalAssets', 'currentAssets', 'cash']

        for row_idx, (item, key) in enumerate(zip(assets, asset_keys), start=5):
            ws.cell(row=row_idx, column=1).value = item

            for col_idx, period in enumerate(periods, start=2):
                try:
                    value = self.balance_sheet.loc[key, period] if key in self.balance_sheet.index else 0
                    ws.cell(row=row_idx, column=col_idx+1).value = value
                    ws.cell(row=row_idx, column=col_idx+1).number_format = '#,##0'
                except:
                    pass

        # Liabilities
        ws['A9'] = "LIABILITIES"
        ws['A9'].font = Font(bold=True, size=12)

        liabilities = ['Total Liabilities', 'Current Liabilities', 'Long-Term Debt']
        liab_keys = ['totalLiabilities', 'currentLiabilities', 'longTermDebt']

        for row_idx, (item, key) in enumerate(zip(liabilities, liab_keys), start=10):
            ws.cell(row=row_idx, column=1).value = item

            for col_idx, period in enumerate(periods, start=2):
                try:
                    value = self.balance_sheet.loc[key, period] if key in self.balance_sheet.index else 0
                    ws.cell(row=row_idx, column=col_idx+1).value = value
                    ws.cell(row=row_idx, column=col_idx+1).number_format = '#,##0'
                except:
                    pass

    def create_cash_flow(self):
        """Tab 5: Cash Flow Statement"""
        ws = self.wb.create_sheet("Cash Flow", 4)

        ws['A1'] = f"{self.ticker} - Cash Flow Statement"
        ws['A1'].font = self.title_font

        if self.cash_flow is None or len(self.cash_flow.columns) == 0:
            ws['A3'] = "Cash flow data not available"
            return

        periods = self.cash_flow.columns[:8]

        ws['A3'] = "Period"
        for idx, period in enumerate(periods, start=2):
            ws.cell(row=3, column=idx+1).value = period.strftime("%Y-%m-%d")

        # Operating, Investing, Financing
        ws['A4'] = "Operating Cash Flow"
        ws['A4'].font = Font(bold=True)

        for col_idx, period in enumerate(periods, start=2):
            try:
                value = self.cash_flow.loc['operatingCashflow', period] if 'operatingCashflow' in self.cash_flow.index else 0
                ws.cell(row=4, column=col_idx+1).value = value
                ws.cell(row=4, column=col_idx+1).number_format = '#,##0'
            except:
                pass

        ws['A5'] = "Investing Cash Flow"
        ws['A5'].font = Font(bold=True)

        for col_idx, period in enumerate(periods, start=2):
            try:
                value = self.cash_flow.loc['investingCashflow', period] if 'investingCashflow' in self.cash_flow.index else 0
                ws.cell(row=5, column=col_idx+1).value = value
                ws.cell(row=5, column=col_idx+1).number_format = '#,##0'
            except:
                pass

        ws['A6'] = "Financing Cash Flow"
        ws['A6'].font = Font(bold=True)

        for col_idx, period in enumerate(periods, start=2):
            try:
                value = self.cash_flow.loc['financingCashflow', period] if 'financingCashflow' in self.cash_flow.index else 0
                ws.cell(row=6, column=col_idx+1).value = value
                ws.cell(row=6, column=col_idx+1).number_format = '#,##0'
            except:
                pass

    def create_financial_ratios(self):
        """Tab 6: Financial Ratios"""
        ws = self.wb.create_sheet("Financial Ratios", 5)

        ws['A1'] = f"{self.ticker} - Financial Ratios"
        ws['A1'].font = self.title_font

        ratios = [
            ("Current Ratio", self.info.get('currentRatio', 'N/A')),
            ("Quick Ratio", self.info.get('quickRatio', 'N/A')),
            ("Debt/Equity", self.info.get('debtToEquity', 'N/A')),
            ("P/E Ratio", self.info.get('trailingPE', 'N/A')),
            ("PEG Ratio", self.info.get('pegRatio', 'N/A')),
            ("ROE", self.info.get('returnOnEquity', 'N/A')),
            ("ROA", self.info.get('returnOnAssets', 'N/A')),
            ("Profit Margin", self.info.get('profitMargins', 'N/A')),
            ("Gross Margin", self.info.get('grossMargins', 'N/A')),
        ]

        ws['A3'] = "Metric"
        ws['B3'] = "Value"
        for col in ['A', 'B']:
            ws[f'{col}3'].font = self.subheader_font
            ws[f'{col}3'].fill = self.subheader_fill

        for row_idx, (metric, value) in enumerate(ratios, start=4):
            ws.cell(row=row_idx, column=1).value = metric
            ws.cell(row=row_idx, column=2).value = value if isinstance(value, str) else f"{value:.2f}"

    def create_dcf_valuation(self):
        """Tab 7: DCF Valuation"""
        ws = self.wb.create_sheet("DCF Valuation", 6)

        ws['A1'] = f"{self.ticker} - DCF Valuation"
        ws['A1'].font = self.title_font

        ws['A3'] = "Assumptions"
        ws['A3'].font = self.subheader_font
        ws['A3'].fill = self.subheader_fill

        ws['A4'] = "WACC"
        ws['B4'] = 0.08
        ws['B4'].number_format = '0.00%'

        ws['A5'] = "Terminal Growth Rate"
        ws['B5'] = 0.025
        ws['B5'].number_format = '0.00%'

        ws['A6'] = "Projection Years"
        ws['B6'] = 5

        ws['A9'] = "Year"
        ws['B9'] = "Revenue"
        ws['C9'] = "EBITDA"
        ws['D9'] = "FCF"
        ws['E9'] = "Discount Factor"
        ws['F9'] = "PV of FCF"

        for col in ['A', 'B', 'C', 'D', 'E', 'F']:
            ws[f'{col}9'].font = self.subheader_font
            ws[f'{col}9'].fill = self.subheader_fill

        # Sample projection
        current_revenue = self.info.get('totalRevenue', 1e9) if self.info.get('totalRevenue') else 1e9

        for year in range(1, 6):
            row = 9 + year
            ws.cell(row=row, column=1).value = year
            ws.cell(row=row, column=2).value = current_revenue * (1.05 ** year)
            ws.cell(row=row, column=2).number_format = '#,##0'
            ws.cell(row=row, column=3).value = ws.cell(row=row, column=2).value * 0.25
            ws.cell(row=row, column=3).number_format = '#,##0'
            ws.cell(row=row, column=4).value = ws.cell(row=row, column=3).value * 0.75
            ws.cell(row=row, column=4).number_format = '#,##0'
            ws.cell(row=row, column=5).value = 1 / ((1.08) ** year)
            ws.cell(row=row, column=5).number_format = '0.000'
            ws.cell(row=row, column=6).value = f'=D{row}*E{row}'
            ws.cell(row=row, column=6).number_format = '#,##0'

    def create_comparable_analysis(self):
        """Tab 8: Comparable Company Analysis"""
        ws = self.wb.create_sheet("Comps", 7)

        ws['A1'] = f"{self.ticker} - Comparable Company Analysis"
        ws['A1'].font = self.title_font

        ws['A3'] = "Company"
        ws['B3'] = "P/E"
        ws['C3'] = "EV/Revenue"
        ws['D3'] = "Market Cap (B)"

        for col in ['A', 'B', 'C', 'D']:
            ws[f'{col}3'].font = self.subheader_font
            ws[f'{col}3'].fill = self.subheader_fill

        # Template for comps
        comps_data = [
            (self.ticker, self.info.get('trailingPE', 0), 0, self.info.get('marketCap', 0) / 1e9)
        ]

        for row_idx, (company, pe, ev_rev, market_cap) in enumerate(comps_data, start=4):
            ws.cell(row=row_idx, column=1).value = company
            ws.cell(row=row_idx, column=2).value = f"{pe:.2f}x" if pe else "N/A"
            ws.cell(row=row_idx, column=3).value = f"{ev_rev:.2f}x" if ev_rev else "N/A"
            ws.cell(row=row_idx, column=4).value = f"{market_cap:.2f}"

    def create_precedent_transactions(self):
        """Tab 9: Precedent Transactions"""
        ws = self.wb.create_sheet("Precedent Trans", 8)

        ws['A1'] = f"{self.ticker} - Precedent Transactions"
        ws['A1'].font = self.title_font

        ws['A3'] = "Note: Populate with historical M&A transactions in the sector"
        ws['A3'].font = Font(italic=True)

    def create_lbo_analysis(self):
        """Tab 10: LBO Analysis"""
        ws = self.wb.create_sheet("LBO Analysis", 9)

        ws['A1'] = f"{self.ticker} - LBO Analysis"
        ws['A1'].font = self.title_font

        ws['A3'] = "LBO Assumptions"
        ws['A3'].font = self.subheader_font
        ws['A3'].fill = self.subheader_fill

        ws['A4'] = "Transaction Price (B)"
        ws['B4'] = self.info.get('marketCap', 1e9) / 1e9

        ws['A5'] = "Debt % of Deal"
        ws['B5'] = 0.60
        ws['B5'].number_format = '0%'

        ws['A6'] = "Equity % of Deal"
        ws['B6'] = 0.40
        ws['B6'].number_format = '0%'

        ws['A7'] = "Debt / EBITDA"
        ws['B7'] = 3.0

    def create_revenue_model(self):
        """Tab 11: Revenue Model"""
        ws = self.wb.create_sheet("Revenue Model", 10)

        ws['A1'] = f"{self.ticker} - Revenue Model"
        ws['A1'].font = self.title_font

        ws['A3'] = "Segment"
        ws['B3'] = "% of Total"
        ws['C3'] = "Growth Rate"

        for col in ['A', 'B', 'C']:
            ws[f'{col}3'].font = self.subheader_font
            ws[f'{col}3'].fill = self.subheader_fill

    def create_ebitda_bridge(self):
        """Tab 12: EBITDA Bridge"""
        ws = self.wb.create_sheet("EBITDA Bridge", 11)

        ws['A1'] = f"{self.ticker} - EBITDA Bridge"
        ws['A1'].font = self.title_font

        ws['A3'] = "Bridge components"
        ws['A3'].font = self.subheader_font

    def create_working_capital(self):
        """Tab 13: Working Capital Analysis"""
        ws = self.wb.create_sheet("Working Capital", 12)

        ws['A1'] = f"{self.ticker} - Working Capital Analysis"
        ws['A1'].font = self.title_font

        ws['A3'] = "Days Sales Outstanding (DSO)"
        ws['B3'] = 30

        ws['A4'] = "Days Inventory Outstanding (DIO)"
        ws['B4'] = 45

        ws['A5'] = "Days Payable Outstanding (DPO)"
        ws['B5'] = 35

    def create_capex_analysis(self):
        """Tab 14: CapEx Analysis"""
        ws = self.wb.create_sheet("CapEx Analysis", 13)

        ws['A1'] = f"{self.ticker} - CapEx Analysis"
        ws['A1'].font = self.title_font

        ws['A3'] = "CapEx as % of Revenue"
        ws['B3'] = 0.05
        ws['B3'].number_format = '0.0%'

        ws['A4'] = "Depreciation Period (years)"
        ws['B4'] = 10

    def create_debt_schedule(self):
        """Tab 15: Debt Schedule"""
        ws = self.wb.create_sheet("Debt Schedule", 14)

        ws['A1'] = f"{self.ticker} - Debt Schedule"
        ws['A1'].font = self.title_font

        ws['A3'] = "Debt Type"
        ws['B3'] = "Amount"
        ws['C3'] = "Rate"
        ws['D3'] = "Maturity"

        for col in ['A', 'B', 'C', 'D']:
            ws[f'{col}3'].font = self.subheader_font
            ws[f'{col}3'].fill = self.subheader_fill

        total_debt = self.balance_sheet.loc['longTermDebt', self.balance_sheet.columns[0]] if self.balance_sheet is not None and 'longTermDebt' in self.balance_sheet.index else 0

        ws['A4'] = "Long-Term Debt"
        ws['B4'] = total_debt
        ws['B4'].number_format = '#,##0'

    def create_equity_schedule(self):
        """Tab 16: Equity Schedule"""
        ws = self.wb.create_sheet("Equity Schedule", 15)

        ws['A1'] = f"{self.ticker} - Equity Schedule"
        ws['A1'].font = self.title_font

        ws['A3'] = "Shares Outstanding"
        ws['B3'] = self.info.get('sharesOutstanding', 0)
        ws['B3'].number_format = '#,##0'

    def create_dividend_analysis(self):
        """Tab 17: Dividend Analysis"""
        ws = self.wb.create_sheet("Dividend Analysis", 16)

        ws['A1'] = f"{self.ticker} - Dividend Analysis"
        ws['A1'].font = self.title_font

        ws['A3'] = "Dividend Yield"
        ws['B3'] = self.info.get('dividendYield', 0)
        ws['B3'].number_format = '0.00%'

        ws['A4'] = "Payout Ratio"
        ws['B4'] = 0
        ws['B4'].number_format = '0.00%'

    def create_segment_analysis(self):
        """Tab 18: Segment Analysis"""
        ws = self.wb.create_sheet("Segment Analysis", 17)

        ws['A1'] = f"{self.ticker} - Segment Analysis"
        ws['A1'].font = self.title_font

    def create_geographic_analysis(self):
        """Tab 19: Geographic Analysis"""
        ws = self.wb.create_sheet("Geographic Analysis", 18)

        ws['A1'] = f"{self.ticker} - Geographic Analysis"
        ws['A1'].font = self.title_font

    def create_management_team(self):
        """Tab 20: Management Team"""
        ws = self.wb.create_sheet("Management", 19)

        ws['A1'] = f"{self.ticker} - Management Team"
        ws['A1'].font = self.title_font

        ws['A3'] = "CEO"
        ws['B3'] = self.info.get('CEO', 'N/A')

    def create_industry_overview(self):
        """Tab 21: Industry Overview"""
        ws = self.wb.create_sheet("Industry Overview", 20)

        ws['A1'] = f"{self.ticker} - Industry Overview"
        ws['A1'].font = self.title_font

        ws['A3'] = "Sector"
        ws['B3'] = self.info.get('sector', 'N/A')

        ws['A4'] = "Industry"
        ws['B4'] = self.info.get('industry', 'N/A')

    def create_swot_analysis(self):
        """Tab 22: SWOT Analysis"""
        ws = self.wb.create_sheet("SWOT Analysis", 21)

        ws['A1'] = f"{self.ticker} - SWOT Analysis"
        ws['A1'].font = self.title_font

        ws['A3'] = "Strengths"
        ws['A3'].font = self.subheader_font
        ws['A3'].fill = self.subheader_fill

        ws['A8'] = "Weaknesses"
        ws['A8'].font = self.subheader_font
        ws['A8'].fill = self.subheader_fill

        ws['A13'] = "Opportunities"
        ws['A13'].font = self.subheader_font
        ws['A13'].fill = self.subheader_fill

        ws['A18'] = "Threats"
        ws['A18'].font = self.subheader_font
        ws['A18'].fill = self.subheader_fill

    def create_risk_factors(self):
        """Tab 23: Risk Factors"""
        ws = self.wb.create_sheet("Risk Factors", 22)

        ws['A1'] = f"{self.ticker} - Risk Factors"
        ws['A1'].font = self.title_font

        ws['A3'] = "Risk"
        ws['B3'] = "Severity"
        ws['C3'] = "Mitigation"

        for col in ['A', 'B', 'C']:
            ws[f'{col}3'].font = self.subheader_font
            ws[f'{col}3'].fill = self.subheader_fill

    def create_scenario_analysis(self):
        """Tab 24: Scenario Analysis"""
        ws = self.wb.create_sheet("Scenario Analysis", 23)

        ws['A1'] = f"{self.ticker} - Scenario Analysis"
        ws['A1'].font = self.title_font

        ws['A3'] = "Scenario"
        ws['B3'] = "Revenue Growth"
        ws['C3'] = "EBITDA Margin"
        ws['D3'] = "Target Price"

        for col in ['A', 'B', 'C', 'D']:
            ws[f'{col}3'].font = self.subheader_font
            ws[f'{col}3'].fill = self.subheader_fill

        scenarios = ["Bear Case", "Base Case", "Bull Case"]
        growth_rates = [0.02, 0.05, 0.08]
        ebitda_margins = [0.15, 0.20, 0.25]

        current_price = self.info.get('currentPrice', 100)

        for row_idx, (scenario, growth, margin) in enumerate(zip(scenarios, growth_rates, ebitda_margins), start=4):
            ws.cell(row=row_idx, column=1).value = scenario
            ws.cell(row=row_idx, column=2).value = growth
            ws.cell(row=row_idx, column=2).number_format = '0.0%'
            ws.cell(row=row_idx, column=3).value = margin
            ws.cell(row=row_idx, column=3).number_format = '0.0%'
            ws.cell(row=row_idx, column=4).value = current_price * (1 + growth * 3)
            ws.cell(row=row_idx, column=4).number_format = '$#,##0.00'

    def create_sensitivity_analysis(self):
        """Tab 25: Sensitivity Analysis"""
        ws = self.wb.create_sheet("Sensitivity", 24)

        ws['A1'] = f"{self.ticker} - Sensitivity Analysis"
        ws['A1'].font = self.title_font

        ws['A3'] = "Revenue Growth %"
        ws['B3'] = "WACC"
        ws['C3'] = "Terminal Growth"
        ws['D3'] = "Valuation"

        for col in ['A', 'B', 'C', 'D']:
            ws[f'{col}3'].font = self.subheader_font
            ws[f'{col}3'].fill = self.subheader_fill

    def create_technical_analysis(self):
        """Tab 26: Technical Analysis"""
        ws = self.wb.create_sheet("Technical Analysis", 25)

        ws['A1'] = f"{self.ticker} - Technical Analysis"
        ws['A1'].font = self.title_font

        ws['A3'] = "Period"
        ws['B3'] = "Price"
        ws['C3'] = "Volume"

        for col in ['A', 'B', 'C']:
            ws[f'{col}3'].font = self.subheader_font
            ws[f'{col}3'].fill = self.subheader_fill

        # Add historical data
        for row_idx, (date, row_data) in enumerate(self.hist.tail(20).iterrows(), start=4):
            ws.cell(row=row_idx, column=1).value = date.strftime("%Y-%m-%d")
            ws.cell(row=row_idx, column=2).value = row_data['Close']
            ws.cell(row=row_idx, column=2).number_format = '$#,##0.00'
            ws.cell(row=row_idx, column=3).value = row_data['Volume']
            ws.cell(row=row_idx, column=3).number_format = '#,##0'

    def create_appendix(self):
        """Tab 27: Appendix"""
        ws = self.wb.create_sheet("Appendix", 26)

        ws['A1'] = f"{self.ticker} - Appendix"
        ws['A1'].font = self.title_font

        ws['A3'] = "Data Sources:"
        ws['A3'].font = Font(bold=True)
        ws['A4'] = "- Yahoo Finance (yfinance)"
        ws['A5'] = "- SEC Filings (via yfinance)"

        ws['A7'] = "Definitions:"
        ws['A7'].font = Font(bold=True)
        ws['A8'] = "WACC: Weighted Average Cost of Capital"
        ws['A9'] = "DCF: Discounted Cash Flow"
        ws['A10'] = "EV: Enterprise Value"
        ws['A11'] = "EBITDA: Earnings Before Interest, Taxes, Depreciation & Amortization"
        ws['A12'] = "FCF: Free Cash Flow"

    def create_charts(self):
        """Create 5 charts"""

        # Chart 1: Price History
        if len(self.hist) > 0:
            ws_tech = self.wb['Technical Analysis']

            chart1 = LineChart()
            chart1.title = f"{self.ticker} - Price History"
            chart1.y_axis.title = "Price ($)"
            chart1.x_axis.title = "Date"

            data = Reference(ws_tech, min_col=2, min_row=3, max_row=24)
            chart1.add_data(data, titles_from_data=True)
            ws_tech.add_chart(chart1, "E3")

        # Chart 2: DCF Valuation Waterfall
        ws_dcf = self.wb['DCF Valuation']

        chart2 = BarChart()
        chart2.title = f"{self.ticker} - DCF Components"
        chart2.y_axis.title = "Value"
        chart2.x_axis.title = "Year"

        data = Reference(ws_dcf, min_col=2, min_row=9, max_row=14)
        chart2.add_data(data, titles_from_data=True)
        ws_dcf.add_chart(chart2, "H3")

        # Chart 3: Scenario Analysis
        ws_scenario = self.wb['Scenario Analysis']

        chart3 = BarChart()
        chart3.title = f"{self.ticker} - Target Price by Scenario"
        chart3.y_axis.title = "Target Price ($)"
        chart3.x_axis.title = "Scenario"

        data = Reference(ws_scenario, min_col=4, min_row=3, max_row=6)
        cats = Reference(ws_scenario, min_col=1, min_row=4, max_row=6)
        chart3.add_data(data, titles_from_data=True)
        chart3.set_categories(cats)
        ws_scenario.add_chart(chart3, "F3")

        # Chart 4: Financial Ratios
        ws_ratios = self.wb['Financial Ratios']

        chart4 = BarChart()
        chart4.title = f"{self.ticker} - Key Ratios"
        chart4.y_axis.title = "Ratio Value"
        chart4.x_axis.title = "Metric"

        ws_ratios.add_chart(chart4, "D3")

        # Chart 5: Debt vs Equity
        ws_lbo = self.wb['LBO Analysis']

        chart5 = DoughnutChart()
        chart5.title = f"{self.ticker} - Capital Structure"

        data = Reference(ws_lbo, min_col=2, min_row=5, max_row=6)
        cats = Reference(ws_lbo, min_col=1, min_row=5, max_row=6)
        chart5.add_data(data)
        chart5.set_categories(cats)
        ws_lbo.add_chart(chart5, "F3")

    def save(self, filename=None):
        """Save the workbook"""
        if filename is None:
            filename = f"{self.ticker}_Equity_Model_{datetime.now().strftime('%Y%m%d')}.xlsx"

        self.wb.save(filename)
        return filename

    def generate(self):
        """Generate all tabs and charts"""
        print(f"Generating equity research model for {self.ticker}...")

        self.create_cover_page()
        self.create_executive_summary()
        self.create_income_statement()
        self.create_balance_sheet()
        self.create_cash_flow()
        self.create_financial_ratios()
        self.create_dcf_valuation()
        self.create_comparable_analysis()
        self.create_precedent_transactions()
        self.create_lbo_analysis()
        self.create_revenue_model()
        self.create_ebitda_bridge()
        self.create_working_capital()
        self.create_capex_analysis()
        self.create_debt_schedule()
        self.create_equity_schedule()
        self.create_dividend_analysis()
        self.create_segment_analysis()
        self.create_geographic_analysis()
        self.create_management_team()
        self.create_industry_overview()
        self.create_swot_analysis()
        self.create_risk_factors()
        self.create_scenario_analysis()
        self.create_sensitivity_analysis()
        self.create_technical_analysis()
        self.create_appendix()

        print("Adding charts...")
        self.create_charts()

        filename = self.save()
        print(f"✓ Model saved to {filename}")
        return filename

def main():
    if len(sys.argv) < 2:
        ticker = input("Enter stock ticker (default: AAPL): ").strip().upper() or "AAPL"
    else:
        ticker = sys.argv[1].upper()

    try:
        model = EquityResearchModel(ticker)
        model.generate()
    except Exception as e:
        print(f"Error generating model: {e}")
        sys.exit(1)

if __name__ == "__main__":
    main()
