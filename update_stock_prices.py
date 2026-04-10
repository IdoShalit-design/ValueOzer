import argparse
import importlib
import subprocess
import sys
from pathlib import Path
from typing import Dict, Optional


def ensure_package(module_name: str, pip_name: Optional[str] = None):
    """Import a module, installing it into the current interpreter if missing."""
    try:
        return importlib.import_module(module_name)
    except ModuleNotFoundError:
        package = pip_name or module_name
        print(f"Installing missing package: {package}")
        subprocess.check_call([sys.executable, "-m", "pip", "install", package])
        return importlib.import_module(module_name)


yf = ensure_package("yfinance")
load_workbook = ensure_package("openpyxl").load_workbook


SKIP_HEADERS = {"ticker", "tickers", "symbol", "symbols"}


def get_latest_price(ticker: str) -> Optional[float]:
    """Fetch the latest available close price for a ticker."""
    ticker_obj = yf.Ticker(ticker)

    # Try fast quote first.
    try:
        last_price = ticker_obj.fast_info.get("lastPrice")
        if last_price is not None:
            return float(last_price)
    except Exception:
        pass

    # Fallback to historical close.
    try:
        history = ticker_obj.history(period="5d", interval="1d", auto_adjust=False)
        if not history.empty and "Close" in history.columns:
            return float(history["Close"].dropna().iloc[-1])
    except Exception:
        pass

    return None


def get_forward_revenue(ticker_obj) -> Optional[float]:
    """Get next-12-month revenue estimate when available."""
    try:
        revenue_estimate = ticker_obj.get_revenue_estimate()
        if revenue_estimate is not None and not revenue_estimate.empty:
            if "+1y" in revenue_estimate.index:
                value = revenue_estimate.loc["+1y", "avg"]
                if value is not None:
                    return float(value)
            if "0y" in revenue_estimate.index:
                value = revenue_estimate.loc["0y", "avg"]
                if value is not None:
                    return float(value)
    except Exception:
        pass

    return None


def get_ev_sales(ticker: str) -> Optional[float]:
    """Fetch Enterprise Value / Sales based on next-12-month revenue estimates."""
    ticker_obj = yf.Ticker(ticker)

    try:
        info = ticker_obj.info or {}
    except Exception:
        return None

    enterprise_value = info.get("enterpriseValue")

    if not enterprise_value:
        return None

    # Preferred source: analyst revenue estimate for next fiscal year (+1y).
    next_12m_revenue = get_forward_revenue(ticker_obj)

    # Fallback estimate: project forward revenue using growth on current total revenue.
    if next_12m_revenue is None:
        total_revenue = info.get("totalRevenue")
        revenue_growth = info.get("revenueGrowth")
        if total_revenue is not None and revenue_growth is not None:
            try:
                next_12m_revenue = float(total_revenue) * (1.0 + float(revenue_growth))
            except (TypeError, ValueError):
                next_12m_revenue = None

    if enterprise_value and next_12m_revenue:
        try:
            return float(enterprise_value) / float(next_12m_revenue)
        except (TypeError, ValueError, ZeroDivisionError):
            pass

    return None


def get_ntm_ebit_margin(ticker: str) -> Optional[float]:
    """Estimate next-12-month EBIT margin using forward revenue and latest EBIT."""
    ticker_obj = yf.Ticker(ticker)

    next_12m_revenue = get_forward_revenue(ticker_obj)
    if not next_12m_revenue:
        return None

    try:
        income_stmt = ticker_obj.income_stmt
    except Exception:
        return None

    if income_stmt is None or income_stmt.empty:
        return None

    ebit_row = None
    for label in ("EBIT", "Operating Income", "Total Operating Income As Reported"):
        if label in income_stmt.index:
            ebit_row = income_stmt.loc[label]
            break

    if ebit_row is None:
        return None

    try:
        latest_ebit = ebit_row.dropna().iloc[0]
        latest_revenue = income_stmt.loc["Total Revenue"].dropna().iloc[0]
        if latest_revenue == 0:
            return None

        current_margin = float(latest_ebit) / float(latest_revenue)
        # Keep margin constant and apply it to forward revenue.
        ntm_ebit = current_margin * float(next_12m_revenue)
        return ntm_ebit / float(next_12m_revenue)
    except Exception:
        return None


def get_latest_row_value(df, labels) -> Optional[float]:
    """Return the latest non-null numeric value from the first matching row label."""
    if df is None or df.empty:
        return None

    for label in labels:
        if label in df.index:
            try:
                value = df.loc[label].dropna().iloc[0]
                return float(value)
            except Exception:
                continue
    return None


def get_revenue_cagr(ticker: str, years: int = 3) -> Optional[float]:
    """Calculate historical revenue CAGR over the requested number of years."""
    ticker_obj = yf.Ticker(ticker)

    try:
        income_stmt = ticker_obj.income_stmt
    except Exception:
        return None

    if income_stmt is None or income_stmt.empty:
        return None

    revenue_row_label = None
    for label in ("Total Revenue", "Operating Revenue"):
        if label in income_stmt.index:
            revenue_row_label = label
            break

    if revenue_row_label is None:
        return None

    try:
        revenues = income_stmt.loc[revenue_row_label].dropna().astype(float)
        if len(revenues) < 2:
            return None

        end_revenue = float(revenues.iloc[0])
        if end_revenue <= 0:
            return None

        # Try requested window first, then shorter windows if history is limited.
        max_window = min(years, len(revenues) - 1)
        candidate_windows = [max_window]
        if max_window >= 2:
            candidate_windows.append(2)
        candidate_windows.append(1)

        seen = set()
        for window in candidate_windows:
            if window <= 0 or window in seen:
                continue
            seen.add(window)

            start_revenue = float(revenues.iloc[window])
            if start_revenue <= 0:
                continue

            return (end_revenue / start_revenue) ** (1 / window) - 1
    except Exception:
        return None

    return None


def get_beta(ticker: str) -> Optional[float]:
    """Fetch stock beta from Yahoo data."""
    ticker_obj = yf.Ticker(ticker)
    try:
        info = ticker_obj.info or {}
        value = info.get("beta")
        return float(value) if value is not None else None
    except Exception:
        return None


def get_roic(ticker: str) -> Optional[float]:
    """Fetch ROIC from Yahoo keys, or estimate it from statements when missing."""
    ticker_obj = yf.Ticker(ticker)
    try:
        info = ticker_obj.info or {}
    except Exception:
        return None

    for key in (
        "returnOnInvestedCapital",
        "roic",
        "returnOnCapital",
        "returnOnCapitalEmployed",
    ):
        value = info.get(key)
        if value is not None:
            try:
                return float(value)
            except (TypeError, ValueError):
                pass

    # Fallback estimate: ROIC = NOPAT / Invested Capital.
    try:
        income_stmt = ticker_obj.income_stmt
        balance_sheet = ticker_obj.balance_sheet
    except Exception:
        return None

    ebit = get_latest_row_value(
        income_stmt,
        ("EBIT", "Operating Income", "Total Operating Income As Reported"),
    )
    if ebit is None:
        return None

    tax_rate = get_latest_row_value(income_stmt, ("Tax Rate For Calcs",))
    if tax_rate is None:
        tax_rate = info.get("effectiveTaxRate")
    try:
        tax_rate = float(tax_rate) if tax_rate is not None else 0.21
    except (TypeError, ValueError):
        tax_rate = 0.21
    if tax_rate < 0 or tax_rate > 1:
        tax_rate = 0.21

    nopat = ebit * (1.0 - tax_rate)

    invested_capital = get_latest_row_value(balance_sheet, ("Invested Capital",))
    if invested_capital is None:
        total_debt = get_latest_row_value(balance_sheet, ("Total Debt", "Net Debt"))
        total_equity = get_latest_row_value(
            balance_sheet,
            ("Total Equity Gross Minority Interest", "Stockholders Equity"),
        )
        cash = get_latest_row_value(
            balance_sheet,
            (
                "Cash And Cash Equivalents",
                "Cash Cash Equivalents And Short Term Investments",
                "Cash And Short Term Investments",
            ),
        )
        if total_debt is not None and total_equity is not None:
            invested_capital = total_debt + total_equity - (cash or 0.0)

    if invested_capital is None or invested_capital <= 0:
        return None

    return nopat / invested_capital

    return None


def update_prices_in_excel(excel_path: Path, sheet_name: Optional[str] = None) -> Dict[str, int]:
    wb = load_workbook(excel_path)
    ws = wb[sheet_name] if sheet_name else wb.active

    updated = 0
    failed = 0
    ev_sales_updated = 0
    ev_sales_failed = 0
    ebit_margin_updated = 0
    ebit_margin_failed = 0
    revenue_cagr_updated = 0
    revenue_cagr_failed = 0
    beta_updated = 0
    beta_failed = 0
    roic_updated = 0
    roic_failed = 0

    for row in range(2, ws.max_row + 1):
        raw_value = ws.cell(row=row, column=1).value
        if raw_value is None:
            continue

        ticker = str(raw_value).strip().upper()
        if not ticker:
            continue

        # Skip likely header text in column A.
        if ticker.lower() in SKIP_HEADERS:
            continue

        price = get_latest_price(ticker)
        if price is None:
            ws.cell(row=row, column=2, value="N/A")
            failed += 1
        else:
            ws.cell(row=row, column=2, value=round(price, 4))
            updated += 1

        ev_sales = get_ev_sales(ticker)
        if ev_sales is None:
            ws.cell(row=row, column=3, value="N/A")
            ev_sales_failed += 1
        else:
            ws.cell(row=row, column=3, value=round(ev_sales, 4))
            ev_sales_updated += 1

        ebit_margin = get_ntm_ebit_margin(ticker)
        if ebit_margin is None:
            ws.cell(row=row, column=4, value="N/A")
            ebit_margin_failed += 1
        else:
            ws.cell(row=row, column=4, value=round(ebit_margin, 4))
            ebit_margin_updated += 1

        revenue_cagr = get_revenue_cagr(ticker)
        if revenue_cagr is None:
            ws.cell(row=row, column=5, value="N/A")
            revenue_cagr_failed += 1
        else:
            ws.cell(row=row, column=5, value=round(revenue_cagr, 4))
            revenue_cagr_updated += 1

        beta = get_beta(ticker)
        if beta is None:
            ws.cell(row=row, column=6, value="N/A")
            beta_failed += 1
        else:
            ws.cell(row=row, column=6, value=round(beta, 4))
            beta_updated += 1

        roic = get_roic(ticker)
        if roic is None:
            ws.cell(row=row, column=7, value="N/A")
            roic_failed += 1
        else:
            ws.cell(row=row, column=7, value=round(roic, 4))
            roic_updated += 1

    wb.save(excel_path)
    return {
        "updated": updated,
        "failed": failed,
        "ev_sales_updated": ev_sales_updated,
        "ev_sales_failed": ev_sales_failed,
        "ebit_margin_updated": ebit_margin_updated,
        "ebit_margin_failed": ebit_margin_failed,
        "revenue_cagr_updated": revenue_cagr_updated,
        "revenue_cagr_failed": revenue_cagr_failed,
        "beta_updated": beta_updated,
        "beta_failed": beta_failed,
        "roic_updated": roic_updated,
        "roic_failed": roic_failed,
    }


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Read tickers from column A and write price (B), NTM EV/Sales (C), NTM EBIT margin (D), Revenue CAGR (E), Beta (F), and ROIC (G)."
    )
    parser.add_argument(
        "--file",
        type=Path,
        default=Path("Stocks.xlsx"),
        help="Path to the Excel file (default: Stocks.xlsx)",
    )
    parser.add_argument(
        "--sheet",
        type=str,
        default=None,
        help="Optional sheet name. If omitted, the active sheet is used.",
    )
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    if not args.file.exists():
        raise FileNotFoundError(f"Excel file not found: {args.file}")

    try:
        result = update_prices_in_excel(args.file, args.sheet)
    except PermissionError as exc:
        raise PermissionError(
            f"Cannot write to {args.file}. Close the Excel file if it is open, then run again."
        ) from exc

    print(
        f"Done. Updated {result['updated']} ticker(s). "
        f"Failed to fetch {result['failed']} price(s). "
        f"Updated {result['ev_sales_updated']} EV/Sales value(s). "
        f"Failed to fetch {result['ev_sales_failed']} EV/Sales value(s). "
        f"Updated {result['ebit_margin_updated']} NTM EBIT margin value(s). "
        f"Failed to fetch {result['ebit_margin_failed']} NTM EBIT margin value(s). "
        f"Updated {result['revenue_cagr_updated']} Revenue CAGR value(s). "
        f"Failed to fetch {result['revenue_cagr_failed']} Revenue CAGR value(s). "
        f"Updated {result['beta_updated']} Beta value(s). "
        f"Failed to fetch {result['beta_failed']} Beta value(s). "
        f"Updated {result['roic_updated']} ROIC value(s). "
        f"Failed to fetch {result['roic_failed']} ROIC value(s)."
    )


if __name__ == "__main__":
    main()
    