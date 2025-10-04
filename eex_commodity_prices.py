import requests
import csv
from datetime import datetime, timedelta
from typing import Callable, List, Optional, NamedTuple

class EEXColumn(NamedTuple):
    date: str
    price: Optional[float]

class Option(NamedTuple):
    name: str
    root: str
    format: Callable[[datetime], str]

class EEXPrice(NamedTuple):
    date: datetime
    price: Optional[float]
    symbol: str

def format_monthly(date: datetime) -> str:
    return date.strftime("%Y %b")

def format_quarterly(date: datetime) -> str:
    quarter = ((date.month - 1) // 3) + 1
    return f"Q{quarter} {date.strftime('%y')}"

def format_yearly(date: datetime) -> str:
    return date.strftime("CAL %y")

power_options = [
    Option("Monthly", "/E.F9BM", format_monthly),
    Option("Quarterly", "/E.F9BQ", format_quarterly),
    Option("Yearly", "/E.F9BY", format_yearly)
]

gas_options = [
    Option("Monthly", "/E.G8BM", format_monthly),
    Option("Quarterly", "/E.G8BQ", format_quarterly),
    Option("Yearly", "/E.G8BY", format_yearly)
]

eua_options = [
    Option("Monthly", "/E.FEUA", format_monthly)
]

def get_previous_weekday(date: datetime) -> datetime:
    while date.weekday() >= 5:  # Saturday=5, Sunday=6
        date -= timedelta(days=1)
    return date

def create_http_session() -> requests.Session:
    session = requests.Session()
    session.headers.update({
        "accept": "*/*",
        "accept-language": "en-US,en;q=0.5",
        "sec-ch-ua": "\"Chromium\";v=\"140\", \"Not=A?Brand\";v=\"24\", \"Brave\";v=\"140\"",
        "sec-ch-ua-mobile": "?0",
        "sec-ch-ua-platform": "\"Windows\"",
        "sec-fetch-dest": "empty",
        "sec-fetch-mode": "cors",
        "sec-fetch-site": "cross-site",
        "sec-gpc": "1",
        "referer": "https://www.eex.com/"
    })
    session.base_url = "https://webservice-eex.gvsi.com/query/json/getChain/gv.pricesymbol/gv.displaydate/gv.expirationdate/tradedatetimegmt/gv.eexdeliverystart/ontradeprice/close/onexchsingletradevolume/onexchtradevolumeeex/offexchtradevolumeeex/openinterest/"
    return session

def create_eex_request(session: requests.Session, option_root: str, expiration_date: datetime, on_date: Optional[datetime] = None) -> List[EEXPrice]:
    on_date_str = f"&onDate={on_date.strftime('%Y/%m/%d')}" if on_date else ""
    expiration_date_str = expiration_date.strftime('%Y/%m/%d')
    query = f"?optionroot=%22{option_root}%22&expirationdate={expiration_date_str}{on_date_str}"
    url = session.base_url + query
    resp = session.get(url)
    resp.raise_for_status()
    data = resp.json()
    items = data["results"]["items"]
    prices = []
    for item in items:
        date_str = item["gv.displaydate"]
        for fmt in ("%m/%d/%Y", "%m/%d/%Y", "%Y-%m-%d", "%Y/%m/%d"):
            try:
                date = datetime.strptime(date_str, fmt)
                break
            except ValueError:
                continue
        else:
            raise ValueError(f"Unknown date format: {date_str}")
        price = item.get("close")
        symbol = item["gv.pricesymbol"]
        prices.append(EEXPrice(date, price, symbol))
    return prices

def map_to_columns(prices: List[EEXPrice], option: Option) -> List[EEXColumn]:
    return [EEXColumn(option.format(p.date), p.price) for p in prices]

def write_csv(name: str, columns: List[EEXColumn], on_date: datetime):
    with open(f"{name}.csv", "w", newline='') as f:
        writer = csv.writer(f, quoting=csv.QUOTE_ALL)
        # Header row
        writer.writerow([""] + [col.date for col in columns])
        # Price row
        writer.writerow([on_date.strftime("%Y. %m. %d.")] + [col.price for col in columns])

def get_data(option: Option, session: requests.Session, expiration_date: datetime, on_date: Optional[datetime]) -> List[EEXPrice]:
    prices = create_eex_request(session, option.root, expiration_date, on_date)
    print(f"Prices for {option.name} ({option.root}):")
    for price in prices:
        print(f"{option.format(price.date)}: {price.price}")
    return prices

def collect_and_write_eex_options_prices(name: str, options: List[Option], session: requests.Session, expiration_date: datetime, on_date: datetime):
    print(f"Collecting EEX Options Prices ({name}) for {on_date:%Y-%m-%d}, expiring before {expiration_date:%Y-%m-%d}")
    all_columns = []
    for option in options:
        all_columns.extend(map_to_columns(get_data(option, session, expiration_date, on_date), option))
    write_csv(f"{name}-{on_date:%Y-%m-%d}", all_columns, on_date)

def main():
    on_date = datetime.today() - timedelta(days=1)
    on_date = get_previous_weekday(on_date)
    expiration_date = on_date - timedelta(days=1)
    session = create_http_session()
    collect_and_write_eex_options_prices("power", power_options, session, expiration_date, on_date)
    collect_and_write_eex_options_prices("gas", gas_options, session, expiration_date, on_date)
    collect_and_write_eex_options_prices("eua", eua_options, session, expiration_date, on_date)

if __name__ == "__main__":
    main()
