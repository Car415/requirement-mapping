import argparse
import json
import os
import sys

import requests
from bs4 import BeautifulSoup


def normalize_header(value: str) -> str:
    return " ".join(value.split()).replace(" ", "_")


def parse_requirement_rows(html: str) -> list[dict]:
    soup = BeautifulSoup(html, "html.parser")
    for table in soup.find_all("table"):
        first_row = table.find("tr")
        if first_row is None:
            continue

        header_cells = first_row.find_all(["th", "td"])
        raw_headers = [cell.get_text(" ", strip=True) for cell in header_cells]
        if "Business Logic Step" not in raw_headers:
            continue

        headers = [normalize_header(header) for header in raw_headers]
        rows = []
        for row in table.find_all("tr")[1:]:
            cells = row.find_all("td")
            values = [cell.get_text(" ", strip=True) for cell in cells]
            if values:
                rows.append(dict(zip(headers, values)))
        return rows

    raise ValueError('No table with "Business Logic Step" column header found.')


def read_confluence_page(page_id: str, base_url: str) -> list[dict]:
    username = os.environ.get("CONFLUENCE_USERNAME")
    password = os.environ.get("CONFLUENCE_PASSWORD")
    if not username or not password:
        raise ValueError("Environment variables CONFLUENCE_USERNAME and CONFLUENCE_PASSWORD must be set.")

    url = f"{base_url.rstrip('/')}/rest/api/content/{page_id}"
    response = requests.get(
        url,
        params={"expand": "body.storage"},
        auth=(username, password),
        headers={"Accept": "application/json"},
        timeout=30,
    )
    response.raise_for_status()
    payload = response.json()
    html = payload["body"]["storage"]["value"]
    return parse_requirement_rows(html)


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--page-id", required=True)
    parser.add_argument("--base-url", required=True)
    args = parser.parse_args()

    try:
        rows = read_confluence_page(args.page_id, args.base_url)
    except requests.HTTPError as error:
        status = error.response.status_code if error.response is not None else None
        print(json.dumps({"error": True, "statusCode": status, "message": str(error)}), file=sys.stderr)
        return 1
    except Exception as error:
        print(json.dumps({"error": True, "message": str(error)}), file=sys.stderr)
        return 1

    print(json.dumps(rows, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
