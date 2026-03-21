from pathlib import Path
from urllib.parse import urljoin

import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook


SOURCE_URL = "https://news.ycombinator.com/news"
OUTPUT_FILE = Path("hacker_news_links.xlsx")


def fetch_titles_and_links(url: str) -> list[tuple[str, str]]:
	response = requests.get(url, timeout=30)
	response.raise_for_status()

	soup = BeautifulSoup(response.text, "html.parser")
	rows: list[tuple[str, str]] = []

	for anchor in soup.select("span.titleline > a"):
		title = anchor.get_text(strip=True)
		href = anchor.get("href")
		if not title or not href:
			continue
		rows.append((title, urljoin(url, href)))

	return rows


def save_to_excel(rows: list[tuple[str, str]], output_path: Path) -> None:
	workbook = Workbook()
	sheet = workbook.active
	sheet.title = "Links"
	sheet.append(["Title", "Link"])

	for title, link in rows:
		sheet.append([title, link])

	sheet.column_dimensions["A"].width = 60
	sheet.column_dimensions["B"].width = 120
	workbook.save(output_path)


def main() -> None:
	rows = fetch_titles_and_links(SOURCE_URL)
	save_to_excel(rows, OUTPUT_FILE)
	print(f"Saved {len(rows)} links to {OUTPUT_FILE}")


if __name__ == "__main__":
	main()
