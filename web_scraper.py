"""
╔══════════════════════════════════════════════════════════╗
║       DYNAMIC WEB SCRAPER - JOBS / PRODUCTS / NEWS      ║
║       Python Developer Internship Program                ║
║       Hasnain Karimain Educational Academy               ║
╚══════════════════════════════════════════════════════════╝

Features:
  - Scrape Jobs, Products, News from real websites
  - Search & filter scraped data
  - Save data to JSON, CSV, Excel
  - Handle errors, headers, pagination
  - Clean extracted data
  - GUI version (Tkinter)
  - Schedule scraping
  - Modular code structure
"""

import requests
from bs4 import BeautifulSoup
import json
import csv
import os
import time
import datetime
import tkinter as tk
from tkinter import messagebox, ttk, scrolledtext
import threading

try:
    import openpyxl
    EXCEL_AVAILABLE = True
except:
    EXCEL_AVAILABLE = False

# ─────────────────────────────────────────────
#  CONSTANTS
# ─────────────────────────────────────────────
OUTPUT_DIR = "scraped_data"
HEADERS    = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/120.0.0.0 Safari/537.36"
    ),
    "Accept-Language": "en-US,en;q=0.9",
}


# ══════════════════════════════════════════════
#  MODULE 1 — SETUP
# ══════════════════════════════════════════════

def setup():
    """Create output directory if not exists."""
    if not os.path.exists(OUTPUT_DIR):
        os.makedirs(OUTPUT_DIR)


# ══════════════════════════════════════════════
#  MODULE 2 — FETCH PAGE
# ══════════════════════════════════════════════

def fetch_page(url: str, retries: int = 3) -> BeautifulSoup:
    """Fetch a webpage and return BeautifulSoup object."""
    for attempt in range(1, retries + 1):
        try:
            print(f"  🌐 Fetching: {url[:60]}...")
            response = requests.get(url, headers=HEADERS, timeout=15)
            response.raise_for_status()
            return BeautifulSoup(response.text, "html.parser")
        except requests.exceptions.ConnectionError:
            print(f"  ❌ Connection error (attempt {attempt}/{retries})")
        except requests.exceptions.Timeout:
            print(f"  ❌ Timeout (attempt {attempt}/{retries})")
        except requests.exceptions.HTTPError as e:
            print(f"  ❌ HTTP Error: {e}")
            break
        except Exception as e:
            print(f"  ❌ Error: {e}")
        if attempt < retries:
            print(f"  🔄 Retrying in 2 seconds...")
            time.sleep(2)
    return None


# ══════════════════════════════════════════════
#  MODULE 3 — NEWS SCRAPER (BBC News)
# ══════════════════════════════════════════════

def scrape_news(pages: int = 1) -> list:
    """Scrape latest news from BBC News."""
    news    = []
    base_url = "https://feeds.bbci.co.uk/news/rss.xml"

    print(f"\n📰 Scraping BBC News RSS Feed...")
    soup = fetch_page(base_url)
    if not soup:
        print("❌ Could not fetch news.")
        return news

    items = soup.find_all("item")
    for item in items[:20]:
        try:
            title = item.find("title")
            desc  = item.find("description")
            link  = item.find("link")
            date  = item.find("pubdate")

            news.append({
                "category"  : "News",
                "title"     : title.text.strip() if title else "N/A",
                "description": desc.text.strip()[:200] if desc else "N/A",
                "source"    : "BBC News",
                "link"      : link.next_sibling.strip() if link else "N/A",
                "date"      : date.text.strip() if date else "N/A",
                "scraped_at": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            })
        except Exception as e:
            continue

    print(f"✅ Scraped {len(news)} news articles.")
    return news


# ══════════════════════════════════════════════
#  MODULE 4 — JOBS SCRAPER (RemoteOK)
# ══════════════════════════════════════════════

def scrape_jobs(keyword: str = "python", pages: int = 1) -> list:
    """Scrape jobs from RemoteOK API."""
    jobs = []
    print(f"\n💼 Scraping Jobs for '{keyword}'...")

    try:
        url      = "https://remoteok.com/api"
        response = requests.get(url, headers=HEADERS, timeout=15)
        data     = response.json()

        for job in data[1:]:  # First item is metadata
            if not isinstance(job, dict):
                continue
            title    = job.get("position", "")
            company  = job.get("company", "")
            tags     = " ".join(job.get("tags", []))
            location = job.get("location", "Remote")
            link     = f"https://remoteok.com/remote-jobs/{job.get('id','')}"
            date     = job.get("date", "N/A")

            # Filter by keyword
            if keyword.lower() in title.lower() or keyword.lower() in tags.lower():
                jobs.append({
                    "category"  : "Job",
                    "title"     : title,
                    "company"   : company,
                    "location"  : location,
                    "tags"      : tags[:100],
                    "link"      : link,
                    "date"      : date,
                    "scraped_at": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                })

            if len(jobs) >= 20:
                break

    except Exception as e:
        print(f"❌ Error scraping jobs: {e}")

    print(f"✅ Scraped {len(jobs)} jobs.")
    return jobs


# ══════════════════════════════════════════════
#  MODULE 5 — PRODUCTS SCRAPER (Books to Scrape)
# ══════════════════════════════════════════════

def scrape_products(pages: int = 2) -> list:
    """Scrape products from Books to Scrape (practice site)."""
    products = []
    print(f"\n🛒 Scraping Products from Books to Scrape...")

    for page in range(1, pages + 1):
        url  = f"https://books.toscrape.com/catalogue/page-{page}.html"
        soup = fetch_page(url)
        if not soup:
            break

        books = soup.find_all("article", class_="product_pod")
        for book in books:
            try:
                title  = book.find("h3").find("a")["title"]
                price  = book.find("p", class_="price_color").text.strip()
                rating_map = {"One": 1, "Two": 2, "Three": 3,
                              "Four": 4, "Five": 5}
                rating_word = book.find("p", class_="star-rating")["class"][1]
                rating = rating_map.get(rating_word, 0)
                link   = "https://books.toscrape.com/catalogue/" + \
                         book.find("h3").find("a")["href"].replace("../", "")

                products.append({
                    "category"  : "Product",
                    "name"      : title,
                    "price"     : price,
                    "rating"    : f"{rating}/5 ⭐",
                    "link"      : link,
                    "scraped_at": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                })
            except Exception:
                continue

        print(f"  📄 Page {page} scraped — {len(products)} products so far")
        time.sleep(1)

    print(f"✅ Scraped {len(products)} products.")
    return products


# ══════════════════════════════════════════════
#  MODULE 6 — SEARCH & FILTER
# ══════════════════════════════════════════════

def search_data(data: list, keyword: str) -> list:
    """Case-insensitive search in scraped data."""
    keyword = keyword.lower()
    results = []
    for item in data:
        for val in item.values():
            if keyword in str(val).lower():
                results.append(item)
                break
    return results


def filter_by_category(data: list, category: str) -> list:
    """Filter data by category (News/Job/Product)."""
    return [d for d in data if d.get("category", "").lower() == category.lower()]


# ══════════════════════════════════════════════
#  MODULE 7 — DATA STORAGE
# ══════════════════════════════════════════════

def save_json(data: list, filename: str = ""):
    """Save scraped data to JSON file."""
    setup()
    if not filename:
        ts       = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        filename = os.path.join(OUTPUT_DIR, f"scraped_{ts}.json")
    with open(filename, "w", encoding="utf-8") as f:
        json.dump(data, f, indent=4, ensure_ascii=False)
    print(f"✅ Saved to JSON: {filename}")
    return filename


def save_csv(data: list, filename: str = ""):
    """Save scraped data to CSV file."""
    setup()
    if not data:
        print("❌ No data to save.")
        return
    if not filename:
        ts       = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        filename = os.path.join(OUTPUT_DIR, f"scraped_{ts}.csv")
    all_keys = []
    for item in data:
        for k in item.keys():
            if k not in all_keys:
                all_keys.append(k)
    with open(filename, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=all_keys, extrasaction="ignore")
        writer.writeheader()
        for row in data:
            writer.writerow({k: row.get(k, "") for k in all_keys})
    print(f"✅ Saved to CSV: {filename}")
    return filename


def save_excel(data: list, filename: str = ""):
    """Save scraped data to Excel file."""
    if not EXCEL_AVAILABLE:
        print("❌ openpyxl not installed.")
        return
    setup()
    if not filename:
        ts       = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        filename = os.path.join(OUTPUT_DIR, f"scraped_{ts}.xlsx")

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Scraped Data"

    if data:
        headers = list(data[0].keys())
        ws.append(headers)
        for row in data:
            ws.append(list(row.values()))

    wb.save(filename)
    print(f"✅ Saved to Excel: {filename}")
    return filename


# ══════════════════════════════════════════════
#  MODULE 8 — CLI MENU
# ══════════════════════════════════════════════

def cli_menu():
    print("\n" + "═" * 55)
    print("   🌐  DYNAMIC WEB SCRAPER  🌐")
    print("   Hasnain Karimain Educational Academy")
    print("═" * 55)

    setup()
    scraped_data = []

    while True:
        print("\n─── MAIN MENU ───")
        print("1.  Scrape News (BBC News)")
        print("2.  Scrape Jobs (RemoteOK)")
        print("3.  Scrape Products (Books)")
        print("4.  Search Data")
        print("5.  Filter by Category")
        print("6.  View Scraped Data")
        print("7.  Save as JSON")
        print("8.  Save as CSV")
        print("9.  Save as Excel")
        print("10. Clear Data")
        print("11. Launch GUI")
        print("12. Exit")

        choice = input("\nSelect option (1-12): ").strip()

        if choice == "1":
            data = scrape_news()
            scraped_data.extend(data)
            print(f"📊 Total data: {len(scraped_data)} items")

        elif choice == "2":
            kw   = input("Enter job keyword (e.g. python, react): ").strip()
            data = scrape_jobs(kw or "python")
            scraped_data.extend(data)
            print(f"📊 Total data: {len(scraped_data)} items")

        elif choice == "3":
            pg   = input("How many pages? (1-5): ").strip()
            pg   = int(pg) if pg.isdigit() else 1
            data = scrape_products(pg)
            scraped_data.extend(data)
            print(f"📊 Total data: {len(scraped_data)} items")

        elif choice == "4":
            if not scraped_data:
                print("⚠️  No data. Scrape first.")
                continue
            kw      = input("Search keyword: ").strip()
            results = search_data(scraped_data, kw)
            print(f"\n🔍 Found {len(results)} results for '{kw}':")
            for r in results[:5]:
                title = r.get("title") or r.get("name") or r.get("position", "N/A")
                print(f"  • {title}")

        elif choice == "5":
            if not scraped_data:
                print("⚠️  No data. Scrape first.")
                continue
            print("Categories: News / Job / Product")
            cat     = input("Enter category: ").strip()
            results = filter_by_category(scraped_data, cat)
            print(f"\n📋 {len(results)} '{cat}' items found:")
            for r in results[:5]:
                title = r.get("title") or r.get("name", "N/A")
                print(f"  • {title}")

        elif choice == "6":
            if not scraped_data:
                print("⚠️  No data. Scrape first.")
                continue
            print(f"\n📋 Scraped Data ({len(scraped_data)} items):")
            for i, item in enumerate(scraped_data[:10], 1):
                title = item.get("title") or item.get("name", "N/A")
                cat   = item.get("category", "N/A")
                print(f"  {i}. [{cat}] {title[:60]}")

        elif choice == "7":
            if not scraped_data:
                print("⚠️  No data.")
                continue
            save_json(scraped_data)

        elif choice == "8":
            if not scraped_data:
                print("⚠️  No data.")
                continue
            save_csv(scraped_data)

        elif choice == "9":
            if not scraped_data:
                print("⚠️  No data.")
                continue
            save_excel(scraped_data)

        elif choice == "10":
            scraped_data = []
            print("✅ Data cleared.")

        elif choice == "11":
            print("\n🖥️  Launching GUI...")
            launch_gui()

        elif choice == "12":
            print("\n👋 Goodbye!")
            break

        else:
            print("⚠️  Invalid choice.")


# ══════════════════════════════════════════════
#  MODULE 9 — GUI (TKINTER)
# ══════════════════════════════════════════════

def launch_gui():
    root = tk.Tk()
    root.title("🌐 Dynamic Web Scraper")
    root.geometry("900x650")
    root.configure(bg="#1e1e2e")

    BG     = "#1e1e2e"
    FG     = "#cdd6f4"
    ACCENT = "#89b4fa"
    BTN_BG = "#313244"
    GREEN  = "#a6e3a1"
    RED    = "#f38ba8"

    data_ref = [[]]

    tk.Label(root, text="🌐 Dynamic Web Scraper",
             font=("Consolas", 14, "bold"), bg=BG, fg=ACCENT).pack(pady=8)
    tk.Label(root, text="Hasnain Karimain Educational Academy",
             font=("Consolas", 9), bg=BG, fg=FG).pack()

    btn_cfg = dict(font=("Consolas", 9, "bold"), bg=BTN_BG, fg=FG,
                   relief="flat", padx=10, pady=6, cursor="hand2")

    # ── Top Buttons ───────────────────────────
    btn_frame = tk.Frame(root, bg=BG)
    btn_frame.pack(pady=8)

    def run_scrape(func, *args):
        def task():
            status.config(text="🔄 Scraping...", fg=ACCENT)
            root.update()
            result = func(*args)
            if result:
                data_ref[0].extend(result)
                refresh_table()
                status.config(
                    text=f"✅ Scraped {len(result)} items! Total: {len(data_ref[0])}",
                    fg=GREEN)
            else:
                status.config(text="❌ Scraping failed!", fg=RED)
        threading.Thread(target=task, daemon=True).start()

    def do_news():
        run_scrape(scrape_news)

    def do_jobs():
        kw = keyword_entry.get().strip() or "python"
        run_scrape(scrape_jobs, kw)

    def do_products():
        run_scrape(scrape_products, 1)

    def do_search():
        kw      = keyword_entry.get().strip()
        results = search_data(data_ref[0], kw) if kw else data_ref[0]
        refresh_table(results)
        status.config(text=f"🔍 Found {len(results)} results", fg=ACCENT)

    def do_save_json():
        if not data_ref[0]:
            messagebox.showwarning("Warning", "No data!")
            return
        f = save_json(data_ref[0])
        status.config(text=f"✅ Saved: {f}", fg=GREEN)

    def do_save_csv():
        if not data_ref[0]:
            messagebox.showwarning("Warning", "No data!")
            return
        f = save_csv(data_ref[0])
        status.config(text=f"✅ Saved: {f}", fg=GREEN)

    def do_save_excel():
        if not data_ref[0]:
            messagebox.showwarning("Warning", "No data!")
            return
        f = save_excel(data_ref[0])
        status.config(text=f"✅ Saved: {f}", fg=GREEN)

    def do_clear():
        data_ref[0] = []
        refresh_table()
        status.config(text="✅ Data cleared.", fg=GREEN)

    tk.Button(btn_frame, text="📰 News",     command=do_news,       **btn_cfg).grid(row=0, column=0, padx=4)
    tk.Button(btn_frame, text="💼 Jobs",     command=do_jobs,       **btn_cfg).grid(row=0, column=1, padx=4)
    tk.Button(btn_frame, text="🛒 Products", command=do_products,   **btn_cfg).grid(row=0, column=2, padx=4)
    tk.Button(btn_frame, text="🔍 Search",   command=do_search,     **btn_cfg).grid(row=0, column=3, padx=4)
    tk.Button(btn_frame, text="💾 JSON",     command=do_save_json,  **btn_cfg).grid(row=0, column=4, padx=4)
    tk.Button(btn_frame, text="💾 CSV",      command=do_save_csv,   **btn_cfg).grid(row=0, column=5, padx=4)
    tk.Button(btn_frame, text="📊 Excel",    command=do_save_excel, **btn_cfg).grid(row=0, column=6, padx=4)
    tk.Button(btn_frame, text="🗑️ Clear",   command=do_clear,      **btn_cfg).grid(row=0, column=7, padx=4)

    # ── Search Bar ────────────────────────────
    sf = tk.Frame(root, bg=BG)
    sf.pack(fill="x", padx=20, pady=4)
    tk.Label(sf, text="🔍 Keyword:", font=("Consolas", 10),
             bg=BG, fg=FG).pack(side="left")
    keyword_entry = tk.Entry(sf, font=("Consolas", 10), bg="#313244",
                              fg=FG, insertbackground=FG,
                              relief="flat", bd=4, width=30)
    keyword_entry.pack(side="left", padx=8)

    # ── Table ─────────────────────────────────
    cols = ("Category", "Title/Name", "Source/Company", "Date/Price", "Link")
    tree = ttk.Treeview(root, columns=cols, show="headings", height=20)
    for col in cols:
        tree.heading(col, text=col)
    tree.column("Category",       width=80)
    tree.column("Title/Name",     width=280)
    tree.column("Source/Company", width=130)
    tree.column("Date/Price",     width=120)
    tree.column("Link",           width=200)

    scroll = ttk.Scrollbar(root, orient="vertical", command=tree.yview)
    tree.configure(yscrollcommand=scroll.set)
    tree.pack(fill="both", expand=True, padx=20, pady=5)
    scroll.pack(side="right", fill="y")

    def refresh_table(data=None):
        tree.delete(*tree.get_children())
        items = data if data is not None else data_ref[0]
        for item in items:
            cat   = item.get("category", "N/A")
            title = item.get("title") or item.get("name", "N/A")
            src   = item.get("source") or item.get("company") or item.get("scraped_at", "N/A")
            date  = item.get("date") or item.get("price", "N/A")
            link  = item.get("link", "N/A")
            tree.insert("", "end", values=(cat, title[:50], src[:20], date[:20], link[:40]))

    # ── Status ────────────────────────────────
    status = tk.Label(root, text="Ready — Click a button to scrape data",
                      font=("Consolas", 9), bg="#313244", fg=FG, anchor="w")
    status.pack(fill="x", padx=20, pady=5)

    root.mainloop()


# ─────────────────────────────────────────────
if __name__ == "__main__":
    cli_menu()
