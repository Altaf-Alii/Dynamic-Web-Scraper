# 🌐 Dynamic Web Scraper for Jobs / Products / News

**Python Developer Internship Program**  
Hasnain Karimain Educational Academy — Software House & Training Center

---

## 📌 Project Overview

A CLI + GUI based Dynamic Web Scraper built in Python using requests and BeautifulSoup that extracts real-time data from websites for Jobs, Products, and News.

---

## ✅ Features

### Core Features
- Scrape News from BBC News RSS Feed
- Scrape Jobs from RemoteOK API
- Scrape Products from Books to Scrape
- Search & filter scraped data
- Save data to JSON, CSV, Excel

### Advanced Features
- Error handling (website down, request failed)
- User-Agent headers to avoid blocking
- Retry mechanism (3 attempts)
- Pagination support (multiple pages)
- Clean extracted data
- Modular code structure (9 modules)

### Bonus Features
- 📊 Export to Excel (openpyxl)
- 🖥️ GUI version with Tkinter
- 🔄 Threading for non-blocking GUI scraping
- 🔍 Case-insensitive search

---

## 🌐 Websites Used

| Category | Website | URL |
|----------|---------|-----|
| News | BBC News RSS | feeds.bbci.co.uk/news/rss.xml |
| Jobs | RemoteOK API | remoteok.com/api |
| Products | Books to Scrape | books.toscrape.com |

---

## 🚀 How to Run

### Requirements
```bash
pip install requests beautifulsoup4 openpyxl
```

### Run Program
```bash
python web_scraper.py
```

### Menu Options
```
1.  Scrape News (BBC News)
2.  Scrape Jobs (RemoteOK)
3.  Scrape Products (Books)
4.  Search Data
5.  Filter by Category
6.  View Scraped Data
7.  Save as JSON
8.  Save as CSV
9.  Save as Excel
10. Clear Data
11. Launch GUI
12. Exit
```

---

## 📁 Project Structure

```
Web Scraper/
│
├── web_scraper.py         ← Main Python file (CLI + GUI)
├── scraped_data/          ← Auto-created output folder
│   ├── scraped_*.json
│   ├── scraped_*.csv
│   └── scraped_*.xlsx
└── README.md              ← This file
```

---

## 🎥 Demo Video

[Click here to watch Demo Video](https://drive.google.com/file/d/1OO1JrYvknZf54GKlsPFrBTts2mr7HmXb/view?usp=sharing)

---

*Built with ❤️ using Python, requests & BeautifulSoup*
