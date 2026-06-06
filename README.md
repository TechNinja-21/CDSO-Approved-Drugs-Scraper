Setup
-----

1. (Optional) Create a conda or venv and activate it. Example with conda:

```powershell
conda create -n scraper-env python=3.10 -y
conda activate scraper-env
```

2. Install packages (already installed by the assistant), or use:

```powershell
pip install -r requirements.txt
```

3. If you plan to use Playwright, install browsers:

```powershell
python -m playwright install
```

Quick run
---------

Run the starter scraper:

```powershell
python scraper.py
```

Files
-----

- requirements.txt — packages list
- scraper.py — starter example using `requests` + `BeautifulSoup`

Notes
-----

- For Selenium use, download a matching WebDriver (ChromeDriver/GeckoDriver) and add it to PATH.
- Playwright usage requires `python -m playwright install` to get browser binaries.
