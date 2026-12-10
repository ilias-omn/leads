# Business Finder (website) and Casablanca business lists

## Business Finder: search any city in the world

A small website that runs on your own computer. Pick a city and a type of business, click
**Search**, see the results in a table, and download them as Excel or CSV.

**Start it:** double-click **`start_app.bat`**. A black window opens (keep it open) and then your
browser shows the site. The first start installs what it needs, which takes a minute.
To stop it, close the black window.
(Without the .bat file: open a terminal in this folder and type `python app.py`.)

**Two sources**, chosen at the top of the page:

| Source | Covers | Good to know |
|---|---|---|
| **Worldwide** | Any city: type it, adding the country when the name is ambiguous (`Lyon, France`) | Data from OpenStreetMap, the free world map. Best in Europe and big cities; small towns may have few results. Results arrive in under a minute, or a little longer when the map servers are busy. |
| **Morocco (kerix.net)** | 20 Moroccan cities, chosen from a list | More complete for Morocco: phone and address for almost every business. Reads pages slowly on purpose (about 5 seconds per business). |

Options on the page:
- **Type of business:** about 50 ready-made types. Choose *Other (type your own)* for anything
  else: an OpenStreetMap tag such as `shop=bicycle` for Worldwide (list at
  <https://wiki.openstreetmap.org/wiki/Map_features>), or a kerix.net category name such as
  `notaires` for Morocco.
- **Max results:** stop after this many businesses.
- **Only businesses with a phone, email or website** (Worldwide): leaves out map entries with no
  way to contact them.
- **Look for emails on their websites:** visits each company's website to find a public email.
  Slower (2–3 seconds per website), up to 150 websites per search.
- **Stop** keeps what was found so far.

On the results: click the **With phone / With email / With website** boxes to show only those
businesses, click a column title to sort, type in the filter box to search, switch to **Map** to
see every business on a map (Worldwide only), and use **Copy emails / Copy phones** to paste a
whole list elsewhere. Your last searches appear under the search bar; click one to run it again.
The moon button switches between light and dark mode.

Every search is also saved in the `output` folder (`.xlsx` and `.csv`). The columns are Name,
Category, Phone, Email, Website, Address, and Source (a link to the business on the map or on
kerix.net). Phones are in international format (`+33142334455`).

**Check that it works:** `python app.py --test` runs 3 test cases without internet: map data
becomes clean rows (phone, email and address formats for France, Germany, Morocco and the US),
searches are built correctly for cities and villages, and duplicates/empty rows are removed
before the Excel and CSV files are written.

Settings (port, default max results, email limit, list of business types and Moroccan cities)
are in the CONFIG section at the top of `app.py`.

Worldwide data © OpenStreetMap contributors, under the ODbL licence: it is free to use,
including commercially. If you publish or share a list, credit "© OpenStreetMap contributors".

---

## Casablanca business lists (one program per type)

These programs collect the public contact details of businesses in **Casablanca** from the
business directory [kerix.net](https://www.kerix.net) and save them in an Excel file.

There is one program per type of business. Each Excel file has these columns:

| Name | Phone | Email | Website | Address | Source |
|---|---|---|---|---|---|
| Company name | International format, e.g. `+212522860888` | When one is published (see "Good to know") | The company's site | Street, postcode, city | The kerix.net page the row comes from |

---

## 1. Install (one time only)

1. Install **Python 3.11 or newer** from <https://www.python.org/downloads/>.
   On Windows, tick **"Add python.exe to PATH"** on the first screen of the installer.
2. Open a terminal in this folder:
   - **Windows:** open the folder in File Explorer, click the address bar, type `cmd`, press Enter.
   - **Mac:** right-click the folder, then *New Terminal at Folder*.
3. Type this and press Enter:

   ```
   pip install -r requirements.txt
   ```

## 2. Run

In the same terminal, type `python` followed by the name of a program, for example:

```
python scrape_plumbers_casablanca.py
```

You will see each business appear as it is collected. When it finishes, the Excel file is in the
**`output`** folder, named like `plumbers_casablanca_2026-11-27.xlsx`.

**No Excel on the computer?** A plain-text copy of the same list is saved next to it, with the
same name ending in `.csv`. It opens in Notepad or any editor. To see it as a real spreadsheet
for free, go to <https://sheets.new>, then *File > Import > Upload* and choose either file.

To stop early, press **Ctrl+C**: everything collected so far is still saved.

| Program | Type of business | Listings in Casablanca* |
|---|---|---|
| `scrape_accountants_casablanca.py` | Chartered accountants | 33 |
| `scrape_air_conditioning_casablanca.py` | Air conditioning companies | 180 |
| `scrape_aluminium_joinery_casablanca.py` | Aluminium, steel and PVC joinery | 80 |
| `scrape_architects_casablanca.py` | Architects | 31 |
| `scrape_car_rental_casablanca.py` | Car rental agencies | 37 |
| `scrape_cleaning_companies_casablanca.py` | Cleaning companies | 111 |
| `scrape_communication_agencies_casablanca.py` | Communication agencies | 65 |
| `scrape_electricians_casablanca.py` | Electricians (electrical installation) | 203 |
| `scrape_event_organizers_casablanca.py` | Event organisers | 22 |
| `scrape_insurance_brokers_casablanca.py` | Insurance brokers | 27 |
| `scrape_interior_architects_casablanca.py` | Interior architects | 35 |
| `scrape_lawyers_casablanca.py` | Business lawyers | 31 |
| `scrape_movers_casablanca.py` | Moving companies | 18 |
| `scrape_plumbers_casablanca.py` | Plumbers | 63 |
| `scrape_real_estate_agencies_casablanca.py` | Real estate agencies | 34 |
| `scrape_restaurants_caterers_casablanca.py` | Restaurants and caterers | 21 |
| `scrape_security_companies_casablanca.py` | Security and guarding companies | 57 |
| `scrape_temp_agencies_casablanca.py` | Temporary work agencies | 37 |
| `scrape_travel_agencies_casablanca.py` | Travel agencies | 19 |
| `scrape_web_development_casablanca.py` | Web development agencies | 68 |

\* Counted on kerix.net on 27 November 2026; the directory changes over time.

**How long does it take?** The program waits 2 to 3 seconds between pages on purpose, so it does
not overload the websites. Count about 5 seconds per business without a website and about
15 seconds per business with one. A list of 30 businesses takes around 5 minutes; the largest
list (electricians) can take 40 minutes.

## 3. Check that everything works (3 test cases)

This check needs no internet connection and takes a few seconds:

```
python scrape_plumbers_casablanca.py --test
```

| Test case | What is checked | Example |
|---|---|---|
| 1. Phone numbers | Every spelling of a Moroccan number becomes `+212XXXXXXXXX`; foreign numbers are left alone | `05 22 86 08 88` and `00212 522 86 08 88` both become `+212522860888` |
| 2. Reading the pages | Name, city, phone, website and address are read correctly from a sample directory page; businesses from another city and non-company links are recognised | `20100` + `Casablanca` becomes `..., 20100 Casablanca, Maroc` |
| 3. Cleaning the list | Duplicates and empty rows are removed | 8 sample rows in, 4 rows out (2 duplicates and 2 empty rows removed) |

Expected result:

```
PASS   Test 1 - phone numbers are normalised
PASS   Test 2 - directory pages are read correctly
PASS   Test 3 - duplicates and empty rows are removed

ALL 3 TESTS PASSED
```

For a short real trial (first page only, 5 businesses, about 1 minute), add `--quick`:

```
python scrape_plumbers_casablanca.py --quick
```

## 4. Settings

Open a program with Notepad. The **CONFIG** section at the very top holds every setting, each
with an explanation. The most useful ones:

| Setting | Meaning | Default |
|---|---|---|
| `MAX_PAGES` | How many result pages to read (20 businesses per page) | `15` (enough for every list above) |
| `MAX_COMPANIES` | Stop after this many businesses (`0` = no limit) | `0` |
| `DELAY_MIN_SECONDS` / `DELAY_MAX_SECONDS` | Pause between two requests to the same website | `2.0` / `3.0` |
| `FIND_EMAIL_ON_COMPANY_WEBSITE` | Look for an email on each company's own website (`False` = faster, but no emails) | `True` |
| `ALSO_SAVE_CSV` | Also save a plain-text `.csv` copy of the list, readable without Excel | `True` |

**Another type of business?** kerix.net has several thousand categories. Copy any program, give
the copy a new name, and change three lines in its CONFIG section: `BUSINESS_LABEL`,
`OUTPUT_NAME`, and `CATEGORY_SLUG`. The slug is the last part of the category's address on
kerix.net: for `https://www.kerix.net/fr/annuaire-entreprise/notaires.html` it is `notaires`.

## 5. If something goes wrong

| What you see | What to do |
|---|---|
| `'python' is not recognized` | Use `py` instead of `python`, or reinstall Python with "Add python.exe to PATH" ticked |
| `A required package is missing` | Run `pip install -r requirements.txt` again |
| `No business was found for this category` | Check the spelling of `CATEGORY_SLUG` in the CONFIG section |
| `STOPPED: 5 pages in a row failed` | The directory is down or limiting access. Wait an hour and run it again |
| The `.xlsx` file shows strange symbols | It was opened in a text editor, which cannot read Excel files. Open it with Excel or Google Sheets, or open the `.csv` copy instead |
| The Excel file has a time in its name | The usual file was open in Excel, so a second file was created. Close Excel before running |

The program never stops with a raw error. Every run also writes a detailed diary in the **`logs`**
folder; send that file along if you need help.

## Good to know

- **Phone and address are there for almost every business; website and email are not.** kerix.net
  does not publish email addresses, and it shows a website for only some businesses (mostly the
  ones with an enriched listing, which appear first). When a website is shown, the program opens
  its home page (and its contact page if needed) and keeps a public email address found there.
  All other businesses have empty Website and Email cells.
- **Casablanca only.** The directory shows a few sponsored listings from other cities at the top of
  every list. The program skips them and tells you so on screen.
- **Respectful collection.** The program reads each website's `robots.txt` rules and obeys them,
  pauses between requests, and collects only information the businesses published themselves.
- **Using the list.** kerix.net's terms of use forbid republishing its content without its written
  permission, so keep the files for your own prospecting. Before sending marketing emails, check
  the rules that apply to you (in Morocco, law 09-08 on personal data, supervised by the CNDP).
