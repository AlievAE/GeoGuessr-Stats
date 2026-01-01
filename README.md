# GeoGuessr Daily Challenge Stats

A Python tool to fetch and analyze your GeoGuessr daily challenge results, generating a comprehensive Excel spreadsheet with detailed statistics and visualizations.

## What This Code Does

This project consists of two main scripts:

### 1. `scrape_dc_results.py`
Fetches your daily challenge results from the GeoGuessr API:
- Connects to the GeoGuessr API using your authentication token
- Retrieves all daily challenge IDs from your feed
- Extracts your results for each challenge (scores, countries, times, etc.)
- Saves all results to a JSON file (`results.json` by default)

### 2. `create_spreadsheet.py`
Creates a comprehensive Excel spreadsheet with:
- **Challenges Sheet**: Detailed breakdown of each challenge with scores, countries, regions, and times for all 5 rounds
- **Overview Sheet**: Summary statistics including total challenges, average scores, best/worst scores, perfect rounds, and more
- **Country Stats Sheet**: Statistics aggregated by country (rounds played, average score, median, min/max scores, average time)
- **Region Stats Sheet**: Statistics aggregated by geographical region (same metrics as Country Stats)

**Example Spreadsheet**: [View an example of the resulting spreadsheet](https://docs.google.com/spreadsheets/d/14SByq3E1NwzsKiCvr-S8WNFMh-PghIzCEASdH_9z2YQ/edit?gid=1414535546#gid=1414535546)

## Prerequisites

- Python 3.7+
- A GeoGuessr account
- Your GeoGuessr authentication token (`_ncfa` cookie)

## Installation

1. Clone or download this repository

2. Install required packages:
```bash
pip install -r requirements.txt
```

3. Create a `credentials.txt` file in the project root with your GeoGuessr authentication token:
```
_ncfa=YOUR_TOKEN_HERE
```

**How to get your `_ncfa` token:**
1. Log in to [GeoGuessr.com](https://www.geoguessr.com)
2. Open your browser's Developer Tools (F12)
3. Go to the Application/Storage tab → Cookies → `https://www.geoguessr.com`
4. Find the `_ncfa` cookie and copy its value
5. Paste it into `credentials.txt` as shown above

## Usage

### Step 1: Fetch Your Challenge Results

Run the scraper script to fetch your daily challenge data:

```bash
python scrape_dc_results.py YOUR_USERNAME
```

**Options:**
- `YOUR_USERNAME`: Your GeoGuessr username (required)
- `--output_file` or `-o`: Output JSON file path (default: `results.json`)

**Example:**
```bash
python scrape_dc_results.py PozhiloyMamontenok
python scrape_dc_results.py PozhiloyMamontenok -o my_results.json
```

This will:
- Fetch all daily challenge IDs from your feed
- Extract your results for each challenge
- Save everything to `results.json` (or your specified file)

**Note:** The script includes rate limiting to be respectful to GeoGuessr's servers. Large datasets may take several minutes to fetch.

### Step 2: Create Your Spreadsheet

Generate the Excel spreadsheet from your results:

```bash
python create_spreadsheet.py
```

**Options:**
- `--input_file` or `-i`: Input JSON file (default: `results.json`)
- `--output_file` or `-o`: Output Excel file (default: `daily_challenges_stats.xlsx`)

**Examples:**
```bash
# Use default files (results.json → daily_challenges_stats.xlsx)
python create_spreadsheet.py

# Specify custom files
python create_spreadsheet.py -i my_results.json -o my_stats.xlsx

# Short form
python create_spreadsheet.py --input_file results.json --output_file stats.xlsx
```

The spreadsheet will be saved as `daily_challenges_stats.xlsx` (or your specified filename).

## Tips

1. **Manual Data Entry**: You can manually add challenge data directly in the Challenges sheet. The formulas will automatically recalculate statistics.

2. **Date Filtering**: Use the yellow-highlighted date cells in Overview, Country Stats, and Region Stats to filter statistics by date range. Leave cells empty to include all dates.

3. **Sorting**: Click the arrows in column headers to sort data.

4. **Updating Data**: 
   - Re-run `scrape_dc_results.py` periodically to fetch new challenges
   - The script will append new results (you may want to merge or replace the JSON file)
   - Re-run `create_spreadsheet.py` to regenerate the spreadsheet with updated data

## Troubleshooting

**"requests" is not defined**: Make sure you've installed all requirements: `pip install -r requirements.txt`

**Authentication errors**: Verify your `_ncfa` token in `credentials.txt` is correct and not expired. You may need to refresh it from your browser.

**Empty results**: Make sure you've played daily challenges and that your username is spelled correctly (case-sensitive).

**Formula errors in Excel**: Make sure you're using a recent version of Excel.

## License

This project is for personal use. Please respect GeoGuessr's terms of service and rate limits when using this tool.
