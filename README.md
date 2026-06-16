# IPL Statistics Automation Dashboard

A Python automation project that fetches IPL statistics from Cricbuzz and exports the top player leaderboards into an Excel workbook.

## Features

- Fetches IPL statistics from Cricbuzz
- Extracts:
  - Top 5 Run Scorers
  - Top 5 Wicket Takers
  - Top 5 Players with Most 4s
  - Top 5 Players with Most 6s
- Saves the results into a formatted Excel workbook
- Includes a summary sheet with category leaders
- Supports custom Cricbuzz IPL series URLs

## Tech Stack

- Python
- requests
- pandas
- openpyxl

## Project Structure

```text
.
├── ipl_stats_scraper.py
├── requirements.txt
├── README.md
└── outputs
    └── ipl_statistics.xlsx
```

## Installation

Clone the repository and install the required packages:

```bash
pip install -r requirements.txt
```

## Usage

Run the scraper with the default Cricbuzz IPL 2026 stats page:

```bash
python ipl_stats_scraper.py
```

Save the workbook to a custom location:

```bash
python ipl_stats_scraper.py --output outputs/ipl_statistics.xlsx
```

Use another Cricbuzz IPL season stats page:

```bash
python ipl_stats_scraper.py --series-url "https://www.cricbuzz.com/cricket-series/9237/indian-premier-league-2025/stats"
```

## Excel Output

The generated workbook contains these sheets:

- `Runs`
- `Wickets`
- `Most Fours`
- `Most Sixes`
- `Summary`

Sample output is available at:

```text
outputs/ipl_statistics.xlsx
```

## Excel Output Screenshots

### Summary Sheet

### Top Run Scorers
![Top Run Scorers](Screenshot 2026-06-16 145819)

### Top Wicket Takers
![Top Wicket Takers](Screenshot 2026-06-16 145843)

### Most fours players
![Most fours players](Screenshot 2026-06-16 145902)

### Most Sixes players
![Most Sixes players](Screenshot 2026-06-16 145939)

## Data Source

Statistics are fetched from Cricbuzz:

```text
https://www.cricbuzz.com/cricket-series/9241/indian-premier-league-2026/stats
```

## Notes

This project is intended for learning, automation practice, and portfolio demonstration. Cricbuzz page structure may change over time, so the parser may need updates if the website changes.
