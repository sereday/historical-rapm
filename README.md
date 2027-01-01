# Historical RAPM, 1984-85 to 1995-96

Builds one row per player-season: RAPM, team sums, standings
validation, and full-season team stats with SRS.

## Run
    pip install pandas openpyxl lxml requests
    python -I build.py SHEET_ID

SHEET_ID is a link-shared Google Sheet in the expected format.
Output: player_team_seasons.csv

## Columns
- No prefix: player RAPM, interval, sampled possessions and points
- team_sum_: player counts summed by team and year
- val_: wins and losses from the sheet's validation tabs
- bbr_, bbr_tot_, bbr_opp_: Basketball Reference team stats, via
  https://github.com/sumitrodatta/bball-reference-datasets

## Checks
Stops if a join changes the row count or a team doesn't match.

## Caveats
- year is the season's END year
- RAPM comes from sampled games, not full seasons
- 1994-95 is missing from the source workbook
- team_sum_ counts all five players, so about 5x team totals
- Data isn't included; source data belongs to its owners
