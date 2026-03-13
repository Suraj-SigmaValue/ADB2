# ADB2 Master Data Processing Script

This master script is designed to process real estate data from a PostgreSQL database, perform complex aggregations (BHK bifurcation, carpet area range calculations, etc.), and save the results back to the database with targeted replacement support.

## Features

- **Interactive City Selection**: Choose exactly which cities to process from a dynamic list fetched from the database.
- **Targeted Data Replacement**: When processing specific cities, the script only replaces data for those cities in the output tables, leaving other cities untouched.
- **Robust Error Handling**:
  - Handles missing property type mappings by defaulting to 'OTHERS'.
  - Preserves important grouping columns (`Index`, `Project_Name`, `Tower`) even with modern Pandas behavior changes.
- **Flexible Configuration**: Uses environment variables for all database credentials and feature flags.

## Setup

1. **Environment Variables**: Create a `.env` file in the project root with the following variables:
   ```env
   DB_HOST=localhost
   DB_PORT=5433
   DB_NAME=DB-ADB
   DB_USER=postgres
   DB_PASSWORD=your_password
   SAVE_TO_DB=true
   ```

2. **Installation**: Ensure you have the required libraries installed:
   ```bash
   pip install pandas sqlalchemy psycopg2-binary python-dotenv numpy
   ```

## Usage

Run the master script:
```bash
python master.py
```

### City Selection Menu
When started, the script will display available cities:
```text
==================================================
  CITY SELECTION
==================================================
Available cities:
  1. Dubai
  2. mumbai
  3. Pune
  4. Thane
  5. ALL cities
==================================================
Enter city numbers separated by commas (e.g. 1,3) or press Enter for ALL:
Your choice: 3
```

- **Single City**: Enter a number like `3`.
- **Multiple Cities**: Enter comma-separated numbers like `2,4`.
- **All Cities**: Press `Enter` or select the `ALL cities` option.

## Targeted Replacement Logic

The script implements a "Delete-and-Append" strategy for targeted cities:
- If you select **Pune**, the script executes: `DELETE FROM table WHERE city = 'Pune'`.
- It then appends the newly processed **Pune** data.
- Row data for other cities (like **mumbai** or **Thane**) in the database remains **unchanged**.

## Output Tables

The processed data is saved to the following tables in PostgreSQL:
- `city_overview_combined`
- `location_overview_combined`
- `project_wise_summary`
- `total_project_cum_rera_entry`

Local CSV/Excel backups are also generated in the `Output/` directory.

## Maintenance

- **Adding Cities**: New cities added to the `property_transaction_db2` table will automatically appear in the selection menu.
- **Mapping Updates**: If the script crashes with a `KeyError` related to property types, ensure the `RERA All Keywords BHK Prop Type` mapping file is updated. Unmapped types are automatically caught and labeled as `'OTHERS'`.
