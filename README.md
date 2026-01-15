# Vehicle Miles Driven Projection Script

A Python script that generates CSV and Excel reports of vehicle miles driven using the Samsara API. The script supports both the Trips endpoint (default) and IFTA endpoint for mileage data, with features for testing, caching, and comprehensive reporting.

## Features

- **Dual Data Sources**: Supports both Trips and IFTA endpoints
  - **Trips endpoint** (default): Real-time trip data with distance measurements
  - **IFTA endpoint**: Compliance-focused mileage reporting
- **Dual Environment Support**: Works in both CLI and Samsara Functions serverless environments
- **Email Delivery**: Sends reports as email attachments via Mailgun (serverless mode) or saves to local files (CLI mode)
- **API Validation**: Automatically validates required API scopes before processing
- **Pagination Support**: Handles large vehicle lists with automatic pagination
- **Rate Limiting**: Built-in exponential backoff retry logic for API rate limits
- **Caching**: Optional daily cache to avoid redundant API calls (CLI only)
- **Test Mode**: Limit processing to 3 vehicles for quick testing
- **Comprehensive Reporting**: Generates both CSV and Excel files with monthly breakdowns and annual projections
- **Excel Formatting**: Auto-sized columns, number formatting, and conditional highlighting (red for projections < 2500 miles)
- **Time-Elapsed Annualization**: Accurate annual projection based on daily mileage rate and days remaining in year

## Requirements

- Python 3.13+
- Samsara API token with appropriate scopes:
  - Read Org Information
  - Read Vehicles
  - Read Trips (for trips endpoint) OR Read IFTA (US) (for IFTA endpoint)
- Dependencies: `requests`, `python-dotenv`, `openpyxl` (for Excel output)

## Installation

1. Clone or download this repository

2. Install dependencies:
   ```bash
   pip install -r requirements.txt
   ```

   Or using pip with pyproject.toml:
   ```bash
   pip install -e .
   ```

3. Create a `.env` file in the project root:
   ```
   SAMSARA_API_TOKEN=your_api_token_here
   ```

## Usage

### Basic Usage

```bash
# Default: Uses Trips endpoint, processes all vehicles
python main.py
```

### Command Line Options

```bash
# Use IFTA endpoint instead of Trips
python main.py --use-ifta

# Test mode: Only process first 3 vehicles
python main.py --test

# Use cached results (no API calls if cache is fresh)
python main.py --cache

# Combine flags
python main.py --use-ifta --test --cache
```

### Options

- `--use-ifta`: Use IFTA endpoint instead of the default Trips endpoint
- `--test`: Limit processing to 3 vehicles for testing
- `--cache`: Use cached results instead of making API calls (cache is fresh for each day)
- `--year`: Specify year for the report (default: current year)
- `--to-emails`: Comma-separated list of email addresses to send report to (requires `MAILGUN_API_KEY` in `.env`)

## Samsara Functions Deployment

This script can be deployed to Samsara Functions serverless environment. In serverless mode, reports are generated in-memory and sent as email attachments via Mailgun.

### Required Secrets

Configure these secrets in your Samsara Functions secret store:

1. **`api_token_samsara`** (String)
   - Samsara API token with required scopes:
     - Read Org Information
     - Read Vehicles
     - Read Trips (for trips endpoint) OR Read IFTA (US) (for IFTA endpoint)

2. **`api_token_mailgun`** (String)
   - Mailgun API key for sending emails

3. **`email_config`** (JSON String)
   - Email configuration as a JSON string
   - Copy/paste this value into your secret store:
   ```json
   {"from_email": "Mailgun Sandbox <postmaster@mg.samsara.com>", "subject": "Vehicle Miles Driven Report - {year} ({month})"}
   ```
   
   Note: The `{month}` placeholder will be replaced with the full month name (e.g., "January", "February") when the email is sent.

### Event Variables

Pass these variables in the event object when invoking the function:

| Variable | Type | Default | Description |
|----------|------|---------|-------------|
| `use_ifta` | boolean | `false` | Use IFTA endpoint instead of Trips endpoint |
| `test` | boolean | `false` | Limit processing to 3 vehicles for testing |
| `year` | integer | current year | Year to generate report for |
| `to_emails` | string | **required** | Comma-separated list of recipient email addresses |

### Example Event Object

```json
{
  "use_ifta": false,
  "test": false,
  "year": 2025,
  "to_emails": "recipient1@example.com,recipient2@example.com"
}
```

### Handler

The entry point (handler) for Samsara Functions is:
```
main.main
```

This refers to the `main` function in the `main.py` file.

### Deployment Package

**Important**: Dependencies must be bundled with the deployment package. Samsara Functions does not automatically install from `requirements.txt`.

**Deployment steps:**

1. Install dependencies in a compatible directory:
   ```bash
   # Using pip
   pip install -r requirements.txt -t .
   
   # Or using uv
   uv pip install -r requirements.txt --target .
   ```

2. Create deployment zip (includes installed dependencies):
   ```bash
   zip -r deployment.zip main.py samsara.py *.py -x "*.pyc" "__pycache__/*" ".cache/*" "*.csv" "*.xlsx" ".env" "*.md" ".git/*"
   ```

**Alternative approach** (cleaner, using a temporary directory):
```bash
# Create a clean deployment directory
mkdir -p deploy
cp main.py samsara.py requirements.txt deploy/

# Install dependencies into deploy directory
# Using pip:
pip install -r requirements.txt -t deploy/
# Or using uv:
uv pip install -r requirements.txt --target deploy/

# Create zip from deploy directory
cd deploy && zip -r ../deployment.zip . -x "*.pyc" "__pycache__/*" && cd ..
```

**Files to include:**
- `main.py` - Main script
- `samsara.py` - Samsara Functions helper module
- All dependency packages (installed via pip)

### Notes

- Cache functionality is **disabled** in serverless mode (CLI only)
- Reports are generated in-memory and sent as email attachments
- The script automatically detects serverless vs CLI environment
- Email includes both CSV and Excel attachments with a descriptive body and disclaimer

## Output

The script generates two output files:

1. **`vehicle_miles_report.csv`** - CSV format for data processing
2. **`vehicle_miles_report.xlsx`** - Excel format with formatting and conditional highlighting

Both files contain the same data with the following columns:

- `vehicle_id`: Samsara vehicle ID
- `YYYY-MM`: One column per month (past 6 complete months)
- `projected_annual_miles`: Calculated as `(total miles / months with data) * 12`
- `data_months`: Count of months with data (helps identify vehicles with partial data)

### Excel Formatting Features

- **Bold headers** for easy reading
- **Auto-sized columns** for optimal display
- **Number formatting** with comma separators (e.g., 1,234.56)
- **Conditional highlighting**: Cells in the "Annual Projection Miles" column are highlighted in red if the value is below 2,500 miles

### Example Output

```csv
Device,Group,Annual Projection Miles,Miles to date,Jan,Feb,Mar,Apr,May,Jun,Jul,Aug
CRV,Group A,16800.00,11200.00,1234.56,1456.78,1321.45,1567.89,1423.12,1389.67,1456.78,1321.45
Truck 1,Group B,11200.00,8900.00,890.23,945.67,912.34,978.56,934.12,956.78,890.23,945.67
```

## Data Sources

### Trips Endpoint (Default)

- **Endpoint**: `/v1/fleet/trips`
- **Data**: Sums `distanceMeters` from all trips in each month
- **Conversion**: Meters to miles using factor `1/1609.344`
- **Limitation**: 90-day window per request (handled automatically)

### IFTA Endpoint

- **Endpoint**: `/fleet/reports/ifta/vehicle`
- **Data**: Sums `totalMeters` from all jurisdictions in IFTA reports
- **Conversion**: Meters to miles using factor `0.000621371`
- **Note**: Most recent 72 hours may still be processing

## Caching

When `--cache` is enabled:

- Cache files are stored in `.cache/` directory
- Cache is fresh for each day (resets at midnight UTC)
- Cache files are named: `{endpoint}_{vehicle_id}_{year}_{month}.json`
- Cache includes both successful data and "no data" results
- Skips rate limiting delays when using cached data

## Date Range

The script processes data from the beginning of the calendar year to the current date:

- Default: Current year (January to current month)
- Use `--year` flag to specify a different year
- For past years: Includes all 12 months
- For current year: Includes months up to and including the current month (even if incomplete)
- Months are displayed as abbreviations (Jan, Feb, Mar, etc.) in the reports

## Error Handling

- **Missing Scopes**: Script validates API access and exits with clear error messages if required scopes are missing
- **Rate Limiting**: Automatic retry with exponential backoff (up to 5 retries)
- **API Errors**: Graceful handling with informative error messages
- **Missing Data**: Vehicles with no data for a month show empty cells in CSV

## Project Structure

```
.
├── main.py                 # Main script (CLI and serverless)
├── samsara.py              # Samsara Functions helper module
├── requirements.txt        # Python dependencies
├── pyproject.toml          # Project configuration
├── README.md              # This file
├── CURSOR.md              # Project context for LLMs
├── SERVERLESS_CONFIG.md   # Detailed serverless deployment guide
├── .env                   # API token (not in repo)
├── .cache/                # Cache directory (not in repo, CLI only)
├── vehicle_miles_report.csv  # Generated CSV output (CLI only)
└── vehicle_miles_report.xlsx  # Generated Excel output (CLI only)
```

## Development

### Testing

Use the `--test` flag to limit processing to 3 vehicles:

```bash
python main.py --test
```

### Debug Mode

To see API response structures, set `DEBUG_MODE = True` in `main.py` (line 36).

### Cache Management

- Cache files are automatically created in `.cache/` directory
- Cache expires daily (based on file modification time)
- To clear cache: Delete the `.cache/` directory

## Troubleshooting

### "Missing scope" errors

Ensure your API token has the required scopes:
- For Trips: Read Trips
- For IFTA: Read IFTA (US)

### Empty mileage data

- Check that vehicles have trip/IFTA data for the requested months
- Verify API token has access to the vehicles
- Try running without `--cache` to ensure fresh data

### Rate limiting

The script automatically handles rate limiting with exponential backoff. If you encounter persistent rate limit errors:
- Reduce the number of vehicles processed (use `--test`)
- Use `--cache` to avoid repeated API calls
- Check your API token's rate limits

## License

This project is provided as-is for internal use.

