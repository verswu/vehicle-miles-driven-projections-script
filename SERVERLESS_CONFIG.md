# Samsara Functions Serverless Configuration

## Summary

This script has been migrated to work in both CLI and Samsara Functions serverless environments. It generates vehicle mileage reports and sends them as email attachments via Mailgun.

## Secrets Variables (Required in Secret Store)

Configure these in your Samsara Functions secret store:

### 1. `api_token_samsara`
- **Type**: String
- **Description**: Samsara API token with required scopes:
  - Read Org Information
  - Read Vehicles
  - Read Trips (for trips endpoint) OR Read IFTA (US) (for IFTA endpoint)

### 2. `api_token_mailgun`
- **Type**: String
- **Description**: Mailgun API key for sending emails

### 3. `email_config`
- **Type**: JSON String
- **Description**: Email configuration as a JSON string
- **Value to copy/paste into secret store**:
```json
{"from_email": "Mailgun Sandbox <postmaster@mg.samsara.com>", "subject": "Vehicle Miles Driven Report - {year} ({month})"}
```

Note: The `{month}` placeholder will be replaced with the full month name (e.g., "January", "February") when the email is sent.

## Event Variables (Passed in Event Object)

These are optional parameters that can be included in the event:

| Variable | Type | Default | Description |
|----------|------|---------|-------------|
| `use_ifta` | boolean | `false` | Use IFTA endpoint instead of Trips endpoint |
| `test` | boolean | `false` | Limit processing to 3 vehicles for testing |
| `year` | integer | current year | Year to generate report for |
| `to_emails` | string | **required** | Comma-separated list of recipient email addresses |

## Example Event Object

```json
{
  "use_ifta": false,
  "test": false,
  "year": 2025,
  "to_emails": "recipient1@example.com,recipient2@example.com"
}
```

## CLI Usage (Still Supported)

The script still works via command line:

```bash
# Basic usage (writes to local files)
python main.py

# With email (requires MAILGUN_API_KEY in .env)
python main.py --to-emails "user@example.com"

# All options
python main.py --use-ifta --test --year 2024 --to-emails "user@example.com"
```

### CLI Environment Variables (.env file)
- `SAMSARA_API_TOKEN` - Samsara API token
- `MAILGUN_API_KEY` - Mailgun API key (optional, only needed if using --to-emails)
- `FROM_EMAIL` - Sender email (optional, defaults to Mailgun Sandbox)

## Deployment

### Files to Include
- `main.py` - Main script
- `samsara.py` - Samsara Functions helper module
- `requirements.txt` - Python dependencies

### Handler

The entry point for Samsara Functions is:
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

**Note**: The zip file will be larger because it includes all Python dependencies. This is required for Samsara Functions to work properly.

## Email Configuration

The email includes:
- **Subject**: "Vehicle Miles Driven Report - {year} ({month})" (configurable via email_config, includes month report was run)
- **Body**: Description of report contents and disclaimer
- **Attachments**:
  - `vehicle_miles_report.xlsx` - Excel format with formatting and conditional highlighting

## Notes

- The script automatically detects serverless vs CLI environment
- In serverless mode, reports are generated in-memory and sent as email attachments
- In CLI mode, reports are written to local files (and optionally emailed)
- Cache functionality is disabled in serverless mode (CLI only)
- All API calls include proper error handling and rate limiting

