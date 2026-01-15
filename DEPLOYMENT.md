# Serverless Deployment Guide

## Secrets Variables (Required)

Configure these in your Samsara Functions secret store:

1. **`api_token_samsara`** - Samsara API token
2. **`api_token_mailgun`** - Mailgun API key
3. **`email_config`** - JSON string with email configuration:
   ```json
   {"from_email": "Mailgun Sandbox <postmaster@no-unsubscribe.samsara.com>", "subject": "Vehicle Miles Driven Report - {year}"}
   ```

## Event Variables (Optional)

These can be passed in the event object:

- **`use_ifta`** (boolean, default: false) - Use IFTA endpoint instead of Trips
- **`test`** (boolean, default: false) - Limit to 3 vehicles for testing
- **`cache`** (boolean, default: false) - Use cached results
- **`year`** (integer, default: current year) - Year to generate report for
- **`to_emails`** (string, required) - Comma-separated list of recipient email addresses

## Example Event

```json
{
  "use_ifta": false,
  "test": false,
  "cache": false,
  "year": 2025,
  "to_emails": "recipient1@example.com,recipient2@example.com"
}
```

## Deployment Package

Files to include in deployment zip:
- `main.py`
- `samsara.py`
- `requirements.txt` (dependencies will be installed in serverless environment)

## Zip Command

```bash
zip -r deployment.zip main.py samsara.py requirements.txt -x "*.pyc" "__pycache__/*" ".cache/*" "*.csv" "*.xlsx" ".env"
```

