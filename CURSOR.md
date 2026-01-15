# Project Context: Vehicle Miles Driven Projection Script

## Overview

This project is a Python script that generates CSV reports of vehicle miles driven using the Samsara Fleet Management API. It aggregates mileage data from either the Trips endpoint (default) or IFTA endpoint, processes it across the past 6 complete months, and generates projections.

## Purpose

Generate comprehensive vehicle mileage reports with:
- Monthly breakdowns for the past 6 complete months
- Annual mileage projections
- Data quality indicators (months with data)

## Architecture

### Main Components

1. **API Client** (`make_request()`)
   - Handles HTTP requests with retry logic
   - Exponential backoff for rate limiting (429 errors)
   - Timeout handling (30 seconds)

2. **Validation** (`validate_api_access()`)
   - Tests three required scopes before processing:
     - Read Org Information (`/me`)
     - Read Vehicles (`/fleet/vehicles`)
     - Read Trips (`/v1/fleet/trips`) OR Read IFTA (`/fleet/reports/ifta/vehicle`)

3. **Vehicle Fetching** (`get_all_vehicles()`)
   - Handles pagination with `after` cursor
   - Extracts vehicle IDs from response

4. **Data Fetching**
   - **Trips**: `get_trips_data_for_vehicle()` - Sums `distanceMeters` from trips
   - **IFTA**: `get_ifta_data_for_vehicle()` - Sums `totalMeters` from jurisdictions
   - Both support caching via `--cache` flag

5. **Caching System**
   - Daily cache (fresh until midnight UTC)
   - JSON files in `.cache/` directory
   - Format: `{endpoint}_{vehicle_id}_{year}_{month}.json`
   - Stores both data and "no data" results

6. **CSV Generation** (`generate_csv_report()`)
   - Creates monthly columns (YYYY-MM format)
   - Calculates projected annual miles
   - Tracks data completeness

## Key Design Decisions

### Default to Trips Endpoint
- Trips is the default data source (more real-time)
- IFTA requires `--use-ifta` flag
- Rationale: Trips provides more granular, trip-level data

### Date Range Calculation
- Calendar year basis: Beginning of year to current date (or end of year for past years)
- Default: Current year (January to current month, including partial current month)
- Optional `--year` flag: Specify a different year
- For past years: Includes all 12 months
- For current year: Includes months up to and including current month (even if incomplete)
- Uses UTC timezone for consistency

### Caching Strategy
- Daily freshness (resets at midnight UTC)
- Cache per vehicle/month combination
- Handles both successful data and "no data" cases
- Skips rate limiting delays when using cache

### Annual Projection Calculation
- **Formula**: `miles_to_date + (daily_rate * days_remaining)`
- **daily_rate**: `miles_to_date / day_of_year`
- **More accurate and explainable** than monthly averaging
- **Handles vehicles with irregular usage patterns** better
- **Explainable**: "Vehicle has driven X miles, averaging Y mi/day, so we project Z more miles"
- **Auditable**: Stakeholders can verify actual miles and understand projection logic
- **Extensible**: Easy to swap in different daily rates (e.g., recent 30-day average) for trend-based projections
- For **past years**: Uses `miles_to_date` directly as the annual total (already complete)
- For **current year**: Projects remaining days based on daily rate from year start to today

### Error Handling
- Graceful degradation: Missing data shows as empty cells
- Clear error messages for missing scopes
- Automatic retry for transient failures
- Progress indicators for long-running operations

## API Endpoints Used

### Trips Endpoint (Default)
- **URL**: `GET /v1/fleet/trips`
- **Params**: `vehicleId`, `startMs`, `endMs` (milliseconds UNIX timestamp)
- **Response**: `{trips: [{distanceMeters: int, ...}]}`
- **Limitation**: 90-day window per request (handled by monthly queries)

### IFTA Endpoint
- **URL**: `GET /fleet/reports/ifta/vehicle`
- **Params**: `year`, `month` (name), `vehicleIds`
- **Response**: `{data: {vehicleReports: [{jurisdictions: [{totalMeters: float}]}]}}`
- **Note**: Most recent 72 hours may be processing

### Vehicles Endpoint
- **URL**: `GET /fleet/vehicles`
- **Params**: `limit` (max 512), `after` (pagination cursor)
- **Response**: `{data: [{id: string, ...}], pagination: {endCursor: string}}`

## Data Flow

1. **Validation Phase**
   - Test API access with sample calls
   - Exit early if scopes missing

2. **Vehicle Collection**
   - Fetch all vehicles with pagination
   - Extract vehicle IDs
   - Limit to 3 if `--test` flag

3. **Data Collection** (per vehicle)
   - For each of 6 months:
     - Check cache if `--cache` enabled
     - If cache fresh: use cached value
     - Else: call API, store in cache
   - Aggregate monthly data

4. **Report Generation**
   - Create both CSV and Excel files with monthly columns
   - Calculate projections: `(total / months) * 12`
   - Write to `vehicle_miles_report.csv` and `vehicle_miles_report.xlsx`
   - Excel formatting:
     - Bold headers
     - Auto-sized columns
     - Number formatting with comma separators
     - Red highlight for "Annual Projection Miles" < 2500

## Configuration

### Environment Variables
- `SAMSARA_API_TOKEN`: Required API token

### Constants
- `BASE_URL`: `https://api.samsara.com`
- `OUTPUT_FILE_CSV`: `vehicle_miles_report.csv`
- `OUTPUT_FILE_XLSX`: `vehicle_miles_report.xlsx`
- `CACHE_DIR`: `.cache/`
- `MAX_RETRIES`: 5
- `INITIAL_BACKOFF`: 1 second
- `MAX_BACKOFF`: 60 seconds

### Command Line Flags
- `--use-ifta`: Switch from Trips (default) to IFTA endpoint
- `--test`: Limit to 3 vehicles
- `--cache`: Use cached results (skip API calls if fresh)

## File Structure

```
main.py              # Main script (786 lines)
requirements.txt     # Dependencies: requests, python-dotenv
pyproject.toml       # Project metadata
README.md           # User documentation
CURSOR.md           # This file (LLM context)
.env                # API token (gitignored)
.cache/             # Cache files (gitignored)
vehicle_miles_report.csv  # Output file
```

## Dependencies

- `requests`: HTTP client for API calls
- `python-dotenv`: Load `.env` file
- Standard library: `csv`, `json`, `argparse`, `datetime`, `pathlib`, `typing`

## Common Patterns

### Rate Limiting
```python
if response.status_code == 429:
    backoff_time = min(INITIAL_BACKOFF * (2 ** retry_count), MAX_BACKOFF)
    time.sleep(backoff_time)
    return make_request(..., retry_count + 1)
```

### Cache Check
```python
if use_cache:
    cache_path = get_cache_path(endpoint_type, vehicle_id, year, month)
    if is_cache_fresh(cache_path):
        cached_miles, success = read_from_cache(cache_path)
        if success:
            return cached_miles
```

### Date Range Calculation
```python
# Past 6 complete months (exclude current)
current_month = now.month - 1 if now.month > 1 else 12
# Go back 6 months, handle year rollover
```

## Testing Strategy

- Use `--test` flag to limit to 3 vehicles
- Use `--cache` to test cache functionality
- Test both endpoints: default (Trips) and `--use-ifta`
- Verify CSV output format and calculations

## Known Limitations

1. **90-day window**: Trips endpoint limited to 90 days (handled by monthly queries)
2. **IFTA latency**: Most recent 72 hours may still be processing
3. **Rate limits**: 25 requests/sec (handled with backoff)
4. **Cache freshness**: Based on file modification time (daily reset)

## Output Formats

### CSV Output
- Plain text format for data processing
- Same structure as Excel output
- No formatting applied

### Excel Output
- Formatted spreadsheet with:
  - Bold header row
  - Auto-sized columns (max 50 characters)
  - Number formatting: `#,##0.00` (comma separators, 2 decimal places)
  - Conditional highlighting: Red fill (`FFCCCC`) for "Annual Projection Miles" < 2500
- Uses `openpyxl` library for Excel generation

## Future Enhancements (Potential)

- Configurable date ranges (not just calendar year)
- Additional output formats (JSON)
- Parallel processing for faster execution
- More granular error reporting
- Cache invalidation strategies
- Support for filtering by vehicle tags/attributes

## API Response Structures

### Trips Response
```json
{
  "trips": [
    {
      "startMs": 1752037483039,
      "endMs": 1752037535004,
      "distanceMeters": 100
    }
  ]
}
```

### IFTA Response
```json
{
  "data": {
    "vehicleReports": [
      {
        "vehicle": {"id": "281474982949603", "name": "CRV"},
        "jurisdictions": [
          {
            "jurisdiction": "WA",
            "totalMeters": 306903.13338483125,
            "taxableMeters": 306903.13338483125
          }
        ]
      }
    ],
    "year": 2025,
    "month": "March"
  }
}
```

## Conversion Factors

- **Trips**: `meters / 1609.344 = miles`
- **IFTA**: `meters * 0.000621371 = miles`

## Error Scenarios Handled

1. Missing API token → Clear error message
2. Missing scopes → Validation fails with specific scope name
3. Rate limiting → Automatic retry with backoff
4. Network errors → Retry with backoff
5. Empty data → Handled gracefully (empty CSV cells)
6. Cache errors → Falls back to API call

## Code Style

- Type hints throughout
- Docstrings for all functions
- Clear variable names
- Consistent error handling
- Progress indicators for user feedback

