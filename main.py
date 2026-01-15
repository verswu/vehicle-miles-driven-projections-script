#!/usr/bin/env python3
"""
Vehicle Miles Driven Projection Script

Generates a CSV report of vehicle miles driven using the Samsara API.
"""

import os
import sys
import csv
import time
import argparse
import json
from datetime import datetime, timedelta, timezone
from calendar import month_name
from pathlib import Path
from typing import Dict, List, Optional, Tuple, Any
from io import BytesIO, StringIO
import requests

# Import openpyxl conditionally (may not be available in all environments)
try:
    from openpyxl import Workbook
    from openpyxl.styles import PatternFill, Font
    OPENPYXL_AVAILABLE = True
except ImportError:
    OPENPYXL_AVAILABLE = False
    # Create dummy classes to avoid errors if openpyxl is not available
    Workbook = None
    PatternFill = None
    Font = None

# Import samsara module for serverless environment
try:
    import samsara
except ImportError:
    # If not available, we're in CLI mode
    samsara = None

# Month name to number mapping
MONTH_NAME_TO_NUM = {name: i for i, name in enumerate(month_name) if i > 0}


# Load environment variables (only in CLI mode)
if os.environ.get("AWS_EXECUTION_ENV", "") == "":
    try:
        from dotenv import load_dotenv
        load_dotenv()
    except ImportError:
        # dotenv not available, skip loading .env file
        pass

BASE_URL = "https://api.samsara.com"
OUTPUT_FILE_CSV = "vehicle_miles_report.csv"
OUTPUT_FILE_XLSX = "vehicle_miles_report.xlsx"
CACHE_DIR = Path(".cache")

# Rate limiting constants
MAX_RETRIES = 5
INITIAL_BACKOFF = 1  # seconds
MAX_BACKOFF = 60  # seconds

# Debug flag - set to True to see API response structure
DEBUG_MODE = False


def get_headers(api_token: str) -> Dict[str, str]:
    """Get headers for API requests."""
    if not api_token:
        raise ValueError("API token not found")
    return {
        "Authorization": f"Bearer {api_token}",
        "Content-Type": "application/json",
    }


def make_request(
    method: str,
    endpoint: str,
    api_token: str,
    params: Optional[Dict] = None,
    retry_count: int = 0,
) -> requests.Response:
    """
    Make an API request with retry logic for rate limiting.
    
    Args:
        method: HTTP method (GET, POST, etc.)
        endpoint: API endpoint path
        params: Query parameters
        retry_count: Current retry attempt number
        
    Returns:
        Response object
        
    Raises:
        requests.exceptions.RequestException: If request fails after all retries
    """
    url = f"{BASE_URL}{endpoint}"
    headers = get_headers(api_token)
    
    try:
        response = requests.request(method, url, headers=headers, params=params, timeout=30)
        
        # Handle rate limiting (429 Too Many Requests)
        if response.status_code == 429:
            if retry_count < MAX_RETRIES:
                # Exponential backoff with jitter
                backoff_time = min(
                    INITIAL_BACKOFF * (2 ** retry_count),
                    MAX_BACKOFF
                )
                # Add jitter (random 0-1 second)
                import random
                backoff_time += random.uniform(0, 1)
                
                print(f"Rate limited. Retrying in {backoff_time:.2f} seconds...")
                time.sleep(backoff_time)
                return make_request(method, endpoint, api_token, params, retry_count + 1)
            else:
                response.raise_for_status()
        
        # Handle other HTTP errors
        if response.status_code >= 400:
            response.raise_for_status()
            
        return response
        
    except requests.exceptions.RequestException as e:
        if retry_count < MAX_RETRIES:
            backoff_time = min(
                INITIAL_BACKOFF * (2 ** retry_count),
                MAX_BACKOFF
            )
            print(f"Request failed: {e}. Retrying in {backoff_time:.2f} seconds...")
            time.sleep(backoff_time)
            return make_request(method, endpoint, api_token, params, retry_count + 1)
        else:
            raise


def validate_api_access(api_token: str, use_trips: bool = False) -> None:
    """
    Step 1: Validate API access by testing required scopes.
    Exits with error message if any scope is missing.
    
    Args:
        api_token: Samsara API token
        use_trips: If True, validate trips endpoint instead of IFTA
    """
    print("Step 1: Validating API access...")
    
    # Test 1: GET /me - verify org access
    print("  Testing org access (GET /me)...")
    try:
        response = make_request("GET", "/me", api_token)
        print("  ✓ Org access verified")
    except requests.exceptions.HTTPError as e:
        if e.response.status_code == 401:
            print("  ✗ ERROR: Missing 'Read Org Information' scope")
            sys.exit(1)
        else:
            print(f"  ✗ ERROR: Failed to verify org access: {e}")
            sys.exit(1)
    except Exception as e:
        print(f"  ✗ ERROR: Failed to verify org access: {e}")
        sys.exit(1)
    
    # Test 2: GET /fleet/vehicles - verify vehicle read access
    print("  Testing vehicle read access (GET /fleet/vehicles)...")
    try:
        response = make_request("GET", "/fleet/vehicles", api_token, params={"limit": 1})
        print("  ✓ Vehicle read access verified")
    except requests.exceptions.HTTPError as e:
        if e.response.status_code == 401:
            print("  ✗ ERROR: Missing 'Read Vehicles' scope")
            sys.exit(1)
        else:
            print(f"  ✗ ERROR: Failed to verify vehicle read access: {e}")
            sys.exit(1)
    except Exception as e:
        print(f"  ✗ ERROR: Failed to verify vehicle read access: {e}")
        sys.exit(1)
    
    # Test 3: Validate data source endpoint
    if use_trips:
        print("  Testing trips access (GET /v1/fleet/trips)...")
        try:
            # Get a sample vehicle ID first (we'll use the first vehicle from the list)
            vehicles_response = make_request("GET", "/fleet/vehicles", api_token, params={"limit": 1})
            vehicles_data = vehicles_response.json()
            vehicles = vehicles_data.get("data", [])
            
            if vehicles:
                test_vehicle_id = vehicles[0].get("id")
                # Use last month for testing
                now = datetime.now()
                test_year = now.year
                test_month = now.month - 1 if now.month > 1 else 12
                if test_month == 12:
                    test_year -= 1
                
                start_dt = datetime(test_year, test_month, 1, 0, 0, 0, tzinfo=timezone.utc)
                if test_month == 12:
                    end_dt = datetime(test_year + 1, 1, 1, 0, 0, 0, tzinfo=timezone.utc) - timedelta(seconds=1)
                else:
                    end_dt = datetime(test_year, test_month + 1, 1, 0, 0, 0, tzinfo=timezone.utc) - timedelta(seconds=1)
                
                start_ms = int(start_dt.timestamp() * 1000)
                end_ms = int(end_dt.timestamp() * 1000)
                
                response = make_request(
                    "GET",
                    "/v1/fleet/trips",
                    api_token,
                    params={"vehicleId": test_vehicle_id, "startMs": start_ms, "endMs": end_ms}
                )
                print("  ✓ Trips access verified")
            else:
                print("  ⚠ Warning: No vehicles found to test trips endpoint")
        except requests.exceptions.HTTPError as e:
            if e.response.status_code == 401:
                print("  ✗ ERROR: Missing 'Read Trips' scope")
                sys.exit(1)
            else:
                print(f"  ✗ ERROR: Failed to verify trips access: {e}")
                sys.exit(1)
        except Exception as e:
            print(f"  ✗ ERROR: Failed to verify trips access: {e}")
            sys.exit(1)
    else:
        # Test 3: GET /fleet/reports/ifta/vehicle - verify IFTA access
        print("  Testing IFTA access (GET /fleet/reports/ifta/vehicle)...")
        try:
            # Get current date to calculate a valid test month
            now = datetime.now()
            # Use last month to ensure complete data
            test_year = now.year
            test_month = now.month - 1 if now.month > 1 else 12
            if test_month == 12:
                test_year -= 1
            
            month_name_str = month_name[test_month]
            response = make_request(
                "GET",
                "/fleet/reports/ifta/vehicle",
                api_token,
                params={"year": test_year, "month": month_name_str}
            )
            print("  ✓ IFTA access verified")
        except requests.exceptions.HTTPError as e:
            if e.response.status_code == 401:
                print("  ✗ ERROR: Missing 'Read IFTA (US)' scope")
                sys.exit(1)
            else:
                print(f"  ✗ ERROR: Failed to verify IFTA access: {e}")
                sys.exit(1)
        except Exception as e:
            print(f"  ✗ ERROR: Failed to verify IFTA access: {e}")
            sys.exit(1)
    
    print("  All API scopes validated successfully!\n")


def get_all_vehicles(api_token: str) -> List[Dict]:
    """
    Step 2: Get all vehicles with pagination support.
    
    Args:
        api_token: Samsara API token
    
    Returns:
        List of vehicle dictionaries with id, name, and tags
    """
    print("Step 2: Fetching all vehicles...")
    vehicles_data = []
    after = None
    page = 1
    
    while True:
        params = {"limit": 512}
        if after:
            params["after"] = after
        
        try:
            response = make_request("GET", "/fleet/vehicles", api_token, params=params)
            data = response.json()
            
            # Extract vehicle data
            vehicles = data.get("data", [])
            for vehicle in vehicles:
                vehicle_id = vehicle.get("id")
                if vehicle_id:
                    vehicle_name = vehicle.get("name", "")
                    # Extract tags - tags is a list of objects with name property
                    tags = vehicle.get("tags", [])
                    tag_names = []
                    if isinstance(tags, list):
                        for tag in tags:
                            if isinstance(tag, dict):
                                tag_name = tag.get("name")
                                if tag_name:
                                    tag_names.append(tag_name)
                    # Use first tag name, or empty string if no tags
                    group = tag_names[0] if tag_names else ""
                    
                    vehicles_data.append({
                        "id": vehicle_id,
                        "name": vehicle_name,
                        "group": group
                    })
            
            print(f"  Page {page}: Retrieved {len(vehicles)} vehicles (Total: {len(vehicles_data)})")
            
            # Check for pagination
            pagination = data.get("pagination", {})
            after = pagination.get("endCursor")
            
            if not after:
                break
            
            page += 1
            
        except Exception as e:
            print(f"  ✗ ERROR: Failed to fetch vehicles: {e}")
            raise
    
    print(f"  ✓ Retrieved {len(vehicles_data)} total vehicles\n")
    return vehicles_data


def get_cache_path(endpoint_type: str, vehicle_id: str, year: int, month) -> Path:
    """
    Get the cache file path for a specific vehicle/month combination.
    
    Args:
        endpoint_type: "ifta" or "trips"
        vehicle_id: Vehicle ID
        year: Year
        month: Month identifier (name string for IFTA, int for trips)
        
    Returns:
        Path to cache file
    """
    # Create cache directory if it doesn't exist
    CACHE_DIR.mkdir(exist_ok=True)
    
    # Create a safe filename from the parameters
    if endpoint_type == "ifta":
        # IFTA uses month name (string)
        cache_key = f"{endpoint_type}_{vehicle_id}_{year}_{month}.json"
    else:  # trips
        # Trips uses month number (int)
        cache_key = f"{endpoint_type}_{vehicle_id}_{year}_{month:02d}.json"
    
    return CACHE_DIR / cache_key


def is_cache_fresh(cache_path: Path) -> bool:
    """
    Check if cache file exists and is fresh (created today).
    
    Args:
        cache_path: Path to cache file
        
    Returns:
        True if cache exists and is fresh, False otherwise
    """
    if not cache_path.exists():
        if DEBUG_MODE:
            print(f"    Cache file does not exist: {cache_path}")
        return False
    
    try:
        # Check if cache was created today
        cache_mtime = datetime.fromtimestamp(cache_path.stat().st_mtime, tz=timezone.utc)
        today_start = datetime.now(timezone.utc).replace(hour=0, minute=0, second=0, microsecond=0)
        
        # Cache is fresh if it was modified today (at or after midnight UTC)
        is_fresh = cache_mtime >= today_start
        
        if DEBUG_MODE:
            print(f"    Cache check: {cache_path.name}")
            print(f"      mtime: {cache_mtime}")
            print(f"      today_start: {today_start}")
            print(f"      is_fresh: {is_fresh}")
        
        return is_fresh
    except (OSError, ValueError) as e:
        # If we can't read the file, consider it not fresh
        if DEBUG_MODE:
            print(f"    Cache check failed: {cache_path.name} - {e}")
        return False


def read_from_cache(cache_path: Path) -> Tuple[Optional[float], bool]:
    """
    Read mileage data from cache file.
    
    Args:
        cache_path: Path to cache file
        
    Returns:
        Tuple of (miles value, success). Returns (None, False) if cache read failed.
        Returns (None, True) if cache exists but miles is None (no data for that month).
        Returns (float, True) if cache exists and has miles value.
    """
    try:
        with open(cache_path, "r") as f:
            cache_data = json.load(f)
            miles = cache_data.get("miles")
            return (miles, True)  # Successfully read, even if miles is None
    except (FileNotFoundError, json.JSONDecodeError, KeyError):
        return (None, False)  # Failed to read cache


def write_to_cache(cache_path: Path, miles: Optional[float]) -> None:
    """
    Write mileage data to cache file.
    
    Args:
        cache_path: Path to cache file
        miles: Miles value to cache
    """
    try:
        cache_data = {
            "miles": miles,
            "cached_at": datetime.now(timezone.utc).isoformat()
        }
        
        # Ensure parent directory exists
        cache_path.parent.mkdir(parents=True, exist_ok=True)
        
        with open(cache_path, "w") as f:
            json.dump(cache_data, f, indent=2)
        
        if DEBUG_MODE:
            print(f"    Cache WRITTEN: {cache_path.name} = {miles}")
    except Exception as e:
        if DEBUG_MODE:
            print(f"    Cache WRITE FAILED: {cache_path.name} - {e}")


def get_calendar_year_months(year: int) -> List[Tuple[int, int]]:
    """
    Get all months from beginning of calendar year to current month (inclusive).
    
    Args:
        year: Year to get months for
    
    Returns:
        List of (year, month_number) tuples, oldest first (Jan=1, Feb=2, etc.)
    """
    now = datetime.now(timezone.utc)
    current_year = now.year
    current_month = now.month
    
    months = []
    
    if year == current_year:
        # Current year - only include months up to current month
        for month_num in range(1, current_month + 1):
            months.append((year, month_num))
    else:
        # Past year - include all 12 months
        for month_num in range(1, 13):
            months.append((year, month_num))
    
    return months


def get_year_start_to_today_range(year: int) -> Tuple[datetime, datetime]:
    """
    Get date range from beginning of calendar year to current date/time.
    For past years, use end of year instead of today.
    
    Args:
        year: Year to get range for
    
    Returns:
        Tuple of (start_datetime, end_datetime) in UTC
    """
    now = datetime.now(timezone.utc)
    year_start = datetime(year, 1, 1, 0, 0, 0, tzinfo=timezone.utc)
    
    if year == now.year:
        # Current year - use today
        year_end = now
    else:
        # Past year - use end of year
        year_end = datetime(year, 12, 31, 23, 59, 59, tzinfo=timezone.utc)
    
    return (year_start, year_end)


def get_ifta_data_for_vehicle(vehicle_id: str, year: int, month: str, api_token: str, use_cache: bool = False) -> Optional[float]:
    """
    Get IFTA miles data for a specific vehicle and month.
    
    Args:
        vehicle_id: Vehicle ID
        year: Year
        month: Month name (e.g., "January")
        use_cache: If True, check cache first and write results to cache
        
    Returns:
        Total miles driven, or None if no data
    """
    # Check cache if enabled
    if use_cache:
        cache_path = get_cache_path("ifta", vehicle_id, year, month)
        if is_cache_fresh(cache_path):
            cached_miles, success = read_from_cache(cache_path)
            if success:
                if DEBUG_MODE:
                    print(f"    Cache HIT: {cache_path.name}")
                return cached_miles  # Return cached value (could be None or a float)
            elif DEBUG_MODE:
                print(f"    Cache MISS (read failed): {cache_path.name}")
        elif DEBUG_MODE:
            print(f"    Cache MISS (not fresh or doesn't exist): {cache_path.name}")
    
    params = {
        "year": year,
        "month": month,
        "vehicleIds": vehicle_id,
    }
    
    try:
        response = make_request("GET", "/fleet/reports/ifta/vehicle", api_token, params=params)
        data = response.json()
        
        # Debug: Print response structure for first call
        if DEBUG_MODE:
            import json
            print(f"    DEBUG: Response structure for {vehicle_id}, {month} {year}:")
            print(json.dumps(data, indent=2))
        
        # Extract miles from response
        # Response structure: data.vehicleReports[].jurisdictions[].totalMeters
        # Need to convert meters to miles (1 meter = 0.000621371 miles)
        METERS_TO_MILES = 0.000621371
        
        response_data = data.get("data", {})
        vehicle_reports = response_data.get("vehicleReports", [])
        
        total_meters = 0.0
        
        for vehicle_report in vehicle_reports:
            # Check if this is the vehicle we're looking for
            vehicle_info = vehicle_report.get("vehicle", {})
            report_vehicle_id = vehicle_info.get("id")
            
            # If we filtered by vehicleId, all reports should be for that vehicle
            # But we'll still check to be safe
            if report_vehicle_id and report_vehicle_id != vehicle_id:
                continue
            
            # Sum up totalMeters from all jurisdictions
            jurisdictions = vehicle_report.get("jurisdictions", [])
            for jurisdiction in jurisdictions:
                if isinstance(jurisdiction, dict):
                    meters = jurisdiction.get("totalMeters")
                    if isinstance(meters, (int, float)) and meters > 0:
                        total_meters += float(meters)
        
        # Convert meters to miles
        total_miles = total_meters * METERS_TO_MILES if total_meters > 0 else 0.0
        
        result = total_miles if total_miles > 0 else None
        
        # Write to cache if enabled
        if use_cache:
            cache_path = get_cache_path("ifta", vehicle_id, year, month)
            write_to_cache(cache_path, result)
        
        return result
        
    except Exception as e:
        print(f"    Warning: Failed to get IFTA data for vehicle {vehicle_id}, {month} {year}: {e}")
        return None


def get_ifta_data_for_all_months(vehicle_id: str, months: List[Tuple[int, int]], api_token: str, use_cache: bool = False) -> Dict[int, Optional[float]]:
    """
    Get IFTA data for a vehicle across all specified months.
    
    Args:
        vehicle_id: Vehicle ID
        months: List of (year, month_number) tuples where month_number is 1-12
        api_token: Samsara API token
        use_cache: If True, use cache for API calls
        
    Returns:
        Dictionary mapping month_number (1-12) to miles (or None)
    """
    monthly_data = {}
    
    for year, month_num in months:
        month_name_str = month_name[month_num]
        miles = get_ifta_data_for_vehicle(vehicle_id, year, month_name_str, api_token, use_cache=use_cache)
        monthly_data[month_num] = miles
        
        # Small delay to avoid hitting rate limits (only if not using cache)
        if not use_cache:
            time.sleep(0.05)
    
    return monthly_data


def get_trips_data_for_date_range(vehicle_id: str, start_dt: datetime, end_dt: datetime, api_token: str, use_cache: bool = False) -> Optional[float]:
    """
    Get trips mileage data for a specific vehicle and date range.
    Handles 90-day limitation by chunking large date ranges.
    
    Args:
        vehicle_id: Vehicle ID
        start_dt: Start datetime (UTC)
        end_dt: End datetime (UTC)
        use_cache: If True, check cache first and write results to cache
        
    Returns:
        Total miles driven, or None if no data
    """
    # Calculate total days in range
    total_days = (end_dt - start_dt).days + 1  # +1 to include both start and end days
    
    # If range is 90 days or less, make single request
    if total_days <= 90:
        return _get_trips_data_single_request(vehicle_id, start_dt, end_dt, api_token)
    
    # Otherwise, chunk into 90-day windows
    total_miles = 0.0
    current_start = start_dt
    
    while current_start < end_dt:
        # Calculate end of this 90-day window
        window_end = current_start + timedelta(days=89)  # 90 days total (0-89 = 90 days)
        
        # Don't exceed the requested end date
        if window_end > end_dt:
            window_end = end_dt
        
        # Get data for this window
        window_miles = _get_trips_data_single_request(vehicle_id, current_start, window_end, api_token)
        
        if window_miles is not None:
            total_miles += window_miles
        
        # Move to next window (start of next day after window_end)
        current_start = window_end + timedelta(seconds=1)
        
        # Small delay between requests to avoid rate limiting
        if not use_cache:
            time.sleep(0.05)
    
    return total_miles if total_miles > 0 else None


def _get_trips_data_single_request(vehicle_id: str, start_dt: datetime, end_dt: datetime, api_token: str) -> Optional[float]:
    """
    Make a single trips API request for a date range (must be <= 90 days).
    
    Args:
        vehicle_id: Vehicle ID
        start_dt: Start datetime (UTC)
        end_dt: End datetime (UTC)
        
    Returns:
        Total miles driven, or None if no data
    """
    # Convert to milliseconds (UNIX timestamp * 1000)
    start_ms = int(start_dt.timestamp() * 1000)
    end_ms = int(end_dt.timestamp() * 1000)
    
    params = {
        "vehicleId": vehicle_id,
        "startMs": start_ms,
        "endMs": end_ms,
    }
    
    try:
        response = make_request("GET", "/v1/fleet/trips", api_token, params=params)
        data = response.json()
        
        # Extract trips from response
        trips = data.get("trips", [])
        
        if not isinstance(trips, list):
            trips = []
        
        # Sum distanceMeters from all trips
        total_meters = 0.0
        for trip in trips:
            if isinstance(trip, dict):
                distance_meters = trip.get("distanceMeters")
                if isinstance(distance_meters, (int, float)) and distance_meters > 0:
                    total_meters += float(distance_meters)
        
        # Convert meters to miles: total_meters / 1609.344
        METERS_TO_MILES = 1.0 / 1609.344
        total_miles = total_meters * METERS_TO_MILES
        
        return total_miles  # Return 0.0 for empty trips array
        
    except Exception as e:
        print(f"    Warning: Failed to get trips data for vehicle {vehicle_id}: {e}")
        return None


def get_trips_data_for_vehicle(vehicle_id: str, year: int, month: int, api_token: str, use_cache: bool = False) -> Optional[float]:
    """
    Get trips mileage data for a specific vehicle and month.
    
    Args:
        vehicle_id: Vehicle ID
        year: Year
        month: Month number (1-12)
        use_cache: If True, check cache first and write results to cache
        
    Returns:
        Total miles driven, or None if no data
    """
    # Check cache if enabled
    if use_cache:
        cache_path = get_cache_path("trips", vehicle_id, year, month)
        if is_cache_fresh(cache_path):
            cached_miles, success = read_from_cache(cache_path)
            if success:
                if DEBUG_MODE:
                    print(f"    Cache HIT: {cache_path.name}")
                return cached_miles  # Return cached value (could be None or a float)
            elif DEBUG_MODE:
                print(f"    Cache MISS (read failed): {cache_path.name}")
        elif DEBUG_MODE:
            print(f"    Cache MISS (not fresh or doesn't exist): {cache_path.name}")
    
    # Calculate start and end timestamps for the month
    # Start: First day of month at 00:00:00 UTC
    start_dt = datetime(year, month, 1, 0, 0, 0, tzinfo=timezone.utc)
    
    # End: Last day of month at 23:59:59 UTC, or today if current month
    now = datetime.now(timezone.utc)
    if year == now.year and month == now.month:
        # Current month - use today
        end_dt = now
    else:
        # Past month - use last day of month
        if month == 12:
            end_dt = datetime(year + 1, 1, 1, 0, 0, 0, tzinfo=timezone.utc) - timedelta(seconds=1)
        else:
            end_dt = datetime(year, month + 1, 1, 0, 0, 0, tzinfo=timezone.utc) - timedelta(seconds=1)
    
    try:
        result = get_trips_data_for_date_range(vehicle_id, start_dt, end_dt, api_token, use_cache=False)
        
        # Write to cache if enabled
        if use_cache:
            cache_path = get_cache_path("trips", vehicle_id, year, month)
            write_to_cache(cache_path, result)
        
        return result
        
    except Exception as e:
        print(f"    Warning: Failed to get trips data for vehicle {vehicle_id}, {month}/{year}: {e}")
        return None


def get_trips_data_for_all_months(vehicle_id: str, months: List[Tuple[int, int]], api_token: str, use_cache: bool = False) -> Dict[int, Optional[float]]:
    """
    Get trips data for a vehicle across all specified months.
    
    Args:
        vehicle_id: Vehicle ID
        months: List of (year, month_number) tuples where month_number is 1-12
        api_token: Samsara API token
        use_cache: If True, use cache for API calls
        
    Returns:
        Dictionary mapping month_number (1-12) to miles (or None)
    """
    monthly_data = {}
    
    for year, month_num in months:
        miles = get_trips_data_for_vehicle(vehicle_id, year, month_num, api_token, use_cache=use_cache)
        monthly_data[month_num] = miles
        
        # Small delay to avoid hitting rate limits (only if not using cache)
        if not use_cache:
            time.sleep(0.05)
    
    return monthly_data


def generate_reports(
    vehicles_info: List[Dict],
    vehicle_data: Dict[str, Dict[int, Optional[float]]],
    miles_to_date: Dict[str, Optional[float]],
    months: List[Tuple[int, int]],
    report_year: int,
    output_to_files: bool = False
) -> Tuple[BytesIO, BytesIO]:
    """
    Step 4: Generate both CSV and Excel reports with new structure.
    
    Args:
        vehicles_info: List of vehicle dicts with id, name, group
        vehicle_data: Dictionary mapping vehicle_id to monthly data (month_num -> miles)
        miles_to_date: Dictionary mapping vehicle_id to miles from year start to today
        months: List of (year, month_number) tuples
        report_year: Year for the report (used for projection calculations)
        output_to_files: If True, also write to files (for CLI mode)
    
    Returns:
        Tuple of (csv_bytesio, xlsx_bytesio) - in-memory file objects
    """
    print("Step 4: Generating reports...")
    
    # Month abbreviations for column headers
    month_abbrevs = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
    
    # Create month column headers (only up to current month)
    month_columns = []
    for year, month_num in months:
        month_columns.append(month_abbrevs[month_num - 1])
    
    fieldnames = ["Device", "Group", "Annual Projection Miles", "Miles to date"] + month_columns
    
    # Prepare data rows
    rows_data = []
    for vehicle_info in vehicles_info:
        vehicle_id = vehicle_info["id"]
        vehicle_name = vehicle_info["name"]
        group = vehicle_info["group"]
        
        # Get monthly data for this vehicle
        monthly_data = vehicle_data.get(vehicle_id, {})
        miles_to_date_value = miles_to_date.get(vehicle_id, None)
        
        # Add monthly data
        total_miles = 0.0
        months_with_data = 0
        monthly_values = []
        
        for month_col in month_columns:
            # Find the month number for this column
            month_num = month_abbrevs.index(month_col) + 1
            miles = monthly_data.get(month_num)
            if miles is not None:
                monthly_values.append(round(miles, 2) if miles > 0 else "")
                if miles > 0:
                    total_miles += miles
                    months_with_data += 1
            else:
                monthly_values.append("")
        
        # Calculate projected annual miles using time-elapsed annualization
        # Formula: miles_to_date + (daily_rate * days_remaining)
        today = datetime.now(timezone.utc)
        current_year = today.year
        
        if report_year == current_year:
            # Current year: use actual day of year and calculate remaining days
            day_of_year = today.timetuple().tm_yday
            
            # Calculate days in year (handle leap years)
            days_in_year = 366 if (report_year % 4 == 0 and (report_year % 100 != 0 or report_year % 400 == 0)) else 365
            days_remaining = days_in_year - day_of_year
            
            # Project: actual miles + (daily rate * days remaining)
            if miles_to_date_value is not None and miles_to_date_value > 0 and day_of_year > 0:
                daily_rate = miles_to_date_value / day_of_year
                projected_remaining = daily_rate * days_remaining
                projected_annual = miles_to_date_value + projected_remaining
                projected_annual = round(projected_annual, 2)
            else:
                projected_annual = None
        else:
            # Past year: miles_to_date already represents the full year
            # Use it directly as the annual total
            if miles_to_date_value is not None and miles_to_date_value > 0:
                projected_annual = round(miles_to_date_value, 2)
            else:
                projected_annual = None
        
        # Format miles to date
        if miles_to_date_value is not None:
            miles_to_date_formatted = round(miles_to_date_value, 2) if miles_to_date_value > 0 else ""
        else:
            miles_to_date_formatted = ""
        
        rows_data.append({
            "device": vehicle_name,
            "group": group,
            "projected_annual": projected_annual,
            "miles_to_date": miles_to_date_formatted,
            "monthly_values": monthly_values
        })
    
    # Sort by Annual Projection Miles (smallest to largest)
    # Replace None with 0.00 for sorting purposes
    def get_sort_key(row):
        proj = row["projected_annual"]
        # Use 0.00 if None or empty, otherwise use the value
        return 0.00 if (proj is None or proj == "") else proj
    
    rows_data.sort(key=get_sort_key)
    
    # Replace None values with 0.00 in the data
    for row_data in rows_data:
        if row_data["projected_annual"] is None:
            row_data["projected_annual"] = 0.00
        if row_data["miles_to_date"] == "":
            row_data["miles_to_date"] = 0.00
        # Replace empty strings in monthly values with 0.00
        for i, val in enumerate(row_data["monthly_values"]):
            if val == "":
                row_data["monthly_values"][i] = 0.00
    
    # === CSV Output (in-memory) ===
    csv_buffer = StringIO()
    writer = csv.DictWriter(csv_buffer, fieldnames=fieldnames)
    writer.writeheader()
    
    for row_data in rows_data:
        row = {
            "Device": row_data["device"],
            "Group": row_data["group"],
            "Annual Projection Miles": row_data["projected_annual"] if row_data["projected_annual"] is not None else 0.00,
            "Miles to date": row_data["miles_to_date"] if row_data["miles_to_date"] != "" else 0.00
        }
        # Add monthly values
        for i, month_col in enumerate(month_columns):
            val = row_data["monthly_values"][i]
            row[month_col] = val if val != "" else 0.00
        writer.writerow(row)
    
    # Convert StringIO to BytesIO for email attachment
    csv_bytes = csv_buffer.getvalue().encode('utf-8')
    csv_bytesio = BytesIO(csv_bytes)
    csv_bytesio.seek(0)  # Reset to beginning
    
    # Also write to file if in CLI mode
    if output_to_files:
        with open(OUTPUT_FILE_CSV, "w", newline="") as csvfile:
            csvfile.write(csv_buffer.getvalue())
        print(f"  ✓ CSV report generated: {OUTPUT_FILE_CSV}")
    else:
        print(f"  ✓ CSV report generated (in-memory)")
    
    # === Excel Output ===
    if not OPENPYXL_AVAILABLE:
        raise ImportError(
            "openpyxl is required for Excel generation but is not available. "
            "Please ensure openpyxl is installed and included in the deployment package."
        )
    
    wb = Workbook()
    ws = wb.active
    ws.title = "Vehicle Miles Report"
    
    # Define styles
    red_fill = PatternFill(start_color="FFCCCC", end_color="FFCCCC", fill_type="solid")
    bold_font = Font(bold=True)
    
    # Write header row with bold
    ws.append(fieldnames)
    for cell in ws[1]:
        cell.font = bold_font
    
    # Find the column index for "Annual Projection Miles"
    proj_col_idx = fieldnames.index("Annual Projection Miles") + 1  # Excel is 1-indexed
    
    # Write data rows (already sorted)
    for row_data in rows_data:
        # Ensure values are properly formatted (None replaced with 0.00)
        projected_val = row_data["projected_annual"] if row_data["projected_annual"] is not None else 0.00
        miles_to_date_val = row_data["miles_to_date"] if row_data["miles_to_date"] != "" else 0.00
        
        row = [
            row_data["device"],
            row_data["group"],
            projected_val,
            miles_to_date_val
        ] + row_data["monthly_values"]
        
        ws.append(row)
        
        # Apply red fill if projection < 2500
        current_row = ws.max_row
        if projected_val < 2500:
            ws.cell(row=current_row, column=proj_col_idx).fill = red_fill
    
    # Auto-size columns for readability
    for column in ws.columns:
        max_length = 0
        column_letter = column[0].column_letter
        for cell in column:
            try:
                if len(str(cell.value)) > max_length:
                    max_length = len(str(cell.value))
            except:
                pass
        adjusted_width = min(max_length + 2, 50)  # Cap at 50 characters
        ws.column_dimensions[column_letter].width = adjusted_width
    
    # Format number columns (Annual Projection Miles, Miles to date, monthly columns)
    # Apply number formatting to numeric columns
    for row_idx in range(2, ws.max_row + 1):  # Skip header row
        # Annual Projection Miles
        proj_cell = ws.cell(row=row_idx, column=proj_col_idx)
        if proj_cell.value and proj_cell.value != "":
            proj_cell.number_format = "#,##0.00"
        
        # Miles to date
        miles_to_date_col = fieldnames.index("Miles to date") + 1
        miles_cell = ws.cell(row=row_idx, column=miles_to_date_col)
        if miles_cell.value and miles_cell.value != "":
            miles_cell.number_format = "#,##0.00"
        
        # Monthly columns
        for i, month_col in enumerate(month_columns):
            col_idx = fieldnames.index(month_col) + 1
            cell = ws.cell(row=row_idx, column=col_idx)
            if cell.value and cell.value != "":
                cell.number_format = "#,##0.00"
    
    # Save to BytesIO for email attachment
    xlsx_bytesio = BytesIO()
    wb.save(xlsx_bytesio)
    xlsx_bytesio.seek(0)  # Reset to beginning
    
    # Also save to file if in CLI mode
    if output_to_files:
        wb.save(OUTPUT_FILE_XLSX)
        print(f"  ✓ Excel report generated: {OUTPUT_FILE_XLSX}\n")
    else:
        print(f"  ✓ Excel report generated (in-memory)\n")
    
    return csv_bytesio, xlsx_bytesio


def send_email_with_attachments(
    mailgun_api_key: str,
    to_emails: str,
    from_email: str,
    subject: str,
    xlsx_bytesio: BytesIO,
    report_year: int,
    data_source: str
) -> None:
    """
    Send email with Excel attachment using Mailgun API.
    
    Args:
        mailgun_api_key: Mailgun API key
        to_emails: Comma-separated list of recipient email addresses
        from_email: Sender email address
        subject: Email subject line
        xlsx_bytesio: BytesIO object containing Excel data
        report_year: Year of the report
        data_source: Data source used (Trips or IFTA)
    """
    print("Step 5: Sending email with report attachment...")
    
    # Get current month name for email body
    now = datetime.now(timezone.utc)
    month_name_str = now.strftime('%B')
    
    # Email body
    body = f"""This email contains the Vehicle Miles Driven Projection Report for {report_year}.

The report includes:
- Monthly mileage breakdown for each vehicle
- Annual projection calculations
- Miles to date (year-to-date)
- Data sorted by Annual Projection Miles (smallest to largest)

Data Source: {data_source} endpoint
Report Year: {report_year}
Generated: {now.strftime('%Y-%m-%d %H:%M:%S UTC')}

The Excel report is attached:
- vehicle_miles_report.xlsx - Excel format with formatting and conditional highlighting (red for projections below 2,500 miles)

---

This report is a Sales Engineer prototype to show what is possible using the Samsara API endpoints. Easton Archibald has scheduled it to run regularly for the foreseeable future, however, this is done at Easton's initiative and may be discontinued at any time. If there is a long term production need for the report, Samsara recommends utilizing your own development/IT resources, one of Samsara's expert marketplace partners, or the Samsara Solutions Integration Services team to create a production version of this report.
"""
    
    # Prepare file for attachment
    xlsx_bytesio.seek(0)
    
    # Mailgun API endpoint
    url = "https://api.mailgun.net/v3/mg.samsara.com/messages"
    
    # Prepare files for multipart/form-data (only Excel)
    files = [
        ("attachment", ("vehicle_miles_report.xlsx", xlsx_bytesio, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"))
    ]
    
    data = {
        "from": from_email,
        "to": to_emails,
        "subject": subject,
        "text": body
    }
    
    try:
        response = requests.post(
            url,
            auth=("api", mailgun_api_key),
            files=files,
            data=data
        )
        response.raise_for_status()
        print(f"  ✓ Email sent successfully to: {to_emails}")
    except Exception as e:
        print(f"  ✗ ERROR: Failed to send email: {e}")
        raise


def run_report_logic(
    api_token: str,
    use_ifta: bool,
    test_mode: bool,
    use_cache: bool,
    report_year: int,
    output_to_files: bool = False
) -> Tuple[BytesIO, BytesIO]:
    """
    Core report generation logic that works in both CLI and serverless environments.
    
    Args:
        api_token: Samsara API token
        use_ifta: If True, use IFTA endpoint instead of Trips
        test_mode: If True, limit to 3 vehicles
        use_cache: If True, use cached results
        report_year: Year for the report
        output_to_files: If True, also write to local files (CLI mode)
    
    Returns:
        Tuple of (csv_bytesio, xlsx_bytesio) - in-memory file objects
    """
    data_source = "IFTA" if use_ifta else "Trips"
    print(f"Data Source: {data_source} endpoint")
    print(f"Year: {report_year}")
    if test_mode:
        print("Mode: TEST (limited to 3 vehicles)")
    if use_cache:
        print("Cache: ENABLED (using cached results)")
    print()
    
    try:
        # Step 1: Validate API access
        validate_api_access(api_token, use_trips=not use_ifta)
        
        # Step 2: Get all vehicles
        vehicles_info = get_all_vehicles(api_token)
        
        if not vehicles_info:
            print("No vehicles found. Exiting.")
            return None, None
        
        # Limit to 3 vehicles in test mode
        if test_mode:
            original_count = len(vehicles_info)
            vehicles_info = vehicles_info[:3]
            print(f"Test mode: Limited to {len(vehicles_info)} vehicles (from {original_count} total)\n")
        
        # Calculate date range: beginning of calendar year to current month
        months = get_calendar_year_months(report_year)
        year_start, year_end = get_year_start_to_today_range(report_year)
        
        month_abbrevs = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
        month_names_str = [f"{month_abbrevs[m-1]} {report_year}" for _, m in months]
        
        if report_year == datetime.now(timezone.utc).year:
            print(f"Step 3: Fetching {data_source} data from beginning of {report_year} to current date:")
        else:
            print(f"Step 3: Fetching {data_source} data for year {report_year}:")
        print(f"  Months: {', '.join(month_names_str)}\n")
        
        # Step 3: Get mileage data per vehicle
        vehicle_data = {}
        miles_to_date = {}
        total_vehicles = len(vehicles_info)
        
        for idx, vehicle_info in enumerate(vehicles_info, 1):
            vehicle_id = vehicle_info["id"]
            vehicle_name = vehicle_info["name"]
            print(f"Processing vehicle {idx} of {total_vehicles} ({vehicle_name}, ID: {vehicle_id})...")
            
            # Get monthly data
            if use_ifta:
                monthly_data = get_ifta_data_for_all_months(vehicle_id, months, api_token, use_cache=use_cache)
            else:
                monthly_data = get_trips_data_for_all_months(vehicle_id, months, api_token, use_cache=use_cache)
            
            vehicle_data[vehicle_id] = monthly_data
            
            # Get miles to date (beginning of year to today/end of year)
            if use_ifta:
                # For IFTA, we need to sum up the months we have data for
                # Since IFTA is monthly, we'll approximate by summing available months
                miles_to_date_value = sum(v for v in monthly_data.values() if v is not None and v > 0)
            else:
                # For trips, get actual date range
                miles_to_date_value = get_trips_data_for_date_range(vehicle_id, year_start, year_end, api_token, use_cache=use_cache)
            
            miles_to_date[vehicle_id] = miles_to_date_value if miles_to_date_value and miles_to_date_value > 0 else None
            
            # Print summary for this vehicle
            months_with_data = sum(1 for v in monthly_data.values() if v is not None and v > 0)
            total_miles = sum(v for v in monthly_data.values() if v is not None and v > 0)
            print(f"  ✓ Retrieved data for {months_with_data}/{len(months)} months, Total: {total_miles:.2f} miles, YTD: {miles_to_date_value:.2f} miles" if miles_to_date_value else f"  ✓ Retrieved data for {months_with_data}/{len(months)} months, Total: {total_miles:.2f} miles")
        
        print()
        
        # Step 4: Generate reports
        csv_bytesio, xlsx_bytesio = generate_reports(vehicles_info, vehicle_data, miles_to_date, months, report_year, output_to_files=output_to_files)
        
        return csv_bytesio, xlsx_bytesio
        
    except Exception as e:
        print(f"\n\nERROR: {e}")
        import traceback
        traceback.print_exc()
        raise


def main(event: Optional[Dict] = None, context: Optional[Any] = None):
    """
    Main execution function. Works in both CLI and serverless environments.
    
    Args:
        event: Event dictionary (serverless) or None (CLI)
        context: Context object (serverless) or None (CLI)
    """
    # Detect environment
    is_serverless = event is not None and context is not None
    
    if is_serverless:
        # Serverless environment
        print("=" * 60)
        print("Vehicle Miles Driven Projection Script (Serverless)")
        print("=" * 60)
        print()
        
        # Load secrets
        function = samsara.Function()
        secrets = function.secrets().load()
        api_token = secrets.get("api_token_samsara")
        mailgun_api_key = secrets.get("api_token_mailgun")
        email_config_str = secrets.get("email_config", "{}")
        
        try:
            email_config = json.loads(email_config_str) if isinstance(email_config_str, str) else email_config_str
        except:
            email_config = {}
        
        from_email = email_config.get("from_email", "Mailgun Sandbox <postmaster@mg.samsara.com>")
        subject_template = email_config.get("subject", "Vehicle Miles Driven Report - {year} ({month})")
        
        # Get parameters from event
        # Convert to boolean properly (handle both boolean and string values)
        use_ifta_raw = event.get("use_ifta", False)
        use_ifta = use_ifta_raw if isinstance(use_ifta_raw, bool) else str(use_ifta_raw).lower() in ("true", "1", "yes")
        
        test_mode_raw = event.get("test", False)
        test_mode = test_mode_raw if isinstance(test_mode_raw, bool) else str(test_mode_raw).lower() in ("true", "1", "yes")
        
        use_cache = False  # Cache disabled in serverless environment
        report_year = event.get("year")
        to_emails = event.get("to_emails", "")
        
        if report_year is None:
            report_year = datetime.now(timezone.utc).year
        else:
            # Convert to integer if it's a string (JSON may pass numbers as strings)
            try:
                report_year = int(report_year)
            except (ValueError, TypeError):
                return {
                    "statusCode": 400,
                    "body": {"error": f"Invalid year value: {report_year}. Must be an integer."}
                }
        
        if not api_token:
            return {
                "statusCode": 500,
                "body": {"error": "api_token_samsara not found in secrets"}
            }
        
        if not mailgun_api_key:
            return {
                "statusCode": 500,
                "body": {"error": "api_token_mailgun not found in secrets"}
            }
        
        if not to_emails:
            return {
                "statusCode": 400,
                "body": {"error": "to_emails is required in event"}
            }
        
        try:
            # Generate reports
            csv_bytesio, xlsx_bytesio = run_report_logic(
                api_token, use_ifta, test_mode, use_cache, report_year, output_to_files=False
            )
            
            if csv_bytesio is None or xlsx_bytesio is None:
                return {
                    "statusCode": 500,
                    "body": {"error": "Failed to generate reports"}
                }
            
            # Send email
            now = datetime.now(timezone.utc)
            month_name_str = now.strftime('%B')
            subject = subject_template.format(year=report_year, month=month_name_str)
            send_email_with_attachments(
                mailgun_api_key, to_emails, from_email, subject,
                xlsx_bytesio, report_year, "IFTA" if use_ifta else "Trips"
            )
            
            print("=" * 60)
            print("Script completed successfully!")
            print("=" * 60)
            
            return {
                "statusCode": 200,
                "body": {
                    "message": "OK",
                    "report_year": report_year,
                    "data_source": "IFTA" if use_ifta else "Trips",
                    "emails_sent_to": to_emails
                }
            }
            
        except Exception as e:
            print(f"\n\nERROR: {e}")
            import traceback
            traceback.print_exc()
            return {
                "statusCode": 500,
                "body": {"error": str(e)}
            }
    
    else:
        # CLI environment
        parser = argparse.ArgumentParser(
            description="Generate a CSV report of vehicle miles driven using the Samsara API"
        )
        parser.add_argument(
            "--use-ifta",
            action="store_true",
            default=False,
            help="Use IFTA endpoint instead of trips endpoint for mileage data"
        )
        parser.add_argument(
            "--test",
            action="store_true",
            default=False,
            help="Test mode: only process up to 3 vehicles"
        )
        parser.add_argument(
            "--cache",
            action="store_true",
            default=False,
            help="Use cached results instead of calling API (cache is fresh for each day)"
        )
        parser.add_argument(
            "--year",
            type=int,
            default=None,
            help="Year to generate report for (default: current year)"
        )
        parser.add_argument(
            "--to-emails",
            type=str,
            default="",
            help="Comma-separated list of email addresses to send report to (optional in CLI mode)"
        )
        args = parser.parse_args()
        
        # Set default year to current year if not specified
        if args.year is None:
            args.year = datetime.now(timezone.utc).year
        
        print("=" * 60)
        print("Vehicle Miles Driven Projection Script")
        print("=" * 60)
        print()
        
        # Load API token from .env
        api_token = os.getenv("SAMSARA_API_TOKEN")
        if not api_token:
            print("ERROR: SAMSARA_API_TOKEN not found in .env file")
            print("Please create a .env file with: SAMSARA_API_TOKEN=your_token_here")
            sys.exit(1)
        
        try:
            # Generate reports (with file output in CLI mode)
            csv_bytesio, xlsx_bytesio = run_report_logic(
                api_token, args.use_ifta, args.test, args.cache, args.year, output_to_files=True
            )
            
            # Send email if to_emails provided
            if args.to_emails:
                mailgun_api_key = os.getenv("MAILGUN_API_KEY")
                if not mailgun_api_key:
                    print("WARNING: MAILGUN_API_KEY not found in .env file. Skipping email.")
                else:
                    from_email = os.getenv("FROM_EMAIL", "Mailgun Sandbox <postmaster@mg.samsara.com>")
                    now = datetime.now(timezone.utc)
                    month_name_str = now.strftime('%B')
                    subject = f"Vehicle Miles Driven Report - {args.year} ({month_name_str})"
                    send_email_with_attachments(
                        mailgun_api_key, args.to_emails, from_email, subject,
                        xlsx_bytesio, args.year, "IFTA" if args.use_ifta else "Trips"
                    )
            
            print("=" * 60)
            print("Script completed successfully!")
            print("=" * 60)
            
        except KeyboardInterrupt:
            print("\n\nScript interrupted by user.")
            sys.exit(1)
        except Exception as e:
            print(f"\n\nERROR: {e}")
            import traceback
            traceback.print_exc()
            sys.exit(1)


if __name__ == "__main__":
    main()
