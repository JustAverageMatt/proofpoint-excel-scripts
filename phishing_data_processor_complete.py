"""
================================================================================
AUTOMATED EMPLOYEE & CAMPAIGN DATA PROCESSING SCRIPT
================================================================================

Purpose:
    This script automates three critical data processing tasks for the AEP
    cybersecurity awareness program:

    1. COMBINE DATA & EVENTS
       - Reads multiple campaign event files from a folder
       - Reads multiple campaign data files from a folder
       - Merges each category into unified CSV files
       - Source: Proofpoint ZenGuide API export files (multiple monthly exports)

    2. GENERATE ZENGUIDE USER LIST
       - Compares old employee list to new employee list
       - Identifies users who have left (archived)
       - Creates combined employee roster with ARCHIVE flags
       - Source: AEP enterprise employee data (old & new snapshots)

    3. UPDATE CAMPAIGN DATA (Rolling 12-Month Window)
       - Maintains rolling 12-month phishing test statistics
       - Keeps only the 12 most recent calendar months of tests
       - Each month can have 1-5 tests; all tests within 12-month window are kept
       - Aggregates new click data from latest campaign results
       - Source: Existing rolling 12-month file + new campaign click data

Technologies Used:
    - pandas: data manipulation and CSV/Excel handling
    - datetime: parsing and comparing dates
    - os: file path management
    - re: regular expressions for pattern matching (optional for date extraction)

Data Flow Overview:
    INPUT FILES (Various Locations)
        ↓
    main() FUNCTION
        ├─→ combine_data_and_events()
        │   └─→ load_csv_folder()
        │       └─→ OUTPUT: Combined event & data CSVs
        │
        ├─→ generate_zenguide_user_list()
        │   └─→ compare_employee_lists()
        │       └─→ OUTPUT: Excel file with ARCHIVE flags
        │
        └─→ update_campaign_data()
            └─→ update_rolling_12_months()
                └─→ OUTPUT: Updated rolling 12-month Excel file

================================================================================
"""

# ============================================================================
# IMPORTS - External libraries needed for data processing
# ============================================================================
import os                       # Used for file path operations (joining paths, checking file existence)
import re                       # Used for regular expressions to parse column names with patterns
import pandas as pd             # Used for reading/writing CSVs and Excels, DataFrame operations
from datetime import datetime   # Used for parsing dates from column names and comparing dates


# ============================================================================
# CONFIGURATION SECTION - USER-DEFINED PATHS & CONSTANTS
# ============================================================================

# NOTE: These are constants used throughout the script for consistency.
# They define column names and data keys that should match your source files.

# Email column name - used to identify and match unique users across datasets
EMAIL_KEY = "EMAIL"

# Column name indicating whether user clicked a phishing simulation
PRIMARY_CLICK_KEY = "Primary Clicked"

# ============================================================================
# INPUT PATHS - Where the script will READ data FROM
# ============================================================================
# IMPORTANT: These should be customized for your environment and computer.
# You can modify these before running, or implement input() prompts.

INPUT_DIR_EVENTS = "path/to/campaign/events"
# Purpose: Contains individual campaign event CSV files (e.g., events_oct2024.csv, events_nov2024.csv)
# Example: C:\Users\Matt\Documents\phishing_data\events
# Data inside: Campaign metadata (campaign ID, name, launch date, target count)

INPUT_DIR_DATA = "path/to/campaign/data"
# Purpose: Contains individual campaign data CSV files (e.g., data_oct2024.csv, data_nov2024.csv)
# Example: C:\Users\Matt\Documents\phishing_data\data
# Data inside: Employee-level response data (email, campaign_id, clicked, reported, date)

INPUT_DIR_ECD = "path/to/employee/lists"
# Purpose: Contains old and new employee lists for comparison
# Example: C:\Users\Matt\Documents\employee_data
# Expected files: Must contain "old" and "new" in filename (e.g., enterprise_old.csv, enterprise_new.csv)

INPUT_ROLLING_12_MONTH = "path/to/rolling/file"
# Purpose: Contains existing rolling 12-month phishing statistics
# Example: C:\Users\Matt\Documents\output\Rolling_12_Month.xlsx
# Data inside: Employee list with test columns (e.g., OCT-1 25, OCT-2 25, NOV-1 25) showing click counts

# ============================================================================
# OUTPUT PATHS - Where the script will WRITE data TO
# ============================================================================

OUTPUT_DIR = "path/to/output"
# Purpose: Base folder where all output files will be saved

OUTPUT_COMBINED_EVENTS = os.path.join(OUTPUT_DIR, "Campaign_Events_Full.csv")
# Purpose: Merged file containing all campaign event data from INPUT_DIR_EVENTS
# Content: All campaign event files combined into one, plus SOURCE_FILE column tracking origin

OUTPUT_COMBINED_DATA = os.path.join(OUTPUT_DIR, "Campaign_Data_Full.csv")
# Purpose: Merged file containing all campaign data from INPUT_DIR_DATA
# Content: All campaign data files combined into one, plus SOURCE_FILE column tracking origin

OUTPUT_EMPLOYEE_ZENGUIDE = os.path.join(OUTPUT_DIR, "ENTERPRISE - CSV.xlsx")
# Purpose: 6-column Excel file formatted for Proofpoint ZenGuide import
# Content: EMAIL, First Name, Last Name, Department, Status, ARCHIVE flag

OUTPUT_EMPLOYEE_FULL = os.path.join(OUTPUT_DIR, "ENTERPRISE - FULL DATA - CSV.xlsx")
# Purpose: Full employee data with all original columns plus ARCHIVE flag
# Content: All columns from source employee lists plus ARCHIVE field for tracking

OUTPUT_ROLLING_12_MONTH = os.path.join(OUTPUT_DIR, "Rolling_12_Month.xlsx")
# Purpose: Updated rolling 12-month phishing test statistics
# Content: Employee list + test columns (last 12 months only) + new click counts


# ============================================================================
# HELPER FUNCTION #1: load_csv_folder()
# ============================================================================

def load_csv_folder(folder_path):
    """
    Reads all CSV files from a specified folder and combines them into one DataFrame.

    This function is used by combine_data_and_events() to process multiple monthly
    exports from Proofpoint. Instead of manually concatenating files, this automates it.

    Data Flow:
        Folder with multiple CSVs (e.g., events_oct2024.csv, events_nov2024.csv, ...)
            ↓
        Function loops through folder, reads each CSV
            ↓
        Each DataFrame gets a SOURCE_FILE column (tracks which file it came from)
            ↓
        All DataFrames concatenated vertically (stacked)
            ↓
        Returns single combined DataFrame

    Args:
        folder_path (str): Full path to folder containing CSV files
                          Example: "C:\Users\Matt\Documents\phishing_data\events"

    Returns:
        pd.DataFrame: Combined data from all CSVs in folder, with SOURCE_FILE column added
                     If no CSVs found, returns empty DataFrame with warning message

    Example Usage:
        events_df = load_csv_folder("C:\Users\Matt\Documents\events")
        # Returns DataFrame with all event files combined
    """

    # Initialize empty list to temporarily hold each file's data as a DataFrame
    # This list will be populated as we loop through the folder
    all_dataframes = []

    # Loop through every file in the specified folder_path
    # os.listdir() returns a list of all filenames in that directory
    for filename in os.listdir(folder_path):

        # Check if the current file ends with ".csv" extension (case-insensitive)
        # We only want CSV files; ignore other file types (Excel, text, folders, etc.)
        if filename.lower().endswith(".csv"):

            # Construct the full file path by joining the folder path + filename
            # Example: "C:\events" + "events_oct2024.csv" = "C:\events\events_oct2024.csv"
            file_path = os.path.join(folder_path, filename)

            # Print progress message so user knows which files are being processed
            print(f"Loading file: {file_path}")

            # Read the CSV file into a pandas DataFrame
            # pd.read_csv() handles the file I/O and creates a table-like structure
            # The resulting df has columns from the CSV header row
            df = pd.read_csv(file_path)

            # Add a new column called SOURCE_FILE that stores the filename
            # This allows us to track which original file each row came from
            # Example: If row came from "events_oct2024.csv", SOURCE_FILE = "events_oct2024.csv"
            df["SOURCE_FILE"] = filename

            # Add this DataFrame to our list
            # The list now contains [df1, df2, df3, ...] where each is a different month's data
            all_dataframes.append(df)

    # Check if we found any CSV files at all
    if all_dataframes:

        # Concatenate (stack vertically) all DataFrames in the list into ONE large DataFrame
        # ignore_index=True means the index is reset so we get 0,1,2,3... instead of repeating indices
        # Example: df1 (500 rows) + df2 (520 rows) + df3 (510 rows) = combined_df (1530 rows)
        combined_df = pd.concat(all_dataframes, ignore_index=True)

        # Return the combined DataFrame to the calling function
        return combined_df

    else:
        # If no CSV files were found in the folder, print a warning message
        print(f"WARNING: No CSV files found in: {folder_path}")

        # Return an empty DataFrame so the script doesn't crash
        # Calling function will need to handle this case
        return pd.DataFrame()


# ============================================================================
# HELPER FUNCTION #2: extract_test_date()
# ============================================================================

def extract_test_date(column_name):
    """
    Extracts a datetime object from a test column name for chronological sorting.

    Phishing test columns follow the pattern: MONTH-TEST_NUMBER YEAR
    Where:
        - MONTH: 3-letter abbreviation (OCT, APR, DEC, etc.)
        - TEST_NUMBER: 1 or more digits (1, 2, 3, 4, 5, etc.)
        - YEAR: 2-digit year (25, 24, etc.)
        - Format preserves the dash between month and test number

    Examples:
        - "OCT-1 25" means October test 1, year 2025
        - "APR-5 25" means April test 5, year 2025
        - "DEC-3 24" means December test 3, year 2024

    This function uses regex (regular expressions) to parse the format while
    preserving the dash. Regex is ideal because it explicitly defines the expected
    pattern and handles variable test numbers (1-9, 10+, etc.).

    The regex pattern: r'([A-Z]{3})-(\d+)\s(\d{2})'
        - ([A-Z]{3}): Capture 3 uppercase letters (month)
        - -: Literal dash (not captured)
        - (\d+): Capture 1 or more digits (test number)
        - \s: Literal space (not captured)
        - (\d{2}): Capture exactly 2 digits (year)

    Args:
        column_name (str): Column name from DataFrame
                          Example: "OCT-1 25"

    Returns:
        datetime: Datetime object representing the month/year
                 Example: datetime(2025, 10, 1)
                 Returns datetime(1900, 1, 1) if parsing fails

    Example Usage:
        date1 = extract_test_date("OCT-1 25")   # Returns datetime(2025, 10, 1)
        date2 = extract_test_date("APR-5 25")   # Returns datetime(2025, 4, 1)
        date3 = extract_test_date("DEC-3 24")   # Returns datetime(2024, 12, 1)
        sorted_dates = sorted([date2, date1, date3])  # Chronological order
    """

    try:
        # Define regex pattern that matches: 3-LETTER-DIGIT(S) 2-DIGIT-YEAR
        # Example matches: "OCT-1 25", "APR-5 25", "DEC-10 24"
        # Pattern explanation:
        #   r'...' = raw string (backslashes treated as literals, not escape chars)
        #   [A-Z]{3} = exactly 3 uppercase letters (OCT, APR, DEC)
        #   - = literal dash (kept in the format)
        #   \d+ = 1 or more digits (test number: 1, 2, 5, 10, etc.)
        #   \s = whitespace (space between test number and year)
        #   \d{2} = exactly 2 digits (year: 25, 24, 23)
        pattern = r'([A-Z]{3})-(\d+)\s(\d{2})'

        # Use re.match() to check if column_name matches the expected pattern
        # match() returns a Match object if pattern found, None if not
        match = re.match(pattern, column_name)

        # Check if the pattern was successfully matched
        if not match:
            # If column name doesn't match expected format, raise error
            raise ValueError(
                f"Column name '{column_name}' does not match expected format: MONTH-NUMBER YY\n"
                f"Expected examples: OCT-1 25, APR-5 25, DEC-3 24"
            )

        # Extract the captured groups from the regex match
        # match.group(1) = first captured group = month abbreviation (e.g., "OCT")
        # match.group(2) = second captured group = test number (e.g., "1", "5", "10")
        # match.group(3) = third captured group = year (e.g., "25", "24")
        month_str = match.group(1)      # Example: "OCT"
        test_number = match.group(2)    # Example: "1" or "5"
        year_str = match.group(3)       # Example: "25" or "24"

        # Convert 2-digit year to 4-digit year
        # If year_str is "25", convert to "2025"
        # If year_str is "24", convert to "2024"
        # This assumes years are in 2000s (add "20" prefix)
        year_full = "20" + year_str     # "25" becomes "2025"

        # Convert month abbreviation string to datetime object
        # strptime() parses a string into a datetime using a format code
        # "%b %Y" format codes:
        #   %b = abbreviated month name (Oct, Apr, Dec)
        #   %Y = 4-digit year (2025, 2024)
        # Example: strptime("Oct 2025", "%b %Y") → datetime(2025, 10, 1)
        parsed_date = datetime.strptime(f"{month_str} {year_full}", "%b %Y")

        # Return the datetime object to caller
        # This is used for sorting test columns chronologically
        return parsed_date

    except ValueError as ve:
        # ValueError from strptime() (invalid month) or our validation error
        print(f"WARNING: {ve}")
        # Return a very old date so unparseable columns sort predictably
        return datetime(1900, 1, 1)

    except Exception as e:
        # Catch any other unexpected errors
        print(f"WARNING: Unexpected error parsing column '{column_name}': {e}")
        # Return old date as fallback
        return datetime(1900, 1, 1)


# ============================================================================
# HELPER FUNCTION #3: compare_employee_lists()
# ============================================================================

def compare_employee_lists(previous_employee_df, current_employee_df):
    """
    Compares previous and current employee lists to identify archived (departed) employees.

    IMPORTANT: This function is called weekly with two employee list snapshots:
    - The "previous" snapshot (ENTERPRISE - CSV.csv from last run)
    - The "current" snapshot (PhishingEmailBot as of DATE.csv from this week)
    
    The function compares them to find:
    - Employees who left (in previous but not in current) → marked "ARCHIVE"
    - New employees (in current but not in previous) → marked active
    - Continuing employees (in both) → marked active

    This comparison happens FRESH each week - no data persists between runs.
    Each run gets completely new files to compare.

    Data Flow:
        previous_employee_df (previous week's employee snapshot)
            ↓ (combine with)
        current_employee_df (this week's employee snapshot)
            ↓
        Compare EMAIL columns to find differences
            ↓
        Add ARCHIVE column: "ARCHIVE" if employee left, "" if still active
            ↓
        Return combined DataFrame with ARCHIVE flags

    Args:
        previous_employee_df (pd.DataFrame): Employee list from last run/comparison
                                             (typically named: ENTERPRISE - CSV.csv)
                                             Expected columns: EMAIL, First Name, Last Name, Department, etc.

        current_employee_df (pd.DataFrame): Employee list from this run/this week
                                           (typically named: PhishingEmailBot as of DATE.csv)
                                           Expected columns: EMAIL, First Name, Last Name, Department, etc.

    Returns:
        pd.DataFrame: Combined employee list with ARCHIVE column added
                     For each employee:
                     - ARCHIVE column = "ARCHIVE" if they left (in previous but not current)
                     - ARCHIVE column = "" (empty string) if still active or new

    Example Usage:
        # Week 1: Compare initial files
        previous = pd.read_csv("ENTERPRISE - CSV.csv")
        current = pd.read_csv("PhishingEmailBot as of 2025-01-15.csv")
        result = compare_employee_lists(previous, current)
        # result has ARCHIVE flags for employees who left
        
        # Week 2: Fresh comparison with new files (no persistence from Week 1)
        previous = pd.read_csv("ENTERPRISE - CSV.csv")  # Updated from last week
        current = pd.read_csv("PhishingEmailBot as of 2025-01-22.csv")  # New file
        result = compare_employee_lists(previous, current)  # Fresh comparison
    """

    # ========================================================================
    # Step 1: Validate that EMAIL column exists in both DataFrames
    # ========================================================================

    # Check each DataFrame to ensure the EMAIL column exists
    # This prevents errors later when we try to use the EMAIL column
    # Note: label_str is ONLY used in error messages for clarity
    # It does NOT persist or affect the logic - it's just for readability
    for label_str, df in [("previous/baseline", previous_employee_df), ("current/this week", current_employee_df)]:

        # Check if EMAIL_KEY is in the DataFrame's column list
        if EMAIL_KEY not in df.columns:
            # If EMAIL column is missing, raise an error with helpful message
            raise ValueError(
                f"ERROR: '{EMAIL_KEY}' column not found in {label_str} employee file!\n"
                f"Available columns: {list(df.columns)}\n"
                f"Please ensure your files have an '{EMAIL_KEY}' column."
            )

    # ========================================================================
    # Step 2: Normalize email addresses for consistent comparison
    # ========================================================================

    # Email addresses can have inconsistencies:
    # - Different case: "John@AEP.com" vs "john@aep.com"
    # - Extra whitespace: " john@aep.com " vs "john@aep.com"
    # Normalization ensures these are treated as the same user.

    # Normalize previous employee emails: convert to lowercase and strip whitespace
    # str.lower() converts all characters to lowercase
    # str.strip() removes leading/trailing spaces
    previous_employee_df[EMAIL_KEY] = previous_employee_df[EMAIL_KEY].str.lower().str.strip()

    # Normalize current employee emails: same process
    current_employee_df[EMAIL_KEY] = current_employee_df[EMAIL_KEY].str.lower().str.strip()

    # ========================================================================
    # Step 3: Identify archived users (employees who left)
    # ========================================================================

    # Get set of all emails from previous employee list (baseline)
    # Example: {"john@aep.com", "sarah@aep.com", "mike@aep.com"}
    previous_emails = set(previous_employee_df[EMAIL_KEY])

    # Get set of all emails from current employee list (this week)
    # Example: {"john@aep.com", "sarah@aep.com", "alice@aep.com"}
    current_emails = set(current_employee_df[EMAIL_KEY])

    # Calculate archived emails: emails that were in previous but not in current
    # Set difference: previous_emails - current_emails
    # Example: {"john", "sarah", "mike"} - {"john", "sarah", "alice"} = {"mike"}
    # So mike@aep.com was archived (departed)
    archived_emails = previous_emails - current_emails

    print(f"Found {len(archived_emails)} archived employees to flag")

    # ========================================================================
    # Step 4: Create combined employee list (previous + current)
    # ========================================================================

    # Concatenate both DataFrames vertically (stack them on top of each other)
    # This creates a list with all employees from both previous and current
    combined_df = pd.concat([previous_employee_df, current_employee_df], ignore_index=True)

    # Remove duplicate employees
    # drop_duplicates() keeps the first occurrence of each EMAIL
    # This ensures each unique employee appears only once
    combined_df = combined_df.drop_duplicates(subset=[EMAIL_KEY], keep="first")

    # ========================================================================
    # Step 5: Add ARCHIVE column to flag departed employees
    # ========================================================================

    # Create a new column called "ARCHIVE" that will mark archived users
    # For each email in the combined list:
    # - If email is in archived_emails set: put "ARCHIVE"
    # - Otherwise: put "" (empty string, meaning active)
    combined_df["ARCHIVE"] = combined_df[EMAIL_KEY].apply(
        lambda email: "ARCHIVE" if email in archived_emails else ""
    )

    # ========================================================================
    # Return the combined and annotated DataFrame to calling function
    # ========================================================================
    print(f"Combined total: {len(combined_df)} unique employees")
    return combined_df


# ============================================================================
# HELPER FUNCTION #4: update_rolling_12_months()
# ============================================================================

def update_rolling_12_months(rolling_df, campaign_data_df):
    """
    Updates rolling 12-month phishing test statistics with new campaign click data.

    This function performs three main operations:
    1. Removes test columns that are older than 12 calendar months
       - Important: Keeps ALL tests within 12-month window (e.g., 5 October tests stay)
       - Only removes entire months that fall outside the window
    2. Aggregates new clicks from latest campaign results
    3. Merges new click counts into the rolling DataFrame

    Data Flow:
        rolling_df (existing rolling 12-month file) +
        campaign_data_df (new test results with clicks)
            ↓
        Identify test columns by looking for month abbreviations
            ↓
        Extract unique months (e.g., Oct 2025, Nov 2025)
            ↓
        Keep only 12 most recent months, drop older months
            ↓
        Count clicks from campaign_data where Primary Clicked == True
            ↓
        Group clicks by employee EMAIL
            ↓
        Merge click counts into rolling DataFrame
            ↓
        Return updated rolling DataFrame

    Args:
        rolling_df (pd.DataFrame): Existing rolling 12-month statistics file
                                  Expected structure:
                                  - EMAIL column (user identifier)
                                  - First Name, Last Name columns
                                  - Test columns: "OCT-1 25", "OCT-2 25", "NOV-1 25", etc.
                                  - Values: Click count for that user on that test

        campaign_data_df (pd.DataFrame): New campaign results to aggregate
                                        Expected columns:
                                        - "Email Address" (user who took test)
                                        - PRIMARY_CLICK_KEY ("Primary Clicked" = True/False)
                                        - Campaign-related metadata

    Returns:
        pd.DataFrame: Updated rolling DataFrame with:
                     - Only 12 months of test columns (oldest months removed)
                     - New CLICK_COUNT column showing clicks in this campaign period
                     - All previous employee data and test history preserved

    Example Usage:
        rolling = pd.read_excel("Rolling_12_Month.xlsx")
        new_campaign = pd.read_csv("Campaign_Data_Full.csv")
        updated = update_rolling_12_months(rolling, new_campaign)
        updated.to_excel("Rolling_12_Month.xlsx")
    """

    print("\n--- Rolling 12-Month Window Update Started ---")

    # ========================================================================
    # Step 1: Identify all test columns in the rolling DataFrame
    # ========================================================================

    # Test columns follow pattern: MONTH-NUMBER YY (e.g., "OCT-1 25")
    # We identify them by looking for month abbreviations in column names
    # This list comprehension checks if any month name appears in each column name

    test_columns = [
        col for col in rolling_df.columns
        if any(m in col for m in [
            "JAN", "FEB", "MAR", "APR", "MAY", "JUN",
            "JUL", "AUG", "SEP", "OCT", "NOV", "DEC"
        ])
    ]

    print(f"Found {len(test_columns)} total test columns")

    # Check if any test columns exist at all
    if not test_columns:
        print("No test columns found in rolling DataFrame. Creating new structure.")
        # If no test columns exist, skip the month cleanup (likely first run)
    else:

        # ====================================================================
        # Step 2: Extract unique calendar months (not just count columns)
        # ====================================================================

        # We need to find which MONTHS are represented, not just count columns
        # Reason: October might have 5 tests (OCT-1, OCT-2, OCT-3, OCT-4, OCT-5)
        # All 5 columns represent the same month, so we should only count October as 1 month

        unique_months = set()
        # Create a set to hold unique (year, month) tuples

        for col in test_columns:
            # For each test column, use extract_test_date() to convert to datetime
            # Example: "OCT-1 25" -> datetime(2025, 10, 1)
            test_datetime = extract_test_date(col)

            # Extract just the year and month from the datetime
            # Example: datetime(2025, 10, 1) -> (2025, 10)
            year_month = (test_datetime.year, test_datetime.month)

            # Add this (year, month) tuple to the set
            unique_months.add(year_month)

        # ====================================================================
        # Step 3: Sort unique months chronologically
        # ====================================================================

        # Convert set to sorted list so we can identify which months to keep
        unique_months_sorted = sorted(list(unique_months))

        print(f"Found {len(unique_months_sorted)} unique calendar months")
        print(f"Months present: {unique_months_sorted}")

        # ====================================================================
        # Step 4: Keep only the 12 most recent calendar months
        # ====================================================================

        if len(unique_months_sorted) > 12:
            # If we have more than 12 months, identify the 12 most recent
            # Example: If we have 16 months from March 2024 to Dec 2025,
            # months_to_keep will have only the last 12 (July 2024 to Dec 2025)
            months_to_keep = unique_months_sorted[-12:]

            print(f"More than 12 months detected. Keeping {len(months_to_keep)} most recent")
            print(f"Months to KEEP: {months_to_keep}")

            # ================================================================
            # Step 4a: Identify which columns belong to months being dropped
            # ================================================================

            columns_to_drop = []
            # This list will hold all column names that should be removed

            for col in test_columns:
                # For each test column, extract its month
                test_datetime = extract_test_date(col)
                year_month = (test_datetime.year, test_datetime.month)

                # Check if this column's month is in our "keep" list
                if year_month not in months_to_keep:
                    # If NOT in keep list, mark this column for deletion
                    columns_to_drop.append(col)

            # ================================================================
            # Step 4b: Remove old columns from the DataFrame
            # ================================================================

            if columns_to_drop:
                print(f"Removing {len(columns_to_drop)} test columns from old months:")
                print(f"  Columns removed: {columns_to_drop}")

                # Remove the identified columns from the DataFrame
                rolling_df = rolling_df.drop(columns=columns_to_drop)

                print(f"✓ Cleanup complete. Retained {len([c for c in rolling_df.columns if any(m in c for m in ['JAN', 'FEB', 'MAR', 'APR', 'MAY', 'JUN', 'JUL', 'AUG', 'SEP', 'OCT', 'NOV', 'DEC'])])} test columns")
        else:
            print(f"Only {len(unique_months_sorted)} months present. No removal needed (< 12 months)")

    # ========================================================================
    # Step 5: Aggregate click events from new campaign data
    # ========================================================================

    print("Aggregating new click data from campaign...")

    # Filter the campaign data to only rows where user clicked the phishing email
    # PRIMARY_CLICK_KEY is typically "Primary Clicked" column with True/False values
    click_data = campaign_data_df[campaign_data_df[PRIMARY_CLICK_KEY] == True]

    print(f"Found {len(click_data)} total click events in campaign data")

    # ========================================================================
    # Step 6: Count clicks per employee
    # ========================================================================

    # Group all clicks by Email Address and count occurrences
    # This aggregates clicks across all campaigns in the campaign_data_df
    # Example output:
    # Email Address           CLICK_COUNT
    # john@aep.com                   2
    # sarah@aep.com                  1
    # mike@aep.com                   3
    click_summary = (
        click_data.groupby("Email Address")
        .size()
        .reset_index(name="CLICK_COUNT")
    )

    print(f"Found {len(click_summary)} unique users who clicked")

    # ========================================================================
    # Step 7: Merge click counts into rolling DataFrame
    # ========================================================================

    # Perform a left join (keep all rows from rolling_df)
    # Match rows by Email Address
    # This adds the CLICK_COUNT from click_summary to each employee in rolling_df
    rolling_df = rolling_df.merge(
        click_summary,
        how="left",
        left_on="Email Address",
        right_on="Email Address"
    )

    # Fill any missing CLICK_COUNT values with 0
    # (Employees who didn't click will have 0)
    rolling_df["CLICK_COUNT"].fillna(0, inplace=True)

    # Convert click counts to integer type (not float with .0)
    rolling_df["CLICK_COUNT"] = rolling_df["CLICK_COUNT"].astype(int)

    print("✓ Rolling 12-month update complete!\n")

    return rolling_df


# ============================================================================
# MAIN ORCHESTRATION FUNCTIONS
# ============================================================================

def combine_data_and_events(input_events_path, input_data_path, output_events_path, output_data_path):
    """
    Combines multiple campaign event files and multiple campaign data files.

    This function orchestrates the merging of separate monthly exports into unified files.
    It is called by main() to process all the scattered event and data CSV files.

    Data Flow:
        input_events_path (folder with event CSVs)
            ↓
        Calls load_csv_folder() to combine all event files
            ↓
        Saves combined events to output_events_path
            ↓
        input_data_path (folder with data CSVs)
            ↓
        Calls load_csv_folder() to combine all data files
            ↓
        Saves combined data to output_data_path
            ↓
        Returns combined DataFrames to caller

    Args:
        input_events_path (str): Path to folder containing event CSV files
                                 Example: "C:\Users\Matt\Documents\events"

        input_data_path (str): Path to folder containing data CSV files
                              Example: "C:\Users\Matt\Documents\data"

        output_events_path (str): Full file path where combined events will be saved
                                 Example: "C:\output\Campaign_Events_Full.csv"

        output_data_path (str): Full file path where combined data will be saved
                               Example: "C:\output\Campaign_Data_Full.csv"

    Returns:
        Tuple[pd.DataFrame, pd.DataFrame]: Combined events DataFrame and combined data DataFrame

    Example Usage:
        events_df, data_df = combine_data_and_events(
            "C:\events",
            "C:\data",
            "C:\output\events_full.csv",
            "C:\output\data_full.csv"
        )
    """

    # ========================================================================
    # Combine Campaign Event Files
    # ========================================================================

    print("\n=== STEP 1: Combining Campaign Event Files ===")

    # Call load_csv_folder() which:
    # 1. Loops through all CSV files in input_events_path
    # 2. Reads each into a DataFrame
    # 3. Adds SOURCE_FILE column to track origin
    # 4. Concatenates all DataFrames together
    # Result: Single DataFrame with all event files combined
    campaign_events_full = load_csv_folder(input_events_path)

    # Check if any data was loaded
    if campaign_events_full.empty:
        print(f"WARNING: No event data loaded from {input_events_path}")
    else:
        # Save the combined events DataFrame to CSV file
        # index=False means don't add a separate index column
        campaign_events_full.to_csv(output_events_path, index=False)
        print(f"✓ Saved combined Campaign Events to: {output_events_path}")
        print(f"  Total records: {len(campaign_events_full)}")

    # ========================================================================
    # Combine Campaign Data Files
    # ========================================================================

    print("\n=== STEP 2: Combining Campaign Data Files ===")

    # Same process for campaign data files
    # Call load_csv_folder() which:
    # 1. Loops through all CSV files in input_data_path
    # 2. Reads each into a DataFrame
    # 3. Adds SOURCE_FILE column to track origin
    # 4. Concatenates all DataFrames together
    # Result: Single DataFrame with all data files combined
    campaign_data_full = load_csv_folder(input_data_path)

    # Check if any data was loaded
    if campaign_data_full.empty:
        print(f"WARNING: No campaign data loaded from {input_data_path}")
    else:
        # Save the combined data DataFrame to CSV file
        campaign_data_full.to_csv(output_data_path, index=False)
        print(f"✓ Saved combined Campaign Data to: {output_data_path}")
        print(f"  Total records: {len(campaign_data_full)}")

    # Return both DataFrames so main() can pass them to other functions
    return campaign_events_full, campaign_data_full


def generate_zenguide_user_list(input_ecd_path, output_zenguide_path, output_full_path):
    """
    Compares old and new employee lists, marks archived users, exports for Proofpoint.

    This function automates the employee list comparison that would otherwise be manual.
    It creates two outputs:
    1. A 6-column CSV formatted for Proofpoint ZenGuide import
    2. A full-data Excel file with all original columns plus ARCHIVE flag

    Data Flow:
        input_ecd_path (folder with old/new employee CSVs)
            ↓
        Identify old and new files in folder
            ↓
        Read both into DataFrames
            ↓
        Calls compare_employee_lists() to find archived users
            ↓
        Create ZENGUIDE format (6 columns)
            ↓
        Save to Excel: output_zenguide_path
            ↓
        Create FULL DATA format (all columns + ARCHIVE)
            ↓
        Save to Excel: output_full_path

    Args:
        input_ecd_path (str): Path to folder containing old and new employee lists
                             Expected: Files with "old" and "new" in names
                             Example: "C:\Users\Matt\Documents\employee_data"

        output_zenguide_path (str): Path where 6-column ZenGuide CSV will be saved
                                   Example: "C:\output\ENTERPRISE - CSV.xlsx"

        output_full_path (str): Path where full-data employee archive will be saved
                               Example: "C:\output\ENTERPRISE - FULL DATA - CSV.xlsx"

    Returns:
        pd.DataFrame: Combined employee list with ARCHIVE flags

    Example Usage:
        combined_employees = generate_zenguide_user_list(
            "C:\employee_data",
            "C:\output\zenguide.xlsx",
            "C:\output\full_data.xlsx"
        )
    """

    # ========================================================================
    # Step 1: Identify and load old and new employee files
    # ========================================================================

    print("\n=== STEP 3: Generating ZenGuide User List ===")

    # Initialize variables to hold file paths
    old_file_path = None
    new_file_path = None

    # Loop through all files in the input_ecd_path folder
    for filename in os.listdir(input_ecd_path):

        # Create full file path by joining folder + filename
        full_path = os.path.join(input_ecd_path, filename)

        # Skip if it's a folder (only process files)
        if os.path.isdir(full_path):
            continue

        # Check if filename contains "old" (case-insensitive)
        if "old" in filename.lower():
            old_file_path = full_path
            print(f"Found old employee file: {filename}")

        # Check if filename contains "new" (case-insensitive)
        elif "new" in filename.lower():
            new_file_path = full_path
            print(f"Found new employee file: {filename}")

    # ========================================================================
    # Step 2: Validate that both files were found
    # ========================================================================

    if old_file_path is None or new_file_path is None:
        raise FileNotFoundError(
            f"ERROR: Could not find both old and new employee files in {input_ecd_path}\n"
            f"Files must have 'old' and 'new' in their names.\n"
            f"Found old: {old_file_path}\n"
            f"Found new: {new_file_path}"
        )

    # ========================================================================
    # Step 3: Load both employee files into DataFrames
    # ========================================================================

    # Detect file type and use appropriate reader
    if old_file_path.endswith(".csv"):
        old_enterprise = pd.read_csv(old_file_path)
    elif old_file_path.endswith(".xlsx"):
        old_enterprise = pd.read_excel(old_file_path)
    else:
        raise ValueError(f"Unsupported file type for: {old_file_path}")

    if new_file_path.endswith(".csv"):
        new_enterprise = pd.read_csv(new_file_path)
    elif new_file_path.endswith(".xlsx"):
        new_enterprise = pd.read_excel(new_file_path)
    else:
        raise ValueError(f"Unsupported file type for: {new_file_path}")

    print(f"Loaded old employee file: {len(old_enterprise)} records")
    print(f"Loaded new employee file: {len(new_enterprise)} records")

    # ========================================================================
    # Step 4: Call compare_employee_lists() to add ARCHIVE flags
    # ========================================================================

    # compare_employee_lists() returns a combined DataFrame where:
    # - All employees from both old and new lists are included
    # - ARCHIVE column = "ARCHIVE" if user left, "" if still active
    combined_employees = compare_employee_lists(old_enterprise, new_enterprise)

    # ========================================================================
    # Step 5: Create ZenGuide format (6 columns) and save
    # ========================================================================

    # The ZenGuide import format requires exactly 6 columns
    # Select only these columns from the combined employee data
    # We include ARCHIVE in the format so ZenGuide knows which users to remove
    zenguide_columns = ["EMAIL", "First Name", "Last Name", "Department", "Status", "ARCHIVE"]

    # Check that all required columns exist in the combined data
    missing_columns = [col for col in zenguide_columns if col not in combined_employees.columns]
    if missing_columns:
        print(f"WARNING: Missing columns for ZenGuide format: {missing_columns}")
        print(f"Available columns: {list(combined_employees.columns)}")

    # Create a new DataFrame with only the ZenGuide columns
    # This subset will be exported to Excel for import into Proofpoint
    zenguide_format = combined_employees[zenguide_columns]

    # Save to Excel file (ZenGuide can import from Excel)
    zenguide_format.to_excel(output_zenguide_path, index=False)
    print(f"✓ Saved ZenGuide format to: {output_zenguide_path}")
    print(f"  Records with ARCHIVE flag: {len(zenguide_format[zenguide_format['ARCHIVE'] == 'ARCHIVE'])}")

    # ========================================================================
    # Step 6: Create full data format (all columns) and save
    # ========================================================================

    # Save all columns plus the ARCHIVE flag we added
    # This provides a complete record of all changes
    combined_employees.to_excel(output_full_path, index=False)
    print(f"✓ Saved full employee data to: {output_full_path}")
    print(f"  Total records: {len(combined_employees)}")

    # Return the combined DataFrame in case main() needs it
    return combined_employees


def update_campaign_data(input_rolling_path, campaign_data_df, output_rolling_path):
    """
    Updates rolling 12-month phishing test statistics with new campaign click data.

    This function orchestrates the update process for the rolling 12-month file.
    It is called by main() after campaign data has been combined.

    Data Flow:
        input_rolling_path (existing rolling 12-month file)
            ↓
        Load into DataFrame
            ↓
        campaign_data_df (new campaign results, passed from combine_data_and_events())
            ↓
        Calls update_rolling_12_months() to:
        - Remove test columns outside 12-month window
        - Aggregate new clicks
        - Merge into existing data
            ↓
        Save updated rolling file to output_rolling_path

    Args:
        input_rolling_path (str): Path to existing rolling 12-month Excel file
                                 Example: "C:\output\Rolling_12_Month.xlsx"

        campaign_data_df (pd.DataFrame): Campaign data loaded from combine_data_and_events()
                                        Expected columns: Email Address, Primary Clicked, etc.

        output_rolling_path (str): Path where updated rolling file will be saved
                                  Example: "C:\output\Rolling_12_Month.xlsx"

    Example Usage:
        update_campaign_data(
            "C:\output\Rolling_12_Month.xlsx",
            campaign_data_df,
            "C:\output\Rolling_12_Month.xlsx"
        )
    """

    # ========================================================================
    # Step 1: Load existing rolling 12-month file (or create empty if first run)
    # ========================================================================

    print("\n=== STEP 4: Updating Rolling 12-Month Campaign Data ===")

    # Check if the rolling file already exists
    if os.path.exists(input_rolling_path):
        # File exists, load it into a DataFrame
        print(f"Loading existing rolling 12-month file: {input_rolling_path}")
        rolling_df = pd.read_excel(input_rolling_path)
        print(f"Loaded {len(rolling_df)} employee records with existing test history")

    else:
        # File doesn't exist (first run), create empty DataFrame with base columns
        print(f"No existing rolling file found at: {input_rolling_path}")
        print("Creating new rolling 12-month file structure...")

        # Create an empty DataFrame with just the base employee columns
        # On subsequent runs, this will be populated with actual employees
        rolling_df = pd.DataFrame(
            columns=["Email Address", "First Name", "Last Name"]
        )
        print("Created empty rolling DataFrame template")

    # ========================================================================
    # Step 2: Call update_rolling_12_months() to process the data
    # ========================================================================

    # update_rolling_12_months() performs three operations:
    # 1. Removes test columns outside 12-month rolling window
    # 2. Aggregates clicks from campaign_data_df
    # 3. Merges new click data into the rolling DataFrame
    # Returns updated rolling DataFrame ready to save
    updated_rolling = update_rolling_12_months(rolling_df, campaign_data_df)

    # ========================================================================
    # Step 3: Save updated rolling file
    # ========================================================================

    # Write the updated DataFrame to Excel file
    # This becomes the new rolling 12-month baseline for next run
    updated_rolling.to_excel(output_rolling_path, index=False)
    print(f"✓ Saved updated rolling 12-month file to: {output_rolling_path}")
    print(f"  Total employee records: {len(updated_rolling)}")
    print(f"  Test columns retained: {len([c for c in updated_rolling.columns if any(m in c for m in ['JAN', 'FEB', 'MAR', 'APR', 'MAY', 'JUN', 'JUL', 'AUG', 'SEP', 'OCT', 'NOV', 'DEC'])])}")


# ============================================================================
# MAIN() FUNCTION - Script Entry Point and Orchestrator
# ============================================================================

def main():
    """
    Main orchestration function that runs all data processing tasks in sequence.

    This is the entry point for the entire script. It calls the three main processing
    functions in the correct order, passing data between them as needed.

    Execution Flow:
        1. Validate that all input directories exist
        2. Create output directory if it doesn't exist
        3. Call combine_data_and_events() → merges event and data CSVs
        4. Call generate_zenguide_user_list() → identifies archived employees
        5. Call update_campaign_data() → updates rolling 12-month statistics
        6. Print summary of all completed tasks

    Data Flow Through main():
        INPUT DIRECTORIES
            ↓
        combine_data_and_events()
        ├─→ Loads from: INPUT_DIR_EVENTS, INPUT_DIR_DATA
        ├─→ Saves to: OUTPUT_COMBINED_EVENTS, OUTPUT_COMBINED_DATA
        └─→ Returns: campaign_events_full, campaign_data_full (DataFrames)
            ↓
        generate_zenguide_user_list()
        ├─→ Loads from: INPUT_DIR_ECD
        ├─→ Saves to: OUTPUT_EMPLOYEE_ZENGUIDE, OUTPUT_EMPLOYEE_FULL
        └─→ Returns: combined_employees (DataFrame)
            ↓
        update_campaign_data()
        ├─→ Loads from: INPUT_ROLLING_12_MONTH (if exists)
        ├─→ Uses data from: campaign_data_full (passed from step 1)
        ├─→ Saves to: OUTPUT_ROLLING_12_MONTH
        └─→ Returns: None (but file is updated)
            ↓
        COMPLETE - All files generated successfully

    Configuration Variables Used:
        - INPUT_DIR_EVENTS, INPUT_DIR_DATA, INPUT_DIR_ECD
        - INPUT_ROLLING_12_MONTH
        - OUTPUT_DIR and all OUTPUT_* paths
    """

    print("=" * 80)
    print("STARTING AUTOMATED EMPLOYEE & CAMPAIGN DATA PROCESSING")
    print("=" * 80)

    # ========================================================================
    # Validate Input Directories
    # ========================================================================

    # Before processing, verify that all required input directories exist
    # If they don't exist, the script will fail with a clear error message

    for dir_path, dir_name in [
        (INPUT_DIR_EVENTS, "Campaign Events Input"),
        (INPUT_DIR_DATA, "Campaign Data Input"),
        (INPUT_DIR_ECD, "Employee Lists Input")
    ]:
        if not os.path.exists(dir_path):
            raise FileNotFoundError(
                f"ERROR: {dir_name} directory not found!\n"
                f"Expected path: {dir_path}\n"
                f"Please verify the path exists and try again."
            )

    # ========================================================================
    # Create Output Directory
    # ========================================================================

    # If the output directory doesn't exist, create it
    # This prevents "directory not found" errors when trying to save files
    if not os.path.exists(OUTPUT_DIR):
        os.makedirs(OUTPUT_DIR)
        print(f"Created output directory: {OUTPUT_DIR}")

    # ========================================================================
    # Task 1: Combine Campaign Events and Data Files
    # ========================================================================

    # Call combine_data_and_events() which:
    # 1. Reads all CSV files from INPUT_DIR_EVENTS folder
    # 2. Reads all CSV files from INPUT_DIR_DATA folder
    # 3. Combines each category into unified files
    # 4. Saves to OUTPUT_COMBINED_EVENTS and OUTPUT_COMBINED_DATA
    # 5. Returns both DataFrames for use in next task
    campaign_events_full, campaign_data_full = combine_data_and_events(
        INPUT_DIR_EVENTS,
        INPUT_DIR_DATA,
        OUTPUT_COMBINED_EVENTS,
        OUTPUT_COMBINED_DATA
    )

    # ========================================================================
    # Task 2: Generate ZenGuide User List
    # ========================================================================

    # Call generate_zenguide_user_list() which:
    # 1. Finds old and new employee files in INPUT_DIR_ECD
    # 2. Compares them to identify archived (departed) employees
    # 3. Creates ZenGuide-formatted file (6 columns) for import to Proofpoint
    # 4. Creates full-data file (all columns) with ARCHIVE flags
    # 5. Returns combined employee list
    combined_employees = generate_zenguide_user_list(
        INPUT_DIR_ECD,
        OUTPUT_EMPLOYEE_ZENGUIDE,
        OUTPUT_EMPLOYEE_FULL
    )

    # ========================================================================
    # Task 3: Update Rolling 12-Month Campaign Data
    # ========================================================================

    # Call update_campaign_data() which:
    # 1. Loads existing rolling 12-month file (if exists)
    # 2. Removes test columns outside 12-month rolling window
    # 3. Aggregates new clicks from campaign_data_full (from Task 1)
    # 4. Merges new click data into rolling file
    # 5. Saves updated rolling file
    update_campaign_data(
        INPUT_ROLLING_12_MONTH,
        campaign_data_full,
        OUTPUT_ROLLING_12_MONTH
    )

    # ========================================================================
    # Script Complete - Print Summary
    # ========================================================================

    print("\n" + "=" * 80)
    print("SCRIPT EXECUTION COMPLETE!")
    print("=" * 80)
    print("\nGenerated Output Files:")
    print(f"  1. Campaign Events (combined): {OUTPUT_COMBINED_EVENTS}")
    print(f"  2. Campaign Data (combined): {OUTPUT_COMBINED_DATA}")
    print(f"  3. ZenGuide User List: {OUTPUT_EMPLOYEE_ZENGUIDE}")
    print(f"  4. Full Employee Data: {OUTPUT_EMPLOYEE_FULL}")
    print(f"  5. Rolling 12-Month Stats: {OUTPUT_ROLLING_12_MONTH}")
    print("\nAll files have been successfully processed and saved!")
    print("=" * 80 + "\n")


# ============================================================================
# Script Execution
# ============================================================================

if __name__ == "__main__":
    """
    This block only runs if the script is executed directly (not imported as a module).
    
    It calls main() to start the data processing pipeline.
    Any unhandled errors will print to the console for debugging.
    """

    try:
        # Call the main orchestration function
        main()

    except FileNotFoundError as e:
        # Handle missing file/directory errors
        print(f"\n❌ FILE NOT FOUND ERROR:\n{e}")

    except ValueError as e:
        # Handle value/data format errors
        print(f"\n❌ VALUE ERROR:\n{e}")

    except Exception as e:
        # Catch any other unexpected errors
        print(f"\n❌ UNEXPECTED ERROR:\n{e}")
        import traceback
        traceback.print_exc()
