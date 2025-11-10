"""
This file is used to compare the old PhishingEmailBOT report to the new and create the ENTERPRISE - CSV file used to
add new and ARCHIVE old users in Proofpoint ZenGuide.

This will compare the old and new files, create the ENTERPRISE - CSV that only has 6 columns, and create the ENTERPRISE - FULL DATA - CSV
as well.
"""

import os
import re
from datetime import datetime
from typing import Dict, List, Tuple

import pandas as pd

# ============================================================
#                  Configuration Constants
# ============================================================

EMAIL_KEY = "EMAIL"

PRIMARY_CLICK_KEY = "Primary Clicked"

INPUT_EVENTS = "The folder containing campaign events files"
INPUT_DATA = "The folder containing campaign data files"
INPUT_ECD = "The folder containing the old and new ECD user files"

OUTPUT_DIR = "The folder where all output files will go after the script runs"
OUTPUT_COMBINED_EVENTS = os.path.join(OUTPUT_DIR, "Campaign_Events_Full.csv")
OUTPUT_COMBINED_DATA = os.path.join(OUTPUT_DIR, "Campaign_Data_Full.csv")
# NOTE: Think about renaming OUTPUT_EMPLOYEE_ARCHIVE
OUTPUT_EMPLOYEE_ARCHIVE = os.path.join(OUTPUT_DIR, "Employee_Archive_Report.xlsx")


def combine_data_and_events(folder_path, output_path):
    pass


# TODO: Create an empty list to hold DataFrames
df_data_events = []

# TODO: Loop though all .xlsx or .csv files in folder_path

# TODO: Use pd.read_excel() or pd.read_csv() to read each into a DataFrame

# TODO: Append each DataFrame to the list

# TODO: Concatentae them all using pd.concad()

# TODO: Write to a single output_path file.


def generate_zenguide_user_list(old_file, new_file, output_path):
    pass


# TODO: Read both files using pd.read_excel() or pd.read_csv()

# TODO: Normalize key columns like EMAIL (trim, lowercase)

# TODO: Performa an ???outer merge??? on EMAIL to combine all users

# TODO: Add a new column "ARCHIVE" if EMAIL is only on the old list -> "ARCHIVE" added to column


def update_campaign_data(main_file, raw_click_file, output_path):
    pass


# TODO: Determine inputs like main_file, raw_click_file, and output_path

# TODO: Read excel files into DataFrames

# TODO: Identify all test columns in main_file (pattern match, RegEx, e.g. NOV-1 25[MON-T YY])

# TODO: Parse test names to extract dates (could also use timestamps from delivery or click) datetime.strptime()

# TODO: Sort tests by date to determine oldest test

# TODO: Drop any columns outside of a rolling 12 month period. Typically droppoing oldest test [Nov 2024 T1 no longer counts in Nov 2025 T2]

# TODO: Process raw_click_file, group by EMAIL, Primary Clicked == True as 1, Create new column for new test

# TODO: Merge new test data into the main DataFrame.
# NOTE: We may want to think about adding SQL db to have all history and create views from that

# TODO: Save and update the file to the output_path

# TODO: Create main() that calls other functions
# TODO:  combine_data_and_events
# TODO:  generate_zenguide_user_list
# TODO:  update_campaign_data
# TODO: Use print statements to show when where each file is exported.


"TESTING12345"
