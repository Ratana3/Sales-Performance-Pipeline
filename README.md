📊 Cambodia Sales Intelligence Pipeline

An automated data pipeline built in Python to clean, transform, and aggregate messy multi-city retail transaction logs into styled, executive-ready spreadsheet analytics.

⚡ What the Pipeline Achieves

- Fixes Messy Data: Automatically removes duplicate rows, trims accidental text spaces, and fills empty numeric fields safely to protect database totals.
- Solves Logging Typos: Uses custom conditional logic to automatically fix point-of-sale data entry errors (such as remapping misplaced Pub Street sales data back to Siem Reap).
- Tracks Team Performance: Compresses 520 rows of random data into a clear sales representative map, highlighting top earners and exposing margin profit leakage from over-discounting.
- Monitors Product Concentration: Calculates the exact revenue weight and volume share for each product category, ensuring the business faces zero inventory risk.

  🗂️ Inside the Finished Excel File

The pipeline automatically processes your raw .csv database log and exports the results across four structured, professional workbook sheets:

1. Master Records: The completely cleaned, validated transaction baseline with calculated net revenues and discount metrics attached.
2. Store Performance: A high-level scorecard ranking your retail outlets by total gross volume and final net cash margins.
3. Sales Rep Analysis: An auditing sheet that tracks team sales metrics and calculates total margin dollars lost on price drops.
4. Product Portfolio: A clean distribution table identifying product category trends and revenue weights.

⚙️ How to Run the Project in Visual Studio Code

1. Initialize Environment & Open Folder

- Open your Visual Studio Code software program.
- Navigate to the top toolbar menu and select File > Open Folder...
- Choose your Sales-Performance-Pipeline directory folder to load the workspace.
- Ensure that your raw database file (520_rows_datas.csv) and the main script (run_pipeline.py) are sitting side-by-side inside your left Explorer sidebar.

2. Verify Your Python Terminal Workspace

- Open the built-in VS Code terminal panel by pressing the `Ctrl + `` keys together (or by selecting Terminal > New Terminal from the top menu options).
- Install the required open-source data processing libraries directly inside the terminal window: pip install pandas openpyxl numpy

3. Run the Automation Script

- Execute the processing framework by clicking the Play ▶ button in the top-right corner of your screen, or run this custom command in the terminal: python run_pipeline.py
- Expected Output Generated: 520_rows_datas.xlsx (The multi-tab navy styled workbook file will appear instantly inside your left VS Code folder sidebar).

Developed by Sopheak Ratana | MIS Analyst Portfolio Project
