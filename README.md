49 66 20 69 74 20 77 6f 72 6b 73 2c 20 4a 6f 65 20 70 72 6f 62 61 62 6c 79 20 77 72 6f 74 65 20 69 74 2e 20 49 66 20 69 74 20 64 6f 65 73 6e 27 74 20 77 6f 72 6b 2c 20 4a 6f 65 20 64 65 66 69 6e 69 74 65 6c 79 20 77 72 6f 74 65 20 69 74 2e

# Batch URL Scan URLScanIO Tool
## Tool to take list of URLs and run them through URLScanIO and export results to Excel workbook.


##### IMPORTANT NOTES:
* URLs have to be entered into a .txt file
* URLs have to be separated by newline character
* URLScanIO API key is needed


### How this works (logically):
1. Creates TK engine, and displays few informative message boxes.
2. Tests API connection.
3. Queries user for source file (.txt where URLs are stored), API Key, and directory to save final Excel file (.xlsx) to. If any of these 3 are missing, early exit from program.
4. Creates TK window with progress bar and label showing which URL has been submitted.
5. Retrieves JSON data and flattens it into DataFrames.
6. Writes DataFrames to Excel.
7. Formats Excel sheets and creates tables etc.
8. Bro just read my code I'm really good at commenting.
