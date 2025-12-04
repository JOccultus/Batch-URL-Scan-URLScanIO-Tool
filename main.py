#49 66 20 69 74 20 77 6f 72 6b 73 2c 20 4a 6f 65 20 70 72 6f 62 61 62 6c 79 20 77 72 6f 74 65 20 69 74 2e 20 49 66 20 69 74 20 64 6f 65 73 6e 27 74 20 77 6f 72 6b 2c 20 4a 6f 65 20 64 65 66 69 6e 69 74 65 6c 79 20 77 72 6f 74 65 20 69 74 2e

# URL Data Enricher

# imports
import xlsxwriter # for Excel manipulation
import requests # for API connection
import time # for sleep time
import pandas as pd # for data manipulation
import json # for JSON manipulation
import datetime # for cache naming purposes
from pathlib import Path # for file manipulation
import tkinter as tk # for GUI
from tkinter import messagebox, filedialog, simpledialog, ttk # for communication with the user


# globals
API_KEY = None  # empty variable to store user API key
INPUT_FILE = None # empty variable to hold path of txt file of URLs
OUTPUT_DIRECTORY = None # empty variable to hold path of desired output directory
OUTPUT_FILE = None # empty variable to hold path of final Excel file
HEADERS = None


def init_progress_bar(root, total):
    """
    Creates a popup window with a progress bar and status label.

    Arguments:
        root (tk.Tk): the root tk.Tk() object
        total (int): the total number of widgets

    Returns:
        popup (tk.Tk): the popup window
        progress (tk.Progressbar): the progress bar widget
        label (tk.Label): the label widget
    """
    popup = tk.Toplevel(root)
    popup.title("Scanning in Progress...")
    popup.geometry("400x150")
    popup.protocol("WM_DELETE_WINDOW", lambda: None)  # disable close button so user can't kill it

    # center UI elements (yes bro I'm lazy but I still have OCD)
    x = root.winfo_x()
    y = root.winfo_y()
    popup.geometry(f"+{x + 50}+{y + 50}")

    # label
    label = tk.Label(popup, text="Running...", font=("Arial", 10))
    label.pack(pady=20)

    # progress bar
    progress = ttk.Progressbar(popup, orient="horizontal", length=300, mode="determinate", maximum=total) # 'maximum' is the total number of URLs
    progress.pack(pady=10)

    return popup, progress, label


def smart_sleep(seconds, root):
    """
    Tricks Windows to allow program to wait for time to pass without freezing interface.

    Arguments:
        seconds (int): the number of seconds to wait
        root (tk.Tk): the root tk.Tk() object
    """
    ms = int(seconds * 10) # convert to milliseconds
    for _ in range(ms): # runs loop
        time.sleep(0.1) # micronap
        root.update() # to avoid Windows treating it as Not Responding


def scan_url(url):
    """
    Submits a URL to scan and returns the UUID.

    Arguments:
        url (str) -- URL to scan

    Returns:
        uuid (str) -- UUID of the submitted URL
            OR
        None (None) -- If unsuccessful, return None
    """
    try:
        data = {"url": url, "visibility": "unlisted"} # don't list searched URLs on public homepage
        response = requests.post('https://urlscan.io/api/v1/scan/', headers=HEADERS, json=data) # send post request
        if response.status_code == 200: # success
            return response.json()['uuid'] # grab UUID to check for results later
        else: # (rejected API key, rate limit, etc)
            return None # indicate failure
    except Exception as e: # broad error catching
        return None # indicate failure


def get_result(uuid, root):
    """
    Polls the result API until the scan is ready.

    Arguments:
        uuid (str) -- UUID of the submitted URL
        root (tk.Tk): the root tk.Tk() object

    Returns:
        result (dict) -- JSON object of the result
            OR
        None (None) -- If unsuccessful, return None
    """
    result_url = f"https://urlscan.io/api/v1/result/{uuid}/"
    attempts = 0 # initial counter set
    max_attempts = 10 # limit for attempts

    while attempts < max_attempts: # try 10 times
        smart_sleep(5, root)  # naps to allow scan to retieive data, but also redraws window
        response = requests.get(result_url) # check status
        if response.status_code == 200: # success
            return response.json() # retrieve data and return
        elif response.status_code == 404: # not ready yet
            pass # let loop continue and retry
        else: # critical error (403, 500, etc)
            return None # indicate failure
        attempts += 1 # iterate attempts
    return None # indicate timeout failure


def process_batch(root, timestamp, blackbox_file, errors_file):
    """
    Reads the file and creates a list of URLs that need to be scanned.
    Writes the list of URLs to a JSON file for caching purposes, with each file uniquely named by timestamp.

    Arguments:
        root (tk.Tk): root tk.Tk
        timestamp (datetime.datetime): timestamp of current time in YYYY-MM-DD HH:MM:SS
        blackbox_file (str): path to blackbox file (JSON)
        errors_file (str): path to error logging file (.txt)

    Returns:
        dfs (dict{'str: Pandas DataFrame}) -- dictionary of DataFrames, each containing enrichment data, and meant to be written to individual Excel sheets.
    """
    with open(INPUT_FILE, 'r') as file: # open file
        raw_lines = [line.strip() for line in file if line.strip()] # read file and strip whitespace

    target_urls = sorted(list(set(raw_lines))) # convert to set (removes dupes), then back to list

    popup, progress, label = init_progress_bar(root, len(target_urls))

    all_scan_data= [] # empty list to hold enrichment data
    for i, url in enumerate(target_urls, 1): # for each url
        # progress bar
        label.config(text=f"Scanning [{i}/{len(target_urls)}]:\n{url}")
        progress['value'] = i
        root.update() # to avoid freezing the GUI

        try:
            uuid = scan_url(url) # submit url and grab UUID
            if not uuid: # unable to get UUID
                raise Exception("API submission failed.") # log error

            data = get_result(uuid, root) # retreive data associated with UUID
            if not data: # unable to get enrichment data
                raise Exception("Data retrieval timed out.") # log error

            data['Input URL'] = url # add the original input URL to the data for tracking
            all_scan_data.append(data) # add entry of all data associated with specific url to list

            # blackbox write every 5 URLs
            is_last_item = (i == len(target_urls)) # determine length of list
            if i % 5 == 0 or is_last_item: # every 5 URLs
                with open(blackbox_file, 'w') as f: # open JSON file to write
                    json.dump(all_scan_data, f, indent=4) # rewrite JSON with current list

        except Exception as e: # broad error catching
            clean_error = str(e).replace('\n', ' ').replace('|', '-') # conversion of exception to string without newlines or pipes
            err_time = datetime.datetime.now().strftime("%Y-%m-%d_%H-%M-%S") # capture current time
            error_msg = f"Failed: {url} | [{err_time}] | Reason: {clean_error}\n" # string of error
            with open(errors_file, "a") as f: # open error log txt file to append
                f.write(error_msg) # write to error file
            time.sleep(2)  # delay before pinging API to avoid rate limit
            continue # continue processing

    progress.destroy() # close progress bar

    dfs = {}
    if not all_scan_data: return dfs

    # data that appears once per scan / name of Excel sheets
    single_keys = {
        'page': 'Page Data',
        'verdicts': 'Verdicts',
        'lists': 'Lists',
        'meta': 'Meta and Wappa',
        'stats': 'Stats'
    }

    # 1 row per scan data
    data_single_keys = {
        'timing': 'Timing'
    }

    # 2+ rows per scan data
    data_multi_keys = {
        'requests': 'HTTP Requests',
        'cookies': 'Cookies',
        'console': 'Console Log',
        'links': 'Page Links',
        'globals': 'JS Globals'
    }

    row_storage = {name: [] for name in list(single_keys.values()) + list(data_single_keys.values()) + ['Overview']} # list to hold dictionaries for single-row data
    df_storage = {name: [] for name in data_multi_keys.values()} # list to hold DataFrames for multi-row data

    for scan in all_scan_data:
        # extract constants to use as primary / foreign keys
        uuid = scan.get('task', {}).get('uuid', 'Unknown')
        url = scan.get('Input URL')

        # task / Overview
        if 'task' in scan:
            flat = pd.json_normalize(scan['task']).to_dict(orient='records')[0] # flattens nested JSON
            flat['URL'] = url # used for IDing the rows
            row_storage['Overview'].append(flat) # add to list

        # top level singles
        for key, sheet in single_keys.items():
            if key in scan: # determine if key was found in response
                flat = pd.json_normalize(scan[key]).to_dict(orient='records')[0]
                flat['UUID'] = uuid
                flat['URL'] = url
                row_storage[sheet].append(flat)

        # other data
        if 'data' in scan:
            d = scan['data']

            # singles data
            for key, sheet in data_single_keys.items():
                if key in d:
                    flat = pd.json_normalize(d[key]).to_dict(orient='records')[0]
                    flat['UUID'] = uuid
                    flat['URL'] = url
                    row_storage[sheet].append(flat)

            # multis data
            for key, sheet in data_multi_keys.items():
                if key in d and d[key]:  # early check
                    df = pd.json_normalize(d[key]) # converts list of 50 items into DataFrame with 50 rows
                    df.insert(0, 'UUID', uuid) # insert UUID column at front of df
                    df.insert(1, 'URL', url) # insert URL column right next to UUID column
                    df_storage[sheet].append(df)

    # process single rows
    for sheet, rows in row_storage.items():
        if rows:
            sort_key = 'URL' if sheet == 'Overview' else 'UUID'
            dfs[sheet] = finalize_df(pd.DataFrame(rows), sort_key)

    # process mutli-rows
    for sheet, df_list in df_storage.items():
        if df_list:
            big_df = pd.concat(df_list, ignore_index=True)
            dfs[sheet] = finalize_df(big_df, 'UUID')

    return dfs


def finalize_df(df, sort_col='UUID'):
    """
    Cleans and sorts passed in DataFrame.

    Arguments:
         df (pandas.DataFrame) -- DataFrame to clean
         sort_col (str) -- column name to sort by

    Returns:
        df (pandas.DataFrame) -- cleaned DataFrame
    """
    df.dropna(axis=1, how='all', inplace=True) # drop empty columns
    df.columns = df.columns.str.upper() # uppercase column names
    df = df.loc[:, ~df.columns.duplicated()] # dedupe columns
    cols = [column for column in df.columns if column in ['UUID', 'URL']] + [c for c in df.columns if c not in ['UUID', 'URL']] # move UUID and URL columns to the front
    df = df[cols].copy() # edit the copy
    if sort_col in df.columns: df.sort_values(by=sort_col, inplace=True) # sort columns
    # fix lists so excel doesn't go crazy
    for col in df.columns:
        if df[col].dtype == object:
            df[col] = df[col].apply(lambda x: ", ".join(map(str, x)) if isinstance(x, list) else x)
    return df


def set_configuration(root):
    """
    Sets the global API_KEY and ROOT_DIRECTORY via user prompts.
    Exit the program immediately if the user cancels either prompt.

    Returns:
        {bool} -- True if successful, False otherwise.
    """
    global API_KEY, INPUT_FILE, OUTPUT_DIRECTORY, HEADERS # declare globals that will be modified

    # set directory
    messagebox.showinfo(
        "Setup Step 1 / 3",
        "Select the .txt file containing your URLs.",
        parent=root
    )
    file_path = filedialog.askopenfilename(
        title="Select URL List",
        filetypes=[
            ("Text Files", "*.txt"),
            ("All Files", "*.*")
        ],
        parent=root
    )
    # if user hits cancel
    if not file_path:
        messagebox.showerror(
            "No File Selected",
            "No file was selected. This program will now exit.",
            parent=root
        )
        return False # indicate failure

    # ask user for API key
    key_input = simpledialog.askstring(
        "Setup Step 2 / 3",
        "Enter your API Key:",
        parent=root
    )
    # if user hits Cancel or left it blank
    if not key_input:
        messagebox.showerror(
            "No API Key",
            "API Key is required to proceed; otherwise URL Scan IO has strict rate limits. This program will now exit.",
            parent=root
        )
        return False # indicate failure

    # set output directory
    messagebox.showinfo(
        "Setup Step 3 / 3",
        "Select the folder where reports should be saved.",
        parent=root
    )
    output_directory = filedialog.askdirectory(
        title="Select Output Folder",
        parent=root
    )
    if not output_directory:
        messagebox.showerror(
            "No Folder Selected",
            "No output folder selected. This program will now exit.",
            parent=root)
        return False # indicate failure

    # successful configuration, so set globals
    API_KEY = key_input  # set the API key
    INPUT_FILE = Path(file_path)  # set input file
    OUTPUT_DIRECTORY = Path(output_directory)
    HEADERS = {
        'API-Key': API_KEY,
        'Content-Type': 'application/json'
    }
    return True # indicate success


def test_connection(root):
    """
    Tests connection to the specific API.

    Returns:
        {bool} -- True if successful, False otherwise.
    """
    messagebox.showinfo(
        "Testing Connection",
        "Testing connection to API. Click OK to continue.",
        parent=root
    )
    try:
        reachout = requests.get("https://urlscan.io/api/v1/", timeout=5)
        if reachout.status_code in [200, 401, 403, 404]: # assume 401 is success because it means we reached the server
            # success dialog
            messagebox.showinfo(
                "Conncection Succeeded!",
                "Connection was successful. Click OK to continue.",
                parent=root
            )
            return True # indicate success
    except requests.RequestException as e:
        # error dialog
        messagebox.showerror(
            "Connection Failed",
            f"Could not reach API.\n\nError: {e}",
            parent = root
        )
        return False # indicate failure


def main():
    """
    Main function. Obviously.
    """
    root = tk.Tk()  # start main UI engine
    root.withdraw()  # hide the root window

    messagebox.showinfo(
        "Batch URL Scan Tool!",
        "Welcome to Batch URL Scan Tool!\nThis program will ask for your API, ask you to specify a .txt file containing URLs, and will take care of the rest.\nIt will create a nice little Excel file with all the results for you to peruse.",
        parent=root
    )

    try:
        if test_connection(root) and set_configuration(root): # if API connects and config is successful
            # update dialog
            messagebox.showinfo(
                "Starting Scan",
                "Sending URLs to be scanned.",
                parent=root
            )

            # create unique filenames for each run
            global OUTPUT_FILE  # declare globals to be modified
            timestamp = datetime.datetime.now().strftime("%Y-%m-%d_%H-%M-%S")  # current time string
            OUTPUT_FILE = OUTPUT_DIRECTORY / f"URL Scan Report {timestamp}.xlsx"  # name Excel file
            blackbox_file = OUTPUT_DIRECTORY / f"URL_cache_{timestamp}.json"  # name blackbox JSON file
            errors_file = OUTPUT_DIRECTORY / f"URL Scan Errors.txt"  # name error logging file
            dfs = process_batch(root, timestamp, blackbox_file, errors_file) # process urls

            if dfs:
                with pd.ExcelWriter(OUTPUT_FILE, engine='xlsxwriter') as writer:
                    for sheet_name, df in dfs.items():
                        df.to_excel(writer, sheet_name=sheet_name, startrow=1, header=False, index=False) # write data, skip headers

                        # Excel formatting
                        worksheet = writer.sheets[sheet_name] # get current worksheet
                        (max_row, max_col) = df.shape # determine dimensions of DataFrame
                        column_settings = [{'header': col} for col in df.columns] # create Headers
                        # create table
                        worksheet.add_table(0, 0, max_row, max_col - 1, {
                            'columns': column_settings,
                            'style': 'Table Style Medium 2',
                            'name': f"Table_{sheet_name.replace(' ', '_')}"
                        })
                        # auto-width columns
                        for i, col in enumerate(df.columns):
                            max_len = max(df[col].astype(str).map(len).max(), len(str(col))) + 2
                            if max_len > 50: max_len = 50
                            worksheet.set_column(i, i, max_len)

                # success dialog
                messagebox.showinfo(
                    "Successful Run!",
                    f"Your completed Excel file has been created at:\n{OUTPUT_FILE}",
                    parent=root
                )
            else:
                messagebox.showerror(
                    "No Results Found!",
                    "The program was unable to retrieve any results.",
                    parent=root
                )
    except Exception as e: # broad error catching
        # error dialog
        messagebox.showerror(
            "Unexpected Error!",
            f"Ran into unexpected error:\n{e}",
            parent=root
        )
    finally:
        root.destroy() # destroy GUI window

if __name__ == "__main__":
    main()