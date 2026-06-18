""" Area ratio post-processing"""


# ------------------------------Imports--------------------------------------

# Import the necessary libraries
import subprocess
import sys
import os

#check if required 3rd party packages are installed...install if not
def install_packages(): 
    required = ["tkinter", "tkfilebrowser", "pandas", "numpy", "matplotlib", "scipy", "os", "openpyxl", "win32api", "win32com.client", "math"]
    for package in required:
        try:
            __import__(package)
        except ImportError:
            subprocess.check_call([sys.executable, "-m", "pip", "install", package])

install_packages()

import tkinter as tk
from tkinter import filedialog, messagebox
import tkfilebrowser as tkf # using this instead of tkinter bc it allows for opening of multiple files and folders 
import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
from scipy import signal 
from scipy.optimize import curve_fit
import os
import csv
import math 
import openpyxl
import win32api
import win32com.client
#from win32com.client import pywin32
#import pywin32
from openpyxl import Workbook, load_workbook

#------------------------------------------------------------------
#                       Functions 
#------------------------------------------------------------------

# --------------- Input and Output Functions ----------------------

def select_raw_data_files():
    try:
        # Open file explorer and allow user to select files ending with the term 'rawData'
        file_paths = tkf.askopenfilenames(
            title="Select raw data files",
            filetypes=[("CSV Files", "*rawData.csv")]
        )
        if file_paths:  # If files were selected
            print(f"Selected files: {file_paths}")
            messagebox.showinfo("Files Selected", f"You selected:\n{file_paths}")
            return file_paths
        else:
            print("No files selected.")
    except Exception as e:
        messagebox.showerror("Error", f"An error occurred: {e}")

def read_raw_data_to_df(file_path): 
    try:
        # Read CSV into DataFrame
        df = pd.read_csv(file_path, skiprows=[0,1,2]) # skips first 3 rows that contain model number ect.
        print(f"Successfully loaded CSV: {file_path}")
        print(df.head())  # Show first 5 rows
        return df
    except pd.errors.EmptyDataError:
        messagebox.showerror("Error", "The selected CSV file is empty.")
    except pd.errors.ParserError:
        messagebox.showerror("Error", "The selected file is not a valid CSV.")
    except Exception as e:
        messagebox.showerror("Error", f"An unexpected error occurred:\n{e}")

    return None

def select_save_folder():
    try: 
        folder_path = tkf.askopendirname(
            title = 'Select folder to save results'
        )
        if folder_path:
            print (f"Selected folder: {folder_path}")
            return folder_path
        else: 
            print("No folder selected")
    except Exception as e:
        messagebox.showerror("Error", f"An error occurred: {e}")

def save_to_excel(save_folder_path, excel_file,
                  sensor_number,
                  raw_data_filename,
                  QF,
                  AR,
                  set_RF_AR,
                  PM,
                  RF,
                  scan_index,
                  index_i,
                  scans
                  ):

    import os
    from openpyxl import Workbook, load_workbook

    excel_path = os.path.join(save_folder_path, excel_file)

    # -----------------------------
    # CREATE OR LOAD WORKBOOK (SAFE)
    # -----------------------------
    if os.path.exists(excel_path):
        try:
            wb = load_workbook(excel_path)
        except Exception:
            # corrupted or not real xlsx → recreate
            os.remove(excel_path)
            wb = Workbook()
            wb.remove(wb.active)
    else:
        wb = Workbook()
        wb.remove(wb.active)

    # -----------------------------
    # PROCESSED DATA SHEET
    # -----------------------------
    if "Processed Data" in wb.sheetnames:
        ws_proc = wb["Processed Data"]
    else:
        ws_proc = wb.create_sheet("Processed Data")

    # check that headers exist
    if ws_proc.max_row == 1 and all(cell.value is None for cell in ws_proc[1]):
        ws_proc.delete_rows(1)
        ws_proc.append([
            "Index",
            "Sensor Number", "Reader Filename", 
            "Scan Number",
            "Area Ratio", "QF",
            "Fixed RF Area Ratio (6 Trapezoids)", "PM", "RF"
        ])

    # -----------------------------
    # WRITE PROCESSED DATA
    # -----------------------------
    for i_row in range(scans):
        ws_proc.append([
            index_i,
            sensor_number,
            raw_data_filename,
            scan_index[i_row],
            AR[i_row],
            QF,
            set_RF_AR[i_row],
            PM[i_row],
            RF[i_row]
        ])

    # -----------------------------
    # SAVE
    # -----------------------------
    wb.save(excel_path)

def save_to_csv(save_folder_path, processed_filename, raw_data_filename,
                time_stamp, PM, RF,
                AR, CPP_AR, QF, Load, 
                scans,
                write_header=False):



    processed_path = os.path.join(save_folder_path, processed_filename)

    # ---- Processed Data ----
    with open(processed_path, mode="a", newline="") as file:
        writer = csv.writer(file)

        if write_header:

            writer.writerow(['Raw Data Filename'])
            writer.writerow([raw_data_filename])
            writer.writerow([]) # empty row for spacing
            writer.writerow([
                "Time Stamp", "Peak Magnitude", "Resonance Frequency (MHz)", "Area Ratio", "CPP Area Ratio",
                "Reader QF", "Reader Load (N)"
            ])

        for i in range(scans):
            writer.writerow([
                time_stamp[i],
                PM[i],
                RF[i],
                AR[i],
                CPP_AR[i],
                QF[i],
                Load[i]
            ])



# --------------- Data Processing Functions ----------------------

# smoothing window - currently used in calc q factor 
def savitzky_golay_5(data, i, scan_points):
    if i < 2 or i > scan_points - 3:
        return data[i]

    val = (
        -3.0 * data[i - 2]
        + 12.0 * data[i - 1]
        + 17.0 * data[i]
        + 12.0 * data[i + 1]
        - 3.0 * data[i + 2]
    ) / 35.0

    return float(val)

def calculate_q_factor(frequencies, imaginary):
    
    imaginary = np.asarray(imaginary)
    frequencies = np.asarray(frequencies)
    scan_points = len(imaginary)

    imaginary_abs = np.abs(imaginary) #current firmware uses the abs of the imaginary curve to calculae q factor 

    # 5 point smoothing applied to magnitude data
    smoothed_mag = np.zeros(scan_points)

    for i in range(scan_points):
        smoothed_mag[i] = savitzky_golay_5(imaginary_abs, i, scan_points)

    # Find peak
    peak_index = -1
    peak = -1e9

    for i in range(scan_points):
        if smoothed_mag[i] > peak:
            peak = smoothed_mag[i]
            peak_index = i

    if peak_index == -1:
        peak_magnitude = 0.0
    else:
        peak_magnitude = peak

    # Return null if no peak found
    if peak_index == -1:
        sensor_detect = False
        return -1.0, sensor_detect, peak_magnitude

    # Get resonance frequency
    f_resonance = frequencies[peak_index]

    fit_range = 5
    lower = max(0, peak_index - fit_range)
    upper = min(scan_points - 1, peak_index + fit_range)

    if upper - lower < 3:
        sensor_detect = False
        return -1.0, sensor_detect, peak_magnitude

    # Fit quadratic function to resonance profile
    N = upper - lower + 1

    X = np.zeros((N, 3))
    y = np.zeros(N)

    for i in range(N):
        f = frequencies[lower + i]
        X[i, 0] = f * f
        X[i, 1] = f
        X[i, 2] = 1.0
        y[i] = smoothed_mag[lower + i]

    coeffs, *_ = np.linalg.lstsq(X, y, rcond=None)

    a = coeffs[0]
    b = coeffs[1]
    c = coeffs[2]

    peak_mag = a * f_resonance * f_resonance + b * f_resonance + c
    mag_3db = peak_mag / np.sqrt(2.0)

    # Find 3 dB crossing indices
    left_points = []
    right_points = []

    for i in range(peak_index):
        if smoothed_mag[i] <= mag_3db:
            left_points.append(i)

    for i in range(peak_index, scan_points):
        if smoothed_mag[i] <= mag_3db:
            right_points.append(i)

    if len(left_points) < 3 or len(right_points) < 3:
        sensor_detect = False
        return -1.0, sensor_detect, peak_magnitude

    # Linear fit on last 3 left points
    X_low = np.zeros((3, 2))
    y_low = np.zeros(3)

    for i in range(3):
        idx = left_points[len(left_points) - 3 + i]
        X_low[i, 0] = frequencies[idx]
        X_low[i, 1] = 1.0
        y_low[i] = smoothed_mag[idx]

    coeffs_low, *_ = np.linalg.lstsq(X_low, y_low, rcond=None)

    m_low = coeffs_low[0]
    c_low = coeffs_low[1]

    f_lower = (mag_3db - c_low) / m_low

    # Linear fit on first 3 right points
    X_high = np.zeros((3, 2))
    y_high = np.zeros(3)

    for i in range(3):
        idx = right_points[i]
        X_high[i, 0] = frequencies[idx]
        X_high[i, 1] = 1.0
        y_high[i] = smoothed_mag[idx]

    coeffs_high, *_ = np.linalg.lstsq(X_high, y_high, rcond=None)

    m_high = coeffs_high[0]
    c_high = coeffs_high[1]

    f_higher = (mag_3db - c_high) / m_high

    # Calculate Q-factor
    q_factor = f_resonance / (f_higher - f_lower)

    # Hard-coded bounds
    if 5 < q_factor < 60:
        sensor_detect = True
        return q_factor
    else:
        sensor_detect = False
        return -1.0

'''
def calculate_q_factor_curve_fit(frequency, magnitude):
    """Calculate Q factor using curve fitting method."""
    frequency = np.asarray(frequency, dtype=float)
    magnitude = np.asarray(magnitude, dtype=float)

    if len(frequency) < 7:
        return np.nan, np.nan, np.nan, np.nan

    peak_idx = int(np.argmax(magnitude))

    def poly2(x, a, b, c):
        return a * x ** 2 + b * x + c

    def linear(x, m, c):
        return m * x + c

    fit_range = 6
    start_idx = max(0, peak_idx - fit_range)
    end_idx = min(len(frequency), peak_idx + fit_range)

    if end_idx - start_idx < 4:
        return np.nan, np.nan, np.nan, np.nan

    try:
        popt, _ = curve_fit(poly2, frequency[start_idx:end_idx], magnitude[start_idx:end_idx])
    except Exception:
        return np.nan, np.nan, np.nan, np.nan

    a, b, _ = popt
    if a >= 0:
        return np.nan, np.nan, np.nan, np.nan

    f_resonance = -b / (2 * a)
    peak_mag = poly2(f_resonance, *popt)
    mag_3db = peak_mag / np.sqrt(2)

    left_points  = magnitude[:peak_idx] <= mag_3db
    right_points = magnitude[peak_idx:] <= mag_3db

    if np.sum(left_points) < 3 or np.sum(right_points) < 3:
        return np.nan, peak_mag, f_resonance, np.nan

    lower_idx  = np.where(left_points)[0][-3:]
    higher_idx = np.where(right_points)[0][:3] + peak_idx

    try:
        popt_low,  _ = curve_fit(linear, frequency[lower_idx],  magnitude[lower_idx])
        popt_high, _ = curve_fit(linear, frequency[higher_idx], magnitude[higher_idx])
    except Exception:
        return np.nan, peak_mag, f_resonance, np.nan

    if popt_low[0] == 0 or popt_high[0] == 0:
        return np.nan, peak_mag, f_resonance, np.nan

    f_lower  = (mag_3db - popt_low[1])  / popt_low[0]
    f_higher = (mag_3db - popt_high[1]) / popt_high[0]
    bandwidth = f_higher - f_lower

    if bandwidth <= 0:
        return np.nan, peak_mag, f_resonance, np.nan

    q_factor = f_resonance / bandwidth
    return q_factor, peak_mag, f_resonance, bandwidth
'''
#6 trapezoid calculation with smoothing
def compute_area_ratio(freq, imag):
    """Compute area/error ratio metric from frequency and imaginary data."""
    freq     = np.asarray(freq)
    imag     = np.asarray(imag)
    imag_abs = np.abs(imag)

    smoothed_imag = np.zeros(len(imag_abs))

    for i in range(len(imag_abs)):
        smoothed_imag[i] = savitzky_golay_5(imag_abs, i, len(imag_abs))
        

    if imag_abs.size == 0:
        return np.nan, np.nan, np.nan

    rf_index = int(np.argmax(smoothed_imag))
    max_val = np.max(smoothed_imag)
    if max_val == 0:
        return np.nan, np.nan, np.nan

    imag_n = smoothed_imag / max_val
    start  = max(0, rf_index - 3)
    end    = min(len(freq), rf_index + 4)
    inner  = np.trapezoid(imag_n[start:end], freq[start:end])
    outer  = np.trapezoid(imag_n, freq)


    return { 
        "resonant_frequency": freq[rf_index] if rf_index < len(freq) else np.nan,
        "area_ratio": inner / outer if outer > 0 else np.nan,
        "peak_magnitude": max_val
        }   
    

    # using RF and PM calculated from curve fitting method instead of just taking max value and corresponding frequency to compute area ratio]
    # only return AR
    #return inner / outer if outer > 0 else np.nan

# helper function for fixed RF calculation
def find_nearest_index(arr, value):
    arr = np.asarray(arr)
    if arr.size == 0:
        return None
    return int(np.argmin(np.abs(arr - value)))

def compute_fixed_rf_area_ratio(freq, imag, set_RF):
    """Compute area/error ratio metric from frequency and imaginary data using fixed RF."""
    freq     = np.asarray(freq)
    imag     = np.asarray(imag)
    imag_abs = np.abs(imag)
    if imag_abs.size == 0:
        return np.nan

    max_val = np.max(imag_abs)
    if max_val == 0:
        return np.nan
    # find index of set_RF in freq array
    set_RF_index = find_nearest_index(freq, set_RF)
    if set_RF_index is None:
        return np.nan
    

    imag_n = imag_abs / max_val
    start  = max(0, set_RF_index - 3)
    end    = min(len(freq), set_RF_index + 4)
    inner  = np.trapezoid(imag_n[start:end], freq[start:end])
    outer  = np.trapezoid(imag_n, freq)

    return inner / outer if outer > 0 else np.nan

def compute_resonant_frequency(freq, imag):
    """Compute resonant frequency from frequency and imaginary data."""
    freq     = np.asarray(freq)
    imag     = np.asarray(imag)
    imag_abs = np.abs(imag)
    if imag_abs.size == 0:
        return np.nan

    peak    = int(np.argmax(imag_abs))
    return freq[peak] if peak < len(freq) else np.nan

def compute_area_ratio_cpp_equivalent(freq, imag, scanPoints=51):
    freq = np.asarray(freq, dtype=np.float64)
    imag = np.asarray(imag, dtype=np.float64)

    if scanPoints < 7:
        return 0

    # 1. Find peak index of |imag|
    peak = 0
    maxVal = 0.0
    for i in range(scanPoints):
        absVal = math.fabs(imag[i])
        if absVal > maxVal:
            maxVal = absVal
            peak = i

    if maxVal == 0.0:
        return 0

    # 2. Outer area — 50 trapezoids
    outer = 0.0
    for i in range(scanPoints - 1):
        y1 = math.fabs(imag[i]) / maxVal
        y2 = math.fabs(imag[i + 1]) / maxVal
        dx = freq[i + 1] - freq[i]
        outer += 0.5 * (y1 + y2) * dx

    if outer <= 0.0:
        return 0

    # 3. Inner area — peak ±3, loop index i in [start, end] inclusive
    #    each iteration uses points i and i+1, so 7 trapezoids (points peak-3..peak+4)
    start = peak - 3
    if start < 0:
        start = 0
    end = peak + 3
    if end >= scanPoints - 1:   # clamp: end+1 must be a valid index
        end = scanPoints - 2

    inner = 0.0
    for i in range(start, end + 1):
        y1 = math.fabs(imag[i]) / maxVal
        y2 = math.fabs(imag[i + 1]) / maxVal
        dx = freq[i + 1] - freq[i]
        inner += 0.5 * (y1 + y2) * dx

    # 4. Ratio
    ratio = inner / outer
    if ratio < 0.0:
        ratio = 0.0

    # 5. Scale and return as uint16
    '''
    scaled = ratio * 1e5
    if scaled > 65535.0:
        scaled = 65535.0

    return int(scaled + 0.5)
    '''
    return ratio



# -----------------------------------------------------------------
#                      Main Program
# -----------------------------------------------------------------

root = tk.Tk()
root.withdraw() # hide the root window since we only want to use the file dialog

raw_data_filepaths = select_raw_data_files()
save_folder_path = select_save_folder()
raw_data_filenames = len(raw_data_filepaths) * [None] # initialize list of raw data filenames to be same length as filepaths
sensor_numbers = len(raw_data_filepaths) * [None] # initialize list of sensor numbers to be same length as filepaths
test_names = len(raw_data_filepaths) * [None] # initialize list of test names to be same length as filepaths
for i in range(len(raw_data_filepaths)):
    raw_data_filenames[i] = os.path.basename(raw_data_filepaths[i]) # extract just the filename from the full path for use in naming the output files later
    sensor_numbers[i] = raw_data_filenames[i][:4] # first 4 characters of raw data filename
    name, ext = os.path.splitext(raw_data_filenames[i])
    test_names[i] = name.replace('rawData', '')


'''
if len(set(sensor_numbers)) == 1:
    processed_filename = f"{sensor_numbers[0]}_Processed_AR_Data.xlsx"
else:
    processed_filename = f"{sensor_numbers[0]}_to_{sensor_numbers[-1]}_Processed_AR_Data.xlsx"
'''


for i in range (len(raw_data_filepaths)):
    raw_data_df = read_raw_data_to_df(raw_data_filepaths[i])
    if raw_data_df is not None:
        processed_filename = f"{test_names[i]}_AR_calculatedVariables.csv"
        allFreq = raw_data_df['Frequency (MHz)']
        allImag = raw_data_df['Imaginary']
        # j will be index_i
        # pull RF from first scan (first 51 rows) and save as set_RF, then use that to compute set_RF_AR
        first_scan_freq = np.array(allFreq[:51])
        first_scan_imag = np.array(allImag[:51])
        set_RF = compute_resonant_frequency(first_scan_freq, first_scan_imag)
        print(f"Set RF for {sensor_numbers[i]}: {set_RF} MHz")
        # pull first 51 rows of freq and imag, compute AR, then pull next 51 rows, etc. until end of file
        scans = int(len(allFreq)/51) # debug see if this is a whole number or if len(allFreq)/51 works instead 
        calc_AR = scans * [None] # initialize list of AR values to be same length as number of scans
        q_factor = scans * [None] # initialize list of Q factor values to be same length as number of scans
        cpp_area_ratio = scans * [None] # initialize list of cpp area ratio values to be same length as number of scans
        #peak_mag = scans * [None] # initialize list of peak magnitude values to be same
        #f_resonance = scans * [None] # initialize list of resonance frequencies to be same length as number of scans
        set_RF_AR = scans * [None] # initialize list of set_RF_AR values to be same length as number of scans
        scan_index = scans * [None] # initialize list of scan indices to be same length as number of scans
        time_stamp = scans * [None] # initialize list of time stamps to be same length as number of scans
        bandwidth = scans * [None] # initialize list of bandwidth values to be same length as number of scans
        for k in range (scans):
            scan_index[k] = k
            start = k * 51
            end = start + 51
            freq = allFreq[start:end]
            imag = allImag[start:end]

            # plot raw scan - looks good
            '''
            plt.figure()
            plt.plot(freq, imag)
            plt.title(f"Raw Imaginary Scan {k} for {sensor_numbers[i]}")
            plt.xlabel("Frequency (MHz)")
            plt.ylabel("Imaginary")
            plt.grid()
            plt.show()
            '''
            time_stamp[k] = raw_data_df['Time Stamp'][start + 25] # extract timestamp for middle row of each scan and save to list
            calc_AR[k] = compute_area_ratio(freq, imag)
            q_factor[k] = calculate_q_factor(freq, imag)
            cpp_area_ratio[k] = compute_area_ratio_cpp_equivalent(freq, imag)
            #q_factor[k], peak_mag[k], f_resonance[k], bandwidth[k] = calculate_q_factor_curve_fit(freq, imag)
            set_RF_AR[k] = compute_fixed_rf_area_ratio(freq, imag, set_RF)

        
        # extract PM and RF values from calc_AR dicts
        AR_values = [x["area_ratio"] for x in calc_AR] #lists 
        PM_values = [x["peak_magnitude"] for x in calc_AR]
        RF_values = [x["resonant_frequency"] for x in calc_AR]    
        


        # this should make a new csv file for each sensor with all scans and computed metrics for each scan, and append if file already exists (so if we run the program multiple times with same sensor it will just keep adding more rows to the same file instead of overwriting)

        # want to add AR_cpp_equivalent as well 
        save_to_csv(
            save_folder_path=save_folder_path,
            processed_filename=processed_filename,
            raw_data_filename=raw_data_filenames[i],
            time_stamp = time_stamp, 
            PM = PM_values,
            RF = RF_values,
            AR = AR_values,
            CPP_AR = cpp_area_ratio,
            QF = q_factor, 
            Load = scans * [np.nan], # placeholder for now until I find this calculation
            scans = scans,
            write_header = True 
        )

        '''
        save_to_excel(
            save_folder_path=save_folder_path,
            excel_file=processed_filename,
            sensor_number=sensor_numbers[i],
            raw_data_filename=raw_data_filenames[i],
            QF=np.nan, # placeholder for now until we have a way to compute QF
            AR=AR_values,
            set_RF_AR=set_RF_AR,
            PM= PM_values,
            RF= RF_values,
            scan_index= scan_index,
            index_i=i,
            scans = scans
            )
        '''    
        '''    
        # extract AR values from dicts
        AR_values = [x["area_ratio"] for x in calc_AR[:scans]]

        plt.figure()
        plt.plot(range(scans), AR_values, marker='o')
        plt.title(f"Area Ratio vs Scan Number for {sensor_numbers[i]}")
        plt.xlabel("Scan Number")
        plt.ylabel("Area Ratio")
        plt.grid()
        plt.show()

        #plot set_RF_AR vs scan number to check that it looks right
        plt.figure()
        plt.plot(range(scans), set_RF_AR[:scans], marker='o')
        plt.title(f"Fixed RF Area Ratio vs Scan Number for {sensor_numbers[i]}")
        plt.xlabel("Scan Number")
        plt.ylabel("Fixed RF Area Ratio")
        plt.grid()
        plt.show()
        '''





                
                



