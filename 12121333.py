import yfinance as yf
import pandas as pd
from datetime import datetime, timedelta

# --- 1. Define the Indices and Gann-Related Dates ---

# Tickers for the indices on Yahoo Finance
TICKERS = {
    'NIFTY_50': '^NSEI',  # Nifty 50
    'DOW_JONES': '^DJI',    # Dow Jones Industrial Average
    'NASDAQ': '^IXIC'       # NASDAQ Composite
}

# Define your list of Gann dates (Solstice/Equinox dates used as examples)
# Format is 'YYYY-MM-DD'
gann_dates_str = [
    # 2023
    '2023-03-20', '2023-06-21', '2023-09-23', '2023-12-22',
    # 2024
    '2024-03-20', '2024-06-20', '2024-09-22', '2024-12-21',
    # 2025
    '2025-03-20', '2025-06-21', '2025-09-22', '2025-12-21'
    # ADD MORE CUSTOM DATES HERE if needed, e.g., '2024-05-15'
]

# Convert date strings to datetime objects
gann_dates = [datetime.strptime(d, '%Y-%m-%d').date() for d in gann_dates_str]


# --- 2. Function to Get Data and Handle Non-Trading Days ---

def get_data_on_date(ticker, date):
    """
    Fetches stock data for a given date. If the date is a weekend or holiday,
    it tries to find the data for the next available trading day.
    """
    # Look back one day to ensure we capture the date if it's the start
    start_date = date - timedelta(days=1)
    end_date = date + timedelta(days=5) # Look a few days ahead to find the next trading day

    # Fetch daily data for the small range
    data = yf.download(ticker, start=start_date, end=end_date.strftime('%Y-%m-%d'), progress=False)

    if data.empty:
        return None, None

    # Try to find the exact date or the next available trading day
    # data.index.date is an array of date objects from the DataFrame index
    
    # 1. Check if the exact date is present
    if date in data.index.date:
        match_date = date
    # 2. Otherwise, find the first trading day on or after the requested date
    else:
        # Find the first index date that is >= the requested date
        try:
            match_date = min(d for d in data.index.date if d >= date)
        except ValueError:
            # No trading day found in the window, should not happen often
            return None, None

    # Get the row for the matched date
    try:
        # Use a string format for key lookup
        date_key = match_date.strftime('%Y-%m-%d')
        row = data.loc[date_key]
        
        # Calculate the daily movement (Close - Open) and the percentage change
        movement = row['Close'] - row['Open']
        percent_change = (movement / row['Open']) * 100
        
        return match_date.strftime('%Y-%m-%d'), movement, percent_change
        
    except KeyError:
        return None, None


# --- 3. Gather the Data ---

all_results = []
for index_name, ticker in TICKERS.items():
    print(f"Fetching data for {index_name} ({ticker})...")
    
    for date in gann_dates:
        # Get the trading day data
        trading_date_str, movement, percent_change = get_data_on_date(ticker, date)

        # Append results to the list
        all_results.append({
            'Gann_Date_Requested': date.strftime('%Y-%m-%d'),
            'Index': index_name,
            'Ticker': ticker,
            'Trading_Date_Used': trading_date_str if trading_date_str else 'N/A',
            'Daily_Movement (Close - Open)': movement if movement is not None else 'N/A',
            'Daily_Change (%)': percent_change if percent_change is not None else 'N/A'
        })
        
    print(f"Finished {index_name}.\n")


# --- 4. Create and Save the Excel Sheet ---

# Create the final DataFrame
df_results = pd.DataFrame(all_results)

# Clean up the output to make it Excel-friendly
# Reorder columns for clarity
df_results = df_results[['Gann_Date_Requested', 'Trading_Date_Used', 'Index', 'Daily_Movement (Close - Open)', 'Daily_Change (%)']]

# Define the Excel filename
excel_filename = 'Gann_Dates_Index_Movement.xlsx'

# Export the DataFrame to an Excel file
df_results.to_excel(excel_filename, index=False)

print(f"✅ Success! Data saved to '{excel_filename}'")
print("\nTo download the file, run the following two lines in a new Colab cell:")
print("from google.colab import files")
print(f"files.download('{excel_filename}')")
