import requests
import time
import pandas as pd
import xlwings as xw
import os
import ctypes


def ensure_excel_ready():
    """Ensure Excel is properly initialized and ready for operations"""
    try:
        # Try to get the current app
        app = xw.apps.active
        if app is None:
            # If no active app, create a new one
            app = xw.App(visible=True, add_book=False)
        return app
    except Exception as e:
        print(f"Excel initialization issue: {e}")
        # Create a new Excel application
        return xw.App(visible=True, add_book=False)


def find_atm_row(option_chain):
    """Find the ATM (At-The-Money) row - the strike price closest to spot price"""
    try:
        if option_chain.empty:
            return None
            
        # Get the spot price (should be the same for all rows)
        spot_price = option_chain['Spot_Price'].iloc[0] if not option_chain['Spot_Price'].isna().all() else None
        
        if spot_price is None or pd.isna(spot_price):
            print("Warning: Spot price not available for ATM calculation")
            return None
            
        # Calculate absolute difference between strike price and spot price
        option_chain['strike_diff'] = abs(option_chain['Strike'] - spot_price)
        
        # Find the row with minimum difference (ATM row)
        atm_row_index = option_chain['strike_diff'].idxmin()
        
        print(f"ATM calculation: Spot Price = {spot_price}, ATM Strike = {option_chain.loc[atm_row_index, 'Strike']}")
        return atm_row_index
        
    except Exception as e:
        print(f"Error finding ATM row: {e}")
        return None


def format_lcr(value):
    """Return a string with value formatted as K/L/Cr with 2 decimals where applicable."""
    try:
        numeric_value = float(value)
    except (TypeError, ValueError):
        return value
    if numeric_value >= 10000000:
        return f"{numeric_value/10000000:.2f} Cr"
    if numeric_value >= 100000:
        return f"{numeric_value/100000:.2f} L"
    if numeric_value >= 1000:
        return f"{numeric_value/1000:.2f} K"
    return f"{numeric_value:.0f}"


def rgb_to_excel_color(rgb):
    """Convert (r,g,b) to Excel BGR integer used by COM."""
    r, g, b = rgb
    return int(r + g * 256 + b * 256 * 256)


def export_option_chain_to_xl(option_chain):
    app = None
    wb = None
    try:
        # Ensure Excel is ready
        app = ensure_excel_ready()
        xl = app.api
        # Performance: turn off expensive Excel features during refresh
        try:
            xl.ScreenUpdating = False
            xl.EnableEvents = False
            xl.DisplayAlerts = False
            # xlCalculationManual = -4135
            xl.Calculation = -4135
        except Exception:
            pass

        # Pop-up alert if Spot Price > 25000 (each refresh)
        try:
            if not option_chain['Spot_Price'].isna().all():
                spot_val = float(option_chain['Spot_Price'].iloc[0])
                if spot_val > 25000:
                    ctypes.windll.user32.MessageBoxW(0, f"Spot price is {spot_val:.2f} (> 25000)", "Alert", 0x40)
        except Exception:
            pass
        
        # Try to open the existing workbook, create if it doesn't exist
        try:
            wb = xw.Book('option_chain_data.xlsx')
        except:
            # If workbook doesn't exist, create a new one
            wb = xw.Book()
            wb.save('option_chain_data.xlsx')

        # Create a fresh sheet per refresh so previous ones are preserved
        sheet_name = time.strftime("OC_%Y%m%d_%H%M%S")
        try:
            sheet = wb.sheets.add(after=wb.sheets[-1], name=sheet_name)
        except Exception:
            # Fallback in case name collision or no sheets exist yet
            sheet = wb.sheets.add()
            try:
                sheet.name = sheet_name
            except Exception:
                pass
        
        # Write the dataframe to the active sheet, starting at cell B2 (bulk write)
        sheet.range('B2').options(index=False).value = option_chain

        # Set the color of the header row to light grey
        sheet.range('B2').expand('right').color = (217, 217, 217)

        # Merge cells for "Calls" and "Puts" labels
        sheet.range('B1:E1').api.Merge()
        sheet.range('G1:J1').api.Merge()

        # Write labels
        sheet.range('B1').value = 'Calls'
        sheet.range('G1').value = 'Puts'

        # Color the labels
        sheet.range('B1:E1').color = (255, 199, 206)  # Light red
        sheet.range('G1:J1').color = (198, 239, 206)  # Light green
        # Highlight key columns for readability (dynamic height)
        last_data_row = len(option_chain) + 3  # data starts at row 4 after inserting totals row
        # We'll color after we insert the totals row below

        # Insert a Totals row directly under header (row 3) and place sums under CE_OI and PE_OI
        sheet.api.Rows(3).Insert()  # shift data down by one row; headers remain at row 2
        last_data_row = len(option_chain) + 3  # data now ends at row 3 + len(option_chain)
        sheet.range('B3').value = 'Totals'
        sheet.range('B3').api.Font.Bold = True
        # Write numeric totals (keep totals numeric even if we later format display cells as text)
        ce_oi_total = float(option_chain['CE_OI'].fillna(0).sum())
        pe_oi_total = float(option_chain['PE_OI'].fillna(0).sum())
        # Write numeric totals for any potential downstream calc, then set displayed text using K/L/Cr
        sheet.range('C3').value = ce_oi_total
        sheet.range('I3').value = pe_oi_total
        sheet.range('C3').value = format_lcr(ce_oi_total)
        sheet.range('I3').value = format_lcr(pe_oi_total)
        # Optional emphasis
        sheet.range('C3').api.Font.Bold = True
        sheet.range('I3').api.Font.Bold = True

        # Remove broad column highlights so only ATM row stands out
        
        # Clear any fills in the data body so only ATM row stands out
        sheet.range(f'B4:K{last_data_row}').color = None

        # Find and highlight ATM (At-The-Money) row with bright yellow
        atm_row = find_atm_row(option_chain)
        if atm_row is not None:
            # ATM row is at position atm_row + 4 (due to header at row 2, totals at row 3, data starts at row 4)
            atm_excel_row = atm_row + 4
            # Highlight the entire ATM row with bright yellow
            sheet.range(f'B{atm_excel_row}:K{atm_excel_row}').color = (255, 255, 0)  # Bright yellow
            print(f"ATM row highlighted at Excel row {atm_excel_row} (data row {atm_row + 1})")

        # Reset thousand-separator formatting: keep default display for all except CE_OI/PE_OI
        int_cols = ['B', 'D', 'F', 'H', 'J']  # volumes, changes, strike
        dec_cols = ['E', 'G', 'K']            # LTPs and Spot Price
        for col in int_cols + dec_cols:
            sheet.range(f'{col}4:{col}{last_data_row}').number_format = 'General'

        # Display last refresh time above the table towards the right
        current_time = time.strftime("%Y-%m-%d %H:%M:%S")
        sheet.range('L1').value = f"Last Refresh: {current_time}"
        sheet.range('L1').api.Font.Bold = True
        sheet.range('L1').color = (221, 235, 247)  # light blue background

    
        # Avoid per-refresh autofit to keep refresh fast

        # Center align all cells vertically and horizontally
        sheet.cells.api.HorizontalAlignment = -4108
        sheet.cells.api.VerticalAlignment = -4108
        
        # ...
        
        # Bulk format CE_OI and PE_OI display (K/L/Cr) and bulk apply change colors
        ce_display = [format_lcr(v) for v in option_chain['CE_OI'].tolist()]
        pe_display = [format_lcr(v) for v in option_chain['PE_OI'].tolist()]
        sheet.range(f'C4:C{last_data_row}').value = [[v] for v in ce_display]
        sheet.range(f'I4:I{last_data_row}').value = [[v] for v in pe_display]

        # Use Excel conditional formatting for change columns D and H (faster and avoids color array issues)
        try:
            red = rgb_to_excel_color((255, 199, 206))
            green = rgb_to_excel_color((198, 239, 206))
            # CE change column D
            rngD = sheet.range(f'D4:D{last_data_row}').api
            rngD.FormatConditions.Delete()
            fc_less = rngD.FormatConditions.Add(1, 6, "0")  # xlCellValue=1, xlLess=6
            fc_less.Interior.Color = red
            fc_greater = rngD.FormatConditions.Add(1, 5, "0")  # xlGreater=5
            fc_greater.Interior.Color = green
            # PE change column H
            rngH = sheet.range(f'H4:H{last_data_row}').api
            rngH.FormatConditions.Delete()
            fc_less_h = rngH.FormatConditions.Add(1, 6, "0")
            fc_less_h.Interior.Color = red
            fc_greater_h = rngH.FormatConditions.Add(1, 5, "0")
            fc_greater_h.Interior.Color = green
        except Exception:
            pass

        # Mark top 3 CE_OI and top 3 PE_OI cells with bold font, thick border, and OI rank note
        try:
            # Clear previous comments on CE/PE OI columns in one go
            try:
                sheet.range(f'C4:C{last_data_row}').api.ClearComments()
            except Exception:
                pass
            try:
                sheet.range(f'I4:I{last_data_row}').api.ClearComments()
            except Exception:
                pass
            # Reset bold and borders for whole columns at once
            sheet.range(f'C4:C{last_data_row}').api.Font.Bold = False
            sheet.range(f'I4:I{last_data_row}').api.Font.Bold = False

            top3_ce_idx = option_chain['CE_OI'].nlargest(3).index.tolist()
            top3_pe_idx = option_chain['PE_OI'].nlargest(3).index.tolist()

            # Helper to apply style and add comment with rank label
            def _mark_cell_with_rank(cell, rank_label):
                cell.api.Font.Bold = True
                cell.api.Borders.Weight = 4  # xlThick
                cell.api.Borders.Color = 0  # black
                try:
                    cell.api.ClearComments()
                except Exception:
                    pass
                try:
                    cell.api.AddComment(rank_label)
                    cell.api.Comment.Visible = False
                except Exception:
                    pass

            for pos, idx in enumerate(top3_ce_idx, start=1):
                r = idx + 4
                c = sheet.range(f'C{r}')
                _mark_cell_with_rank(c, f"OI-{pos}")

            for pos, idx in enumerate(top3_pe_idx, start=1):
                r = idx + 4
                c = sheet.range(f'I{r}')
                _mark_cell_with_rank(c, f"OI-{pos}")
        except Exception:
            pass

        # ...
        
        # Get the range of cells containing values (including header row at 2 and data rows starting 4)
        value_range = sheet.range(f'B2:{chr(65 + option_chain.shape[1])}{len(option_chain) + 3}')

        # Add borders to the value range
        value_range.api.Borders.LineStyle = 1  # Add border
        
        # Save the workbook
        wb.save()
        
    except Exception as e:
        print(f"Error in export_option_chain_to_xl: {e}")
        # Try to save the workbook if it exists
        try:
            if wb is not None:
                wb.save()
        except:
            pass
        raise e
    finally:
        # Restore excel performance settings
        try:
            xl.Calculation = -4105  # xlCalculationAutomatic
            xl.ScreenUpdating = True
            xl.EnableEvents = True
            xl.DisplayAlerts = True
        except Exception:
            pass
        # Don't close the app or workbook here as it might be used elsewhere
        # The user can close Excel manually when done
        pass

    
def fetch_option_chain(symbol, xl=False):
    def create_nse_session():
        session = requests.Session()
        # Set realistic headers to avoid NSE anti-bot blocking
        session.headers.update({
            'user-agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/118.0.0.0 Safari/537.36',
            'accept-language': 'en-US,en;q=0.9',
            # Avoid requesting brotli to prevent undecodable bodies without extra deps
            'accept-encoding': 'gzip, deflate',
            'cache-control': 'no-cache',
        })
        # Warm-up requests to seed cookies used by the API endpoint
        try:
            session.get('https://www.nseindia.com', timeout=10)
            session.get('https://www.nseindia.com/option-chain', timeout=10)
        except requests.RequestException:
            # Ignore warm-up errors; actual request will handle retries
            pass
        return session
    symbols_mapping = {
        1: 'NIFTY',
        2: 'BANKNIFTY',
        3: 'FINNIFTY',
        4: 'MIDCPNIFTY'
    }
    
    if symbol not in symbols_mapping.values():
        print("Invalid symbol. Exiting...Sir")
        return None
    
    url = f'https://www.nseindia.com/api/option-chain-indices?symbol={symbol}'
    headers = {
        'referer': 'https://www.nseindia.com/option-chain',
        'accept': 'application/json, text/plain, */*',
    }
    
    # Retry mechanism for request
    max_retries = 5
    retries = 0
    success = False
    backoff_seconds = 3
    session = create_nse_session()

    while retries < max_retries and not success:
        try:
            response = session.get(url, headers=headers, timeout=15)
            response.raise_for_status()  # Raise exception if response status is not successful
            # Validate that we received JSON; NSE sometimes returns HTML when rate-limited
            content_type = response.headers.get('content-type', '')
            if 'application/json' not in content_type.lower():
                body_preview = response.text[:180].replace('\n', ' ').replace('\r', ' ')
                raise requests.HTTPError(f"Non-JSON response (Content-Type: {content_type}). Body: {body_preview}", response=response)
            try:
                data = response.json()
            except ValueError as json_err:
                body_preview = response.text[:180].replace('\n', ' ').replace('\r', ' ')
                raise requests.HTTPError(f"JSONDecodeError: {json_err}. Body: {body_preview}", response=response)
            records = data['records']['data']
            df = pd.json_normalize(records)
            success = True
        except requests.HTTPError as e:
            retries += 1
            status = e.response.status_code if getattr(e, 'response', None) is not None else 'N/A'
            print(f"Request failed with HTTP {status}: {e}. Retrying... (Attempt {retries}/{max_retries})")
            time.sleep(backoff_seconds)
            backoff_seconds = min(backoff_seconds * 2, 30)
            # Recreate session on 403/429 which often indicates cookie/UA issues
            if getattr(e, 'response', None) is not None and e.response.status_code in (403, 429):
                session = create_nse_session()
        except requests.RequestException as e:
            retries += 1
            print(f"Request failed ({e.__class__.__name__}: {e}). Retrying... (Attempt {retries}/{max_retries})")
            time.sleep(backoff_seconds)
            backoff_seconds = min(backoff_seconds * 2, 30)

    if not success:
        print("Request failed after maximum retries. Exiting...Sir")
        return None

  
    # Convert expiryDate to datetime format
    df['expiryDate'] = pd.to_datetime(df['expiryDate'])
    # Filter rows with the closest expiry date
    closest_expiry = df['expiryDate'].min()
    df_closest_expiry = df[df['expiryDate'] == closest_expiry]

    # Create a new dataframe with the desired columns
    new_columns = ['CE_Volume', 'CE_OI', 'CE_OI_Change', 'CE_LTP', 'Strike', 'PE_LTP', 'PE_OI_Change', 'PE_OI', 'PE_Volume', 'Spot_Price']
    option_chain = pd.DataFrame(columns=new_columns)

    # Assign values from the original dataframe to the new dataframe
    option_chain['CE_Volume'] = df_closest_expiry['CE.totalTradedVolume']
    option_chain['CE_OI'] = df_closest_expiry['CE.openInterest']
    option_chain['CE_OI_Change'] = df_closest_expiry['CE.changeinOpenInterest']
    option_chain['CE_LTP'] = df_closest_expiry['CE.lastPrice']
    option_chain['Strike'] = df_closest_expiry['strikePrice']
    option_chain['PE_LTP'] = df_closest_expiry['PE.lastPrice']
    option_chain['PE_OI_Change'] = df_closest_expiry['PE.changeinOpenInterest']
    option_chain['PE_OI'] = df_closest_expiry['PE.openInterest']
    option_chain['PE_Volume'] = df_closest_expiry['PE.totalTradedVolume']
    option_chain['Spot_Price'] = df_closest_expiry['PE.underlyingValue']

    # Reset the index to start from 0
    option_chain.reset_index(drop=True, inplace=True)
    
    if xl == True:
        
        export_option_chain_to_xl(option_chain=option_chain)
        
    return option_chain

def main():
    symbol = 'NIFTY'
    print("Fetching Option Chain for NIFTY.")

    while True:
        option_chain = fetch_option_chain(symbol, xl=True)
        if option_chain is not None:
            current_time = time.strftime("%Y-%m-%d %H:%M:%S")
            print(f"Option chain for {symbol} fetched and exported to Excel at {current_time}. Refresh in 30 seconds, Sir")
        time.sleep(30)  # Wait for 30 seconds before the next iteration

if __name__ == "__main__":
    main()