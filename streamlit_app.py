import streamlit as st
import openpyxl
from openpyxl.styles import PatternFill, Border, Side, Font
from datetime import datetime
from dateutil.relativedelta import relativedelta
import re
import random
import os

st.set_page_config(layout="wide")
st.title("Εφαρμογή Κατανομής Ανθρωπομηνών")

# --- File Uploads ---

# Template file (assuming it's bundled with the app in the same directory)
TEMPLATE_FILE = "AM TEST 1.xlsx"

# Inform the user if the template is missing (for local testing primarily)
if not os.path.exists(TEMPLATE_FILE):
    st.warning(f"Το αρχείο template '{TEMPLATE_FILE}' δεν βρέθηκε στον κατάλογο της εφαρμογής. Βεβαιωθείτε ότι το έχετε συμπεριλάβει στο GitHub repository σας.")
    # Optionally, you could allow template upload here as well, but bundling is better.
    # uploaded_template_file = st.file_uploader("Παρακαλώ ανεβάστε το αρχείο template (AM TEST 1.xlsx)", type=["xlsx"], key="template_uploader")
    # if uploaded_template_file:
    #     with open(TEMPLATE_FILE, "wb") as f:
    #         f.write(uploaded_template_file.getbuffer())
    # else:
    #     st.stop()


input_file_uploaded = st.file_uploader("Παρακαλώ ανεβάστε το INPUT excel (μόνο 2 στήλες: ΧΡΟΝΙΚΟ ΔΙΑΣΤΗΜΑ και ΑΝΘΡΩΠΟΜΗΝΕΣ)", type=["xlsx"])

if input_file_uploaded is None:
    st.info("Παρακαλώ ανεβάστε το αρχείο INPUT Excel για να ξεκινήσετε.")
    st.stop() # Stop execution until file is uploaded

# --- Constants and Styles ---

yellow = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
red_fill = PatternFill(start_color="FF0000", end_color="FF0000", fill_type="solid")
green_fill = PatternFill(start_color="00FF00", end_color="00FF00", fill_type="solid")

# Define thin border style
thin_border = Border(left=Side(style='thin'),
                     right=Side(style='thin'),
                     top=Side(style='thin'),
                     bottom=Side(style='thin'))

# ------------------------------------------------
# Συναρτήσεις ημερομηνιών
# ------------------------------------------------
def parse_date(text, is_start=True):
    text = str(text).strip() # Ensure text is string
    if re.match(r"\d{2}/\d{4}", text):
        if is_start:
            return datetime.strptime("01/" + text, "%d/%m/%Y")
        else:
            d = datetime.strptime("01/" + text, "%d/%m/%Y")
            return d + relativedelta(months=1) - relativedelta(days=1)
    else:
        return datetime.strptime(text, "%d/%m/%Y")

def parse_period(p):
    # Replace en-dash and em-dash with a regular hyphen for consistent splitting
    p_cleaned = p.replace("—", "-").replace("–", "-")
    try:
        a, b = p_cleaned.split("-")
    except ValueError:
        st.error(f"Λανθασμένη μορφή χρονικού διαστήματος: '{p}'. Αναμένεται 'ΗΜΕΡΟΜΗΝΙΑ-ΗΜΕΡΟΜΗΝΙΑ' ή 'ΜΜ/ΕΕΕΕ-ΜΜ/ΕΕΕΕ'.")
        st.stop()
    return parse_date(a, True), parse_date(b, False)

def month_range(start, end):
    current = datetime(start.year, start.month, 1)
    end = datetime(end.year, end.month, 1)
    out = []
    while current <= end:
        out.append((current.year, current.month))
        current += relativedelta(months=1)
    return out

# Function to determine if a color is light or dark (for text readability)
def is_light_color(hex_color):
    hex_color = hex_color.lstrip('#')
    rgb = tuple(int(hex_color[i:i+2], 16) for i in (0, 2, 4))
    # Calculate luminance (Y = 0.299R + 0.587G + 0.114B)
    luminance = (0.299 * rgb[0] + 0.587 * rgb[1] + 0.114 * rgb[2]) / 255
    return luminance > 0.5 # Threshold can be adjusted

# ------------------------------------------------
# Διαβάζουμε INPUT και βρίσκουμε στήλες
# ------------------------------------------------
try:
    wb_in = openpyxl.load_workbook(input_file_uploaded)
    ws_in = wb_in.active
except Exception as e:
    st.error(f"Σφάλμα κατά τη φόρτωση του αρχείου input Excel: {e}")
    st.stop()

headers = {}
for c in range(1, ws_in.max_column + 1):
    val = str(ws_in.cell(1,c).value).strip() if ws_in.cell(1,c).value is not None else ""
    headers[val] = c

if "ΧΡΟΝΙΚΟ ΔΙΑΣΤΗΜΑ" not in headers or "ΑΝΘΡΩΠΟΜΗΝΕΣ" not in headers:
    st.error("Το input πρέπει να έχει στήλες: 'ΧΡΟΝΙΚΟ ΔΙΑΣΤΗΜΑ' και 'ΑΝΘΡΩΠΟΜΗΝΕΣ' στην πρώτη γραμμή.")
    st.stop()

PERIOD_COL = headers["ΧΡΟΝΙΚΟ ΔΙΑΣΤΗΜΑ"]
AM_COL = headers["ΑΝΘΡΩΠΟΜΗΝΕΣ"]

data = []
all_months = set()
project_counter = 0 # Initialize project counter

for r in range(2, ws_in.max_row + 1):
    period_value = ws_in.cell(r, PERIOD_COL).value
    am_raw = ws_in.cell(r, AM_COL).value
    
    period = str(period_value) if period_value is not None else ""
    
    try:
        am = int(am_raw) if am_raw is not None else 0
    except (ValueError, TypeError):
        am = 0 # Handle non-numeric or None values

    if not period or am == 0:
        continue

    try:
        start, end = parse_period(period)
    except Exception as e:
        st.warning(f"Παράλειψη γραμμής {r} λόγω σφάλματος στην ανάλυση περιόδου '{period}': {e}")
        continue

    months = month_range(start, end)
    months_in_period_count = len(months)

    if months_in_period_count > 0: # Avoid division by zero
        am_per_month_ratio = am / months_in_period_count
    else:
        am_per_month_ratio = 0

    data.append({
        "project_id": project_counter,
        "period_str": period,
        "original_am": am,
        "months_in_period": months,
        "months_in_period_count": months_in_period_count,
        "am_per_month_ratio": am_per_month_ratio,
        "allocated_am": 0,
        "unallocated_am": am
    })
    project_counter += 1

    for m in months:
        all_months.add(m)

all_months = sorted(all_months)
years = sorted(set(y for y,m in all_months))

# Project Prioritization: Sort data before allocation
# Prioritize projects with shorter durations (fewer months in period)
data.sort(key=lambda x: x["months_in_period_count"])

# ------------------------------------------------
# Ανοίγουμε TEMPLATE
# ------------------------------------------------
try:
    wb = openpyxl.load_workbook(TEMPLATE_FILE)
    ws = wb.active
except FileNotFoundError:
    st.error(f"Το αρχείο template '{TEMPLATE_FILE}' δεν βρέθηκε. Βεβαιωθείτε ότι υπάρχει στον κατάλογο της εφαρμογής σας.")
    st.stop()
except Exception as e:
    st.error(f"Σφάλμα κατά τη φόρτωση του αρχείου template Excel: {e}")
    st.stop()


# Adjusted START_ROW, YEAR_ROW, MONTH_ROW
START_ROW_DATA = 4 # Data starts here
YEAR_ROW = 2  # Years go here
MONTH_ROW = 3 # Months go here
YEARLY_TOTAL_ROW = START_ROW_DATA + 1 # New row for yearly totals
START_COL = 5 # Month 1 of first year starts in column E

# ------------------------------------------------
# Καθαρισμός παλιάς περιοχής
# ------------------------------------------------
# Unmerge any previous cells in relevant header and data rows to prevent conflicts
merged_cells_to_unmerge = []
for cell_range_str in list(ws.merged_cells.ranges): # Iterate over a copy of the list
    min_col_mc, min_row_mc, max_col_mc, max_row_mc = openpyxl.utils.cell.range_boundaries(str(cell_range_str))
    if (min_row_mc <= YEAR_ROW <= max_row_mc) or \
       (min_row_mc <= MONTH_ROW <= max_col_mc) or \
       (min_row_mc <= START_ROW_DATA <= max_row_mc) or \
       (min_row_mc <= YEARLY_TOTAL_ROW <= max_row_mc):
        merged_cells_to_unmerge.append(cell_range_str)

for cell_range_str in merged_cells_to_unmerge:
    ws.unmerge_cells(str(cell_range_str))

# Determine the maximum column that could have been written to, to ensure full clearing
max_col_to_clear = max(START_COL + len(years) * 12 + 5, ws.max_column + 1) # Added some buffer

# Clear specific rows: Year row (2), MONTH_ROW (3), START_ROW_DATA (4), and YEARLY_TOTAL_ROW (5)
rows_to_clear_completely = [YEAR_ROW, MONTH_ROW, START_ROW_DATA, YEARLY_TOTAL_ROW]

for r_clear in rows_to_clear_completely:
    for c_clear in range(1, max_col_to_clear):
        ws.cell(r_clear, c_clear).value = None
        ws.cell(r_clear, c_clear).fill = PatternFill() # Also clear fill in these rows

# Clear all data cells (values and fills) starting from START_ROW_DATA + 2 (row 6 onwards)
# This accounts for the new total row at START_ROW_DATA + 1
for r_clear in range(START_ROW_DATA + 2, ws.max_row + 1):
    for c_clear in range(1, max_col_to_clear):
        ws.cell(r_clear,c_clear).value = None
        ws.cell(r_clear,c_clear).fill = PatternFill() # Clear fill as well

# ------------------------------------------------
# Initialize Allocation Data Structures
# ------------------------------------------------
yearly_am_totals = {year: 0 for year in years}
# Tracks (year, month) to project_id to allow reporting which project filled a slot
month_allocation_status = {(y, m): None for y in years for m in range(1, 13)}

# ------------------------------------------------
# Χτίσιμο ετών & μηνών
# ------------------------------------------------
col = START_COL
month_col_map = {}

for y in years:
    year_start_col = col # Store the starting column for this year
    year_header_cell = ws.cell(YEAR_ROW, col) # Get the cell where year will be displayed

    # Apply random fill to the merged year cell
    r_color_func = lambda: random.randint(0,255)
    random_color_hex = '%02X%02X%02X' % (r_color_func(), r_color_func(), r_color_func())
    year_header_cell.fill = PatternFill(start_color=random_color_hex, end_color=random_color_hex, fill_type="solid")

    # Set font color for the year based on its background color
    if not is_light_color(random_color_hex):
        year_header_cell.font = Font(color="FFFFFF") # White text for dark background
    else:
        year_header_cell.font = Font(color="000000") # Black text for light background

    for m in range(1,13):
        ws.cell(MONTH_ROW, col).value = m
        month_col_map[(y,m)] = col
        col += 1
    year_end_col = col - 1 # The last column for this year (12 months)

    # Merge cells for the current year
    ws.merge_cells(start_row=YEAR_ROW, start_column=year_start_col, end_row=YEAR_ROW, end_column=year_end_col)
    year_header_cell.value = y # Year will be written in the first cell of the merged block

# Apply borders to year and month headers
for c_border in range(START_COL, col):
    ws.cell(YEAR_ROW, c_border).border = thin_border
    ws.cell(MONTH_ROW, c_border).border = thin_border

# Add headers for the yearly total row
ws.cell(YEARLY_TOTAL_ROW, 2).value = "ΕΤΗΣΙΑ ΣΥΝΟΛΑ"
ws.cell(YEARLY_TOTAL_ROW, 2).font = Font(bold=True)
ws.cell(YEARLY_TOTAL_ROW, 2).border = thin_border

# ------------------------------------------------
# Γραμμές & μπάρες (Greedy Allocation)
# ------------------------------------------------
row = START_ROW_DATA + 2 # Data starts from the new START_ROW_DATA + 2 (after yearly totals row)

unallocated_projects = []
yearly_overages = {}

for project_idx, project_data in enumerate(data):
    period_str = project_data["period_str"]
    original_am = project_data["original_am"]
    months_in_period = project_data["months_in_period"]
    project_id = project_data["project_id"]
    allocated_count = 0
    unallocated_count = original_am
    project_unallocated_reason = []

    # Apply borders to columns B and C for current data row
    ws.cell(row,2).value = period_str
    ws.cell(row,2).border = thin_border
    ws.cell(row,3).value = original_am
    ws.cell(row,3).border = thin_border

    # Iterate through months in chronological order for greedy allocation
    for (y, m) in sorted(months_in_period): # Ensure chronological processing
        if allocated_count >= original_am: # All AMs for this project are allocated
            break

        if (y,m) in month_col_map:
            # Check if year is already at capacity
            MAX_YEARLY_CAPACITY = 12 # Define here or make configurable
            if yearly_am_totals[y] >= MAX_YEARLY_CAPACITY:
                if f"Year {y} capacity reached" not in project_unallocated_reason:
                    project_unallocated_reason.append(f"Year {y} capacity reached")
                continue # Skip this month, cannot allocate due to yearly cap

            # Check if month slot is already taken by another project
            if month_allocation_status[(y,m)] is not None:
                # Record which project took the slot
                occupying_project_id = month_allocation_status[(y,m)]
                if f"Month {m}/{y} already allocated by Project {occupying_project_id}" not in project_unallocated_reason:
                    project_unallocated_reason.append(f"Month {m}/{y} already allocated by Project {occupying_project_id}")
                continue # Skip this month, slot is taken

            # Allocate one person-month to this slot
            cell_to_fill = ws.cell(row, month_col_map[(y,m)])
            cell_to_fill.value = 'X' # Mark allocation
            cell_to_fill.fill = yellow
            cell_to_fill.border = thin_border

            yearly_am_totals[y] += 1
            month_allocation_status[(y,m)] = project_id # Mark month as allocated by this project ID
            allocated_count += 1
            unallocated_count -= 1

    project_data["allocated_am"] = allocated_count
    project_data["unallocated_am"] = unallocated_count

    if unallocated_count > 0:
        unallocated_projects.append({
            "period": period_str,
            "original_am": original_am,
            "allocated_am": allocated_count,
            "unallocated_am": unallocated_count,
            "reasons": "; ".join(list(set(project_unallocated_reason))) # Use set to remove duplicate reasons
        })
        # Highlight the original AM if not fully allocated (e.g., red text)
        ws.cell(row, 3).font = Font(color="FF0000", bold=True)
    else:
        ws.cell(row, 3).font = Font(color="000000")

    # Apply borders to all month columns for the current data row (even if no allocation happened)
    for c_border in range(START_COL, col):
        ws.cell(row, c_border).border = thin_border

    row += 1

# Populate and style the YEARLY_TOTAL_ROW
MAX_YEARLY_CAPACITY = 12
for y in years:
    if y in yearly_am_totals:
        col_for_year_total = month_col_map[(y, 1)] # Get first month's column for the year
        # Handle merged cells for yearly total row
        year_month_cols = [month_col_map[(y, m)] for m in range(1, 13) if (y, m) in month_col_map]
        if year_month_cols:
            year_start_col = min(year_month_cols)
            year_end_col = max(year_month_cols)
            if year_start_col != year_end_col: # Only merge if there's more than one column for the year
                ws.merge_cells(start_row=YEARLY_TOTAL_ROW, start_column=year_start_col, end_row=YEARLY_TOTAL_ROW, end_column=year_end_col)
            col_for_year_total = year_start_col
        else:
            continue # Skip if no month columns found for the year

        total_cell = ws.cell(YEARLY_TOTAL_ROW, col_for_year_total)
        total_cell.value = yearly_am_totals[y]
        total_cell.font = Font(bold=True)
        total_cell.border = thin_border
        total_cell.alignment = openpyxl.styles.Alignment(horizontal='center', vertical='center')

        # Highlight if yearly total meets or exceeds capacity
        if yearly_am_totals[y] >= MAX_YEARLY_CAPACITY:
            # Apply to the merged year header cell (first column of the year)
            year_header_cell = ws.cell(YEAR_ROW, col_for_year_total)
            year_header_cell.fill = red_fill
            year_header_cell.font = Font(color="FFFFFF", bold=True)

            total_cell.fill = red_fill
            total_cell.font = Font(color="FFFFFF", bold=True)
            if yearly_am_totals[y] > MAX_YEARLY_CAPACITY:
                yearly_overages[y] = yearly_am_totals[y] - MAX_YEARLY_CAPACITY
        elif yearly_am_totals[y] > 0:
            total_cell.fill = green_fill # Green for under capacity but allocated
            total_cell.font = Font(color="000000", bold=True)

# Set fixed width for month columns after all content has been added
for c_width in range(START_COL, col):
    ws.column_dimensions[openpyxl.utils.get_column_letter(c_width)].width = 2.5

# ------------------------------------------------
# Output Summary in Streamlit
# ------------------------------------------------
st.subheader("--- Περίληψη Κατανομής ---")
st.write(f"Μέγιστη ετήσια χωρητικότητα: {MAX_YEARLY_CAPACITY} ανθρωπομήνες")

st.subheader("Ετήσια Σύνολα Ανθρωπομηνών:")
for year, total_am in sorted(yearly_am_totals.items()):
    status = "(Χωρητικότητα Επιτεύχθηκε)" if total_am >= MAX_YEARLY_CAPACITY else ""
    if year in yearly_overages: # Check if there was an actual overage
        status = f"(ΥΠΕΡΒΑΣΗ ΧΩΡΗΤΙΚΟΤΗΤΑΣ κατά {yearly_overages[year]})"
    st.write(f"  Έτος {year}: {total_am} {status}")


if unallocated_projects:
    st.subheader("Έργα με μη κατανεμημένους ανθρωπομήνες:")
    for proj in unallocated_projects:
        st.write(f"  Περίοδος: {proj['period']}, Αρχικοί ΑΜ: {proj['original_am']}, Κατανεμημένοι ΑΜ: {proj['allocated_am']}, Μη κατανεμημένοι ΑΜ: {proj['unallocated_am']}")
        if proj['reasons']:
            st.write(f"    Λόγοι μη κατανομής: {proj['reasons']}")
else:
    st.write("Όλοι οι ανθρωπομήνες κατανεμήθηκαν επιτυχώς.")


# ------------------------------------------------
# Save & download output in Streamlit
# ------------------------------------------------
output_filename = "OUTPUT.xlsx"
wb.save(output_filename)

with open(output_filename, "rb") as f:
    st.download_button(
        label="Κατεβάστε το αποτέλεσμα Excel",
        data=f,
        file_name=output_filename,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
