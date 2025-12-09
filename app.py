import io
from datetime import datetime

import openpyxl
from openpyxl import load_workbook
from openpyxl.styles import PatternFill
import streamlit as st


# ============================================================
#                   SHIFT CONFIGURATION
# ============================================================

HOLIDAY_HOURS = {
    "Morgan": 8.5,
    "Regency": 8.5,
}

SHIFT_RULES = {
    "Morgan": {
        "ON":  {"worked": True},
        "OFF": {"worked": False},
        "HOL": {"worked": False},
        "REGENCY": {"worked": True},
        "REGENCY - BREAKFAST": {"worked": True},
        "REGENCY-BFAST": {"worked": True},
        "SICK": {"worked": False},
    },
    "Regency": {
        "ON":  {"worked": True},
        "OFF": {"worked": False},
        "HOL": {"worked": False},
        "SICK": {"worked": False},
    },
}

IGNORE_NAME_PREFIXES = {
    "BREAKFAST",
    "DEPARTURES",
    "SERVICES",
    "STUDIOS2LET",
    "RECEPTION - MORGAN",
    "RECEPTION - REGENCY",
}

YELLOW_FILL = PatternFill(start_color="FFFFFF00", end_color="FFFFFF00", fill_type="solid")
NO_FILL = PatternFill(fill_type=None)


# ============================================================
#             BUILDING SCHEDULE FROM ROTA FILE
# ============================================================

def build_schedule_from_rota(rota_file, year, month_name):
    """
    schedule["Morgan" OR "Regency"][staff_name][date] = rota_code
    """
    rota_file.seek(0)
    wb = load_workbook(rota_file, data_only=True)
    schedule = {"Morgan": {}, "Regency": {}}

    target_year = int(year)
    target_month = datetime.strptime(month_name, "%B").month

    for ws in wb.worksheets:
        max_row = ws.max_row
        max_col = ws.max_column

        for r in range(1, max_row + 1):
            for c in range(1, max_col + 1):

                val = ws.cell(row=r, column=c).value
                if not isinstance(val, str):
                    continue

                header = val.strip().lower()
                if header not in ("morgan", "regency"):
                    continue

                hotel = "Morgan" if header == "morgan" else "Regency"

                col = c + 1
                while col <= max_col:
                    date_cell = ws.cell(row=r, column=col).value

                    if not isinstance(date_cell, datetime):
                        col += 1
                        continue

                    if date_cell.year != target_year or date_cell.month != target_month:
                        col += 1
                        continue

                    this_date = date_cell.date()

                    staff_row = r + 1
                    while staff_row <= max_row:

                        name_cell = ws.cell(row=staff_row, column=c).value
                        if name_cell is None or not isinstance(name_cell, str):
                            break

                        name = name_cell.strip()
                        if not name:
                            break

                        if name.upper() in IGNORE_NAME_PREFIXES:
                            break

                        code_cell = ws.cell(row=staff_row, column=col).value
                        if code_cell is None:
                            staff_row += 1
                            continue

                        if not isinstance(code_cell, str):
                            code_cell = str(code_cell)
                        code = code_cell.strip()

                        schedule.setdefault(hotel, {})
                        schedule[hotel].setdefault(name, {})
                        schedule[hotel][name][this_date] = code

                        staff_row += 1

                    col += 1

    return schedule


# ============================================================
#                READ STAFF LIST FROM TIMESHEETS
# ============================================================

def get_staff_names(timesheet_file):
    """
    Reads B2 from each sheet to build a list of staff names.
    """
    if not timesheet_file:
        return []

    timesheet_file.seek(0)
    wb = load_workbook(timesheet_file, data_only=False)

    names = []
    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        val = ws["B2"].value
        if isinstance(val, str):
            names.append(val.strip())

    # unique + sorted
    return sorted(set(names))


# ============================================================
#        FILLING TIMESHEET BASED ON ROTA + SHIFT RULES
# ============================================================

def fill_timesheet_workbook(
    timesheet_file,
    schedule_for_hotel,
    year,
    month_name,
    hotel_name,
    staff_filter=None,
    single_sheet=False,
):
    """
    Fills:
    - Time In / Time Out
    - Break / Hours / Tot Hours (explicit values)
    - Holiday table with colours
    If staff_filter is given, only that staff is updated.
    If single_sheet=True, final workbook contains only that staff's sheet.
    """
    timesheet_file.seek(0)
    wb = openpyxl.load_workbook(timesheet_file, data_only=False)

    target_year = int(year)
    target_month = datetime.strptime(month_name, "%B").month

    updated_sheets = set()

    for sheet_name in wb.sheetnames:

        ws = wb[sheet_name]

        ws["B1"].value = month_name
        ws["C1"].value = target_year

        staff_name_raw = ws["B2"].value
        if not isinstance(staff_name_raw, str):
            continue

        staff_name = staff_name_raw.strip()
        possible_keys = {
            sheet_name.strip(),
            staff_name,
            staff_name.split()[0]
        }

        if staff_filter:
            # only continue if this sheet matches staff_filter
            if staff_filter not in possible_keys:
                continue

        staff_schedule = None
        for key in possible_keys:
            if key in schedule_for_hotel:
                staff_schedule = schedule_for_hotel[key]
                break

        if not staff_schedule:
            continue

        rules = SHIFT_RULES.get(hotel_name, {})
        updated_sheets.add(sheet_name)

        for row in range(5, ws.max_row + 1):

            date_val = ws.cell(row=row, column=1).value
            if not isinstance(date_val, (int, float)):
                continue

            day = int(date_val)

            try:
                current_date = datetime(target_year, target_month, day).date()
            except ValueError:
                continue

            rota_code = staff_schedule.get(current_date)

            time_in_cell   = ws.cell(row=row, column=2)
            time_out_cell  = ws.cell(row=row, column=4)
            break_cell     = ws.cell(row=row, column=6)
            hours_cell     = ws.cell(row=row, column=7)
            tot_hours_cell = ws.cell(row=row, column=8)

            hol_in_cell    = ws.cell(row=row, column=11)
            hol_out_cell   = ws.cell(row=row, column=13)
            hol_hours_cell = ws.cell(row=row, column=15)

            # reset holiday styling & values
            for col in range(10, 16):  # J–O
                ws.cell(row=row, column=col).fill = NO_FILL
            hol_in_cell.value = None
            hol_out_cell.value = None
            hol_hours_cell.value = None

            if not rota_code:
                break_cell.value = ""
                hours_cell.value = ""
                tot_hours_cell.value = 0
                continue

            code_key = rota_code.upper().strip()
            rule = rules.get(code_key)

            if hotel_name == "Morgan" and code_key.startswith("REGENCY"):
                rule = rules.get("ON")

            if rule is None:
                continue

            worked = rule.get("worked", False)

            # HOL
            if code_key == "HOL":
                time_in_cell.value = "off"
                time_out_cell.value = "off"

                break_cell.value = ""
                hours_cell.value = ""
                tot_hours_cell.value = 0

                hol_in_cell.value = "HOL"
                hol_out_cell.value = "HOL"
                hol_hours_cell.value = HOLIDAY_HOURS.get(hotel_name, 8.5)

                for col in range(10, 16):
                    ws.cell(row=row, column=col).fill = YELLOW_FILL

                continue

            # Worked shift
            if worked:
                time_in_cell.value = "07:00"
                time_out_cell.value = "16:00"

                break_cell.value = 0.5
                hours_cell.value = 9
                tot_hours_cell.value = 8.5
            else:
                time_in_cell.value = "off"
                time_out_cell.value = "off"

                break_cell.value = ""
                hours_cell.value = ""
                tot_hours_cell.value = 0

    # If we only want a single person's timesheet, drop other sheets
    if staff_filter and single_sheet and updated_sheets:
        keep = updated_sheets.copy()
        for sheet_name in wb.sheetnames:
            if sheet_name not in keep:
                ws_to_remove = wb[sheet_name]
                wb.remove(ws_to_remove)

    out = io.BytesIO()
    wb.save(out)
    out.seek(0)
    return out


# ============================================================
#                       STREAMLIT WEB APP
# ============================================================

def main():
    st.title("HSK Rota → Timesheet Auto-Filler (Morgan & Regency)")

    st.markdown("""
    **Modes**
    - **All staff (both hotels)** – normal end-of-month run.
    - **Single staff** – regenerate only one colleague after changes.

    **Logic per day**
    - ON → Break **0.5**, Hours **9**, Tot Hours **8.5**
    - OFF / HOL → Break **blank**, Hours **blank**, Tot Hours **0**
    - HOL also fills holiday block on right with **HOL / HOL / 8.5** and yellow row.
    """)

    # Session state for downloads
    if "mh_bytes" not in st.session_state:
        st.session_state.mh_bytes = None
        st.session_state.rh_bytes = None
        st.session_state.single_bytes = None
        st.session_state.month = None
        st.session_state.year = None
        st.session_state.single_label = None

    mode = st.radio(
        "Generate for:",
        ["All staff (both hotels)", "Single staff"],
    )

    rota = st.file_uploader("Upload ROTA.xlsx", type=["xlsx"])
    mh   = st.file_uploader("Upload Timesheets MHHSK.xlsx (Morgan)", type=["xlsx"])
    rh   = st.file_uploader("Upload Timesheets RHHHSK.xlsx (Regency)", type=["xlsx"])

    col1, col2 = st.columns(2)
    with col1:
        year = st.number_input("Year", min_value=2020, value=datetime.now().year)
    with col2:
        month = st.selectbox(
            "Month",
            [
                "January", "February", "March", "April", "May", "June",
                "July", "August", "September", "October", "November", "December",
            ],
            index=datetime.now().month - 1,
        )

    # Preload staff names once files are uploaded
    morgan_staff = get_staff_names(mh) if mh else []
    regency_staff = get_staff_names(rh) if rh else []

    if mode == "All staff (both hotels)":
        if st.button("Generate timesheets for ALL staff"):
            if not rota or not mh or not rh:
                st.error("Please upload rota + both timesheet templates.")
            else:
                st.info("Reading rota…")
                schedule = build_schedule_from_rota(rota, year, month)

                st.info("Creating Morgan timesheet…")
                mh_out = fill_timesheet_workbook(
                    mh, schedule["Morgan"], year, month, "Morgan"
                )

                st.info("Creating Regency timesheet…")
                rh_out = fill_timesheet_workbook(
                    rh, schedule["Regency"], year, month, "Regency"
                )

                st.session_state.mh_bytes = mh_out.getvalue()
                st.session_state.rh_bytes = rh_out.getvalue()
                st.session_state.single_bytes = None
                st.session_state.month = month
                st.session_state.year = int(year)
                st.success("Timesheets generated! Scroll down to download.")

    else:  # Single staff mode
        st.subheader("Generate individual timesheet")

        hotel_choice = st.selectbox("Hotel", ["Morgan", "Regency"])

        if hotel_choice == "Morgan":
            staff_list = morgan_staff
            template_ok = mh is not None
        else:
            staff_list = regency_staff
            template_ok = rh is not None

        if staff_list:
            staff_name = st.selectbox("Staff member", staff_list)
        else:
            staff_name = st.text_input("Staff member name (as in timesheet B2)")

        if st.button("Generate individual timesheet"):
            if not rota:
                st.error("Please upload the rota file.")
            elif hotel_choice == "Morgan" and not mh:
                st.error("Please upload the Morgan timesheet file.")
            elif hotel_choice == "Regency" and not rh:
                st.error("Please upload the Regency timesheet file.")
            elif not staff_name:
                st.error("Please choose or type a staff name.")
            else:
                st.info("Reading rota…")
                schedule = build_schedule_from_rota(rota, year, month)

                if hotel_choice == "Morgan":
                    out = fill_timesheet_workbook(
                        mh,
                        schedule["Morgan"],
                        year,
                        month,
                        "Morgan",
                        staff_filter=staff_name,
                        single_sheet=True,
                    )
                else:
                    out = fill_timesheet_workbook(
                        rh,
                        schedule["Regency"],
                        year,
                        month,
                        "Regency",
                        staff_filter=staff_name,
                        single_sheet=True,
                    )

                st.session_state.single_bytes = out.getvalue()
                st.session_state.mh_bytes = None
                st.session_state.rh_bytes = None
                st.session_state.month = month
                st.session_state.year = int(year)
                st.session_state.single_label = f"{hotel_choice}_{staff_name}"
                st.success("Individual timesheet generated! Scroll down to download.")

    # Download area
    if st.session_state.mh_bytes and st.session_state.rh_bytes:
        st.markdown("### Download all-staff files")

        st.download_button(
            "Download Morgan (all staff)",
            st.session_state.mh_bytes,
            file_name=f"Morgan_Timesheet_{st.session_state.month}_{st.session_state.year}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key="download_morgan_all",
        )

        st.download_button(
            "Download Regency (all staff)",
            st.session_state.rh_bytes,
            file_name=f"Regency_Timesheet_{st.session_state.month}_{st.session_state.year}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key="download_regency_all",
        )

    if st.session_state.single_bytes:
        st.markdown("### Download individual file")

        label = st.session_state.single_label or "Individual"
        st.download_button(
            f"Download {label}.xlsx",
            st.session_state.single_bytes,
            file_name=f"{label}_{st.session_state.month}_{st.session_state.year}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key="download_single",
        )


if __name__ == "__main__":
    main()
