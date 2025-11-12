import streamlit as st
import pandas as pd
import os
from datetime import date

# --- SETTINGS ---
DATA_FILE = 'excel_leavelink.xlsx' 
EMPLOYEE_DATA_FILE = 'employee_data.xlsx' # New file for master data
COLUMNS = ['EmployeeName', 'StartDate', 'EndDate', 'LeaveType', 'Reason', 'Status']

# --- HELPER FUNCTIONS ---

def load_employee_data():
    """Loads the master employee data and their leave allotments."""
    try:
        df_emp = pd.read_excel(EMPLOYEE_DATA_FILE)
        # Set EmployeeName as the index for easy lookup
        df_emp = df_emp.set_index('EmployeeName')
        return df_emp
    except FileNotFoundError:
        st.error(f"FATAL ERROR: '{EMPLOYEE_DATA_FILE}' not found. Please create it.")
        return pd.DataFrame() # Return empty dataframe
    except Exception as e:
        st.error(f"Error reading '{EMPLOYEE_DATA_FILE}': {e}")
        return pd.DataFrame()

def load_data():
    """
    Loads leave requests from the Excel file.
    NEW: This function also calculates the duration of each leave request.
    """
    try:
        # Load the file *without* specifying an index column first.
        df = pd.read_excel(DATA_FILE)
        
        if "RequestID" in df.columns:
            df = df.set_index("RequestID")
        
        if df.empty:
             # Return empty dataframe with duration column
             return pd.DataFrame(columns=COLUMNS + ['DurationDays'])

        if 'EmployeeName' not in df.columns:
             df = pd.read_excel(DATA_FILE) 
             if 'EmployeeName' not in df.columns:
                st.warning("File is empty or 'EmployeeName' column is missing. Re-initializing.")
                return pd.DataFrame(columns=COLUMNS + ['DurationDays'])
        
        # --- NEW CODE TO CALCULATE DURATION ---
        # Ensure date columns are proper datetime objects for calculation
        df['StartDate'] = pd.to_datetime(df['StartDate'])
        df['EndDate'] = pd.to_datetime(df['EndDate'])
        # Calculate duration. +1 to include the start day.
        df['DurationDays'] = (df['EndDate'] - df['StartDate']).dt.days + 1
        # --- END OF NEW CODE ---
             
        return df
        
    except FileNotFoundError:
        st.error(f"FATAL ERROR: The file '{DATA_FILE}' was not found.")
        st.error("Please make sure your 'excel_leavelink.xlsx' file is in the same folder as the 'app.py' script.")
        return pd.DataFrame(columns=COLUMNS + ['DurationDays'])
    except Exception as e:
        st.error(f"There was an error reading your Excel file: {e}")
        return pd.DataFrame(columns=COLUMNS + ['DurationDays'])


def save_data(df):
    """Saves the dataframe back to the Excel file."""
    # We save with index=True so the Request ID (index) is preserved
    df.to_excel(DATA_FILE, index=True, index_label="RequestID", engine='openpyxl')

# --- PAGE CONFIGURATION ---
st.set_page_config(
    page_title="LeaveLink MVP",
    page_icon="📄",
    layout="centered"
)

# --- (======================================================) ---
# --- (           ALL-IN-ONE CSS STYLING               ) ---
# --- (  This styles everything without a config.toml  ) ---
# --- (======================================================) ---
st.markdown("""
<style>
    /* === 1. MAIN PAGE === */
    
    /* Set main page background to white */
    .appview-container .main .block-container {
        background-color: #FFFFFF;
        color: #111111; /* Force text to black */
    }

    /* Force all headers on main page to be black */
    .appview-container .main h1,
    .appview-container .main h2,
    .appview-container .main h3,
    .appview-container .main h4,
    .appview-container .main h5,
    .appview-container .main h6 {
        color: #111111;
    }
    
    /* Force text in st.info/st.success/st.error to be black */
    div[data-baseweb="alert"] > div {
        color: #111111;
    }

    /* === 2. SIDEBAR === */
    
    /* Set sidebar background to dark green */
    [data-testid="stSidebar"] {
        background-color: #00684A;
    }
    
    /* Set all text (titles, radio labels, etc.) in the sidebar to white */
    [data-testid="stSidebar"] div,
    [data-testid="stSidebar"] label,
    [data-testid="stSidebar"] h1,
    [data-testid="stSidebar"] p,
    [data-testid="stSidebar"] .stRadio {
        color: #FFFFFF;
    }
    
    /* Set the "LeaveLink" title in the sidebar to white */
    [data-testid="stSidebar"] h1 {
        color: #FFFFFF;
    }

</style>
""", unsafe_allow_html=True)
# --- (======================================================) ---
# --- (               END OF CSS BLOCK                   ) ---
# --- (======================================================) ---


# --- LOAD DATA (BOTH FILES) ---
df = load_data()
employee_master_data = load_employee_data() # Load the new employee master file

# Ensure the request index is named RequestID, if it's not already
if df.index.name != "RequestID":
    df.index.name = "RequestID"


# --- SIDEBAR NAVIGATION ---
with st.sidebar:
    st.title("LeaveLink") 
    st.write("A Point Digital HR Solution (Demo)")
    st.divider()
    
    view_selection = st.radio(
        "Select Your View:",
        ("Employee Portal", "Manager Dashboard")
    )

# --- =================== ---
# --- EMPLOYEE PORTAL ---
# --- =================== ---
if view_selection == "Employee Portal":
    
    st.header("Employee Self-Service Portal")
    
    # Check if employee data is loaded, otherwise stop
    if employee_master_data.empty:
        st.error("Cannot proceed. Please fix 'employee_data.xlsx' configuration.")
    
    # --- (UPDATED) LOGIN SYSTEM ---
    elif 'current_user' not in st.session_state:
        st.write("Welcome! Please select your name to log in.")
        
        # Get all unique employee names from the *master file*
        all_employees = employee_master_data.index.tolist()
        
        if not all_employees:
            all_employees = ["No employees found in master file"]
            
        selected_user = st.selectbox("Select Your User (Demo)", options=all_employees)
        
        if st.button("Log In"):
            if selected_user not in employee_master_data.index:
                st.error(f"User '{selected_user}' not found in employee_data.xlsx.")
            else:
                st.session_state['current_user'] = selected_user
                st.rerun()
    
    # --- IF LOGGED IN, SHOW THE DASHBOARD ---
    else:
        current_user = st.session_state['current_user']
        st.header(f"Welcome, {current_user}!")
        
        if st.button("Log Out"):
            del st.session_state['current_user']
            st.rerun()

        # Get this user's requests from the main 'df'
        my_requests = df[df['EmployeeName'].astype(str) == current_user]
        my_approved_requests = my_requests[my_requests['Status'] == 'Approved']

        # --- (NEW) CALCULATE BALANCES ---
        try:
            # 1. Get Total Allotment from master file
            user_allotment = employee_master_data.loc[current_user]
            total_vacation = user_allotment['TotalVacation']
            total_sick = user_allotment['TotalSick']
            total_personal = user_allotment['TotalPersonal']
            
            # 2. Calculate Days Taken from 'df'
            days_taken_vacation = my_approved_requests[my_approved_requests['LeaveType'] == 'Vacation']['DurationDays'].sum()
            days_taken_sick = my_approved_requests[my_approved_requests['LeaveType'] == 'Sick']['DurationDays'].sum()
            days_taken_personal = my_approved_requests[my_approved_requests['LeaveType'] == 'Personal']['DurationDays'].sum()

            # 3. Calculate Final Balances
            remaining_vacation = total_vacation - days_taken_vacation
            remaining_sick = total_sick - days_taken_sick
            remaining_personal = total_personal - days_taken_personal
        
        except KeyError:
            st.error(f"Could not find leave data for '{current_user}' in 'employee_data.xlsx'.")
            # Set defaults to avoid crashing
            remaining_vacation, remaining_sick, remaining_personal = 0, 0, 0
        except TypeError:
            st.error("Error calculating balances. Check if all data in 'employee_data.xlsx' is numeric.")
            remaining_vacation, remaining_sick, remaining_personal = 0, 0, 0


        # --- (UPDATED) Employee Dashboard (KPIs) ---
        with st.container(border=True):
            st.subheader("Your Personal Leave Balance")
            
            col1, col2, col3 = st.columns(3)
            # Show balances
            col1.metric("Vacation Days Left", f"{remaining_vacation}")
            col2.metric("Sick Days Left", f"{remaining_sick}")
            col3.metric("Personal Days Left", f"{remaining_personal}")
        
        st.divider()

        # --- New Request Form ---
        with st.container(border=True):
            st.subheader("Submit a New Leave Request")
            
            with st.form(key='leave_form'):
                # Get leave types from our new file
                leave_type_options = ["Vacation", "Sick", "Personal", "Other"]
                if not employee_master_data.empty:
                    # Dynamically get leave types from columns (excluding total)
                     leave_type_options = [col.replace('Total', '') for col in employee_master_data.columns] + ["Other"]
                     # A quick way to remove duplicates and keep order
                     leave_type_options = list(dict.fromkeys(leave_type_options)) 
                
                leave_type = st.selectbox("Leave Type", leave_type_options)
                
                col1, col2 = st.columns(2)
                with col1:
                    start_date = st.date_input("Start Date", min_value=date.today())
                with col2:
                    end_date = st.date_input("End Date", min_value=start_date)
                    
                reason = st.text_area("Reason (Optional)")
                submit_button = st.form_submit_button(label='Submit Request')

            if submit_button:
                # --- (NEW) VALIDATE BALANCE BEFORE SUBMITTING ---
                days_requested = (end_date - start_date).days + 1
                can_submit = True
                
                if leave_type == "Vacation" and days_requested > remaining_vacation:
                    st.error(f"You only have {remaining_vacation} vacation days left. Cannot request {days_requested} days.")
                    can_submit = False
                elif leave_type == "Sick" and days_requested > remaining_sick:
                    st.error(f"You only have {remaining_sick} sick days left. Cannot request {days_requested} days.")
                    can_submit = False
                elif leave_type == "Personal" and days_requested > remaining_personal:
                    st.error(f"You only have {remaining_personal} personal days left. Cannot request {days_requested} days.")
                    can_submit = False
                elif leave_type == "Other":
                    pass # "Other" leave type doesn't check balance
                
                if can_submit:
                    employee_name = st.session_state['current_user']
                    
                    new_request = {
                        'EmployeeName': employee_name, 'StartDate': start_date, 'EndDate': end_date,
                        'LeaveType': leave_type, 'Reason': reason, 'Status': 'Pending',
                        'DurationDays': days_requested # Save the duration
                    }
                    new_request_df = pd.DataFrame([new_request])
                    
                    next_id = df.index.max() + 1 if not df.empty else 0
                    new_request_df.index = [next_id]
                    new_request_df.index.name = "RequestID"
                    
                    df = pd.concat([df, new_request_df])
                    
                    save_data(df)
                    st.success('Your leave request has been submitted successfully!')
                    st.balloons()
                    st.rerun()

        # Employee's Request List
        with st.container(border=True):
            st.subheader("Your Submitted Requests")
            if not my_requests.empty:
                # Display the dataframe, including the new DurationDays column
                st.dataframe(my_requests[['StartDate', 'EndDate', 'DurationDays', 'LeaveType', 'Reason', 'Status']], use_container_width=True)
            else:
                st.info("You have not submitted any requests under this name.")


# --- =================== ---
# --- MANAGER DASHBOARD ---
# --- =================== ---
elif view_selection == "Manager Dashboard":
    
    st.header("Manager & HR Dashboard")
    
    # Check if employee data is loaded
    if employee_master_data.empty:
        st.error("Cannot proceed. Please fix 'employee_data.xlsx' configuration.")
    else:
        # --- (UPDATED TABS) ---
        tab1, tab2, tab3 = st.tabs(["Action Center", "Full Request History", "Employee Balances"])

        with tab1:
            # --- Manager Dashboard (KPIs) in a native container ---
            with st.container(border=True):
                st.subheader("Organizational Overview")
                
                pending_count = len(df[df['Status'] == 'Pending'])
                approved_count = len(df[df['Status'] == 'Approved'])
                employee_count = len(employee_master_data.index) # Get count from master file
                
                col1, col2, col3 = st.columns(3)
                col1.metric("⏳ Total Pending Requests", f"{pending_count}") 
                col2.metric("✅ Total Approved Requests", f"{approved_count}")
                col3.metric("👥 Total Employees", f"{employee_count}")
            
            st.divider()

            # --- "ACTION BY ID" WORKFLOW ---
            with st.container(border=True):
                st.subheader("Action Center")
                pending_requests = df[df['Status'] == 'Pending']
                
                if pending_requests.empty:
                    st.success("No pending requests to action. Great job!")
                else:
                    st.write("The following requests are pending approval:")
                    # Show pending requests with duration
                    st.dataframe(pending_requests[['EmployeeName', 'StartDate', 'EndDate', 'DurationDays', 'LeaveType', 'Reason']], use_container_width=True)
                    
                    st.write("---")
                    
                    valid_pending_ids = pending_requests.index.tolist()
                    
                    selected_index = st.selectbox(
                        "Select the Request ID (from the first column) to action:",
                        options=valid_pending_ids
                    )
                    
                    col1, col2 = st.columns(2)
                    with col1:
                        if st.button('Approve', use_container_width=True, type="primary"):
                            if selected_index in valid_pending_ids:
                                df.loc[selected_index, 'Status'] = 'Approved'
                                save_data(df)
                                st.success(f"Request {selected_index} Approved.")
                                st.rerun()
                            else:
                                st.error(f"Error: ID {selected_index} is not a valid pending request.")
                            
                    with col2:
                        if st.button('Deny', use_container_width=True, type="secondary"):
                            if selected_index in valid_pending_ids:
                                df.loc[selected_index, 'Status'] = 'Denied'
                                save_data(df)
                                st.error(f"Request {selected_index} Denied.")
                                st.rerun()
                            else:
                                st.error(f"Error: ID {selected_index} is not a valid pending request.")

        with tab2:
            st.subheader("Full Request History")
            st.write("All requests from all employees, sorted by most recent.")
            st.dataframe(df.sort_index(ascending=False), use_container_width=True)
            
        with tab3:
            # --- (NEW) EMPLOYEE BALANCES TAB ---
            st.subheader("Employee Leave Balances")
            st.write("This shows the total allotments for all employees (from 'employee_data.xlsx').")
            
            # We can just display the master file directly
            st.dataframe(employee_master_data, use_container_width=True)