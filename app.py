import streamlit as st
import pandas as pd
import re
import os
import xlwings as xw

st.set_page_config(page_title="Live Excel Chatbot", page_icon="🤖")
st.title("🤖 Live Excel Chatbot")
st.caption("Free local chatbot • Direct live Excel updates • No API required")

COLUMNS = [
    "e_id", "e_f_name", "e_l_name", "e_email",
    "e_dept", "e_salary", "ej_date", "e_age"
]
EDITABLE = [
    "e_f_name", "e_l_name", "e_email",
    "e_dept", "e_salary", "ej_date", "e_age"
]

st.subheader("Connect your Excel workbook")
file_path = st.text_input(
    "Enter the full Excel file path",
    placeholder=r"C:\Users\DELL\Desktop\SQL\employees.xlsx"
)
st.caption("Tip: In File Explorer, right-click your Excel file, select Copy as path, and paste it above.")
st.info("For live updates while the workbook is open, this app uses Microsoft Excel desktop via xlwings. Keep the workbook editable (not Read-Only or Protected View).")


def normalize_id(value):
    """Normalize numeric employee IDs such as 101, 101.0, or ' 101 '."""
    if pd.isna(value):
        return ""
    text_value = str(value).strip()
    try:
        number = float(text_value)
        if number.is_integer():
            return str(int(number))
        return str(number)
    except (ValueError, TypeError):
        return text_value


def normalize_path(path):
    return os.path.normcase(os.path.abspath(os.path.expanduser(path.strip().strip('"'))))


def find_open_workbook(path):
    """Find workbook open in any Excel instance; return (app, workbook)."""
    target = normalize_path(path)
    try:
        for app in xw.apps:
            try:
                for wb in app.books:
                    try:
                        if normalize_path(wb.fullname) == target:
                            return app, wb
                    except Exception:
                        continue
            except Exception:
                continue
    except Exception:
        pass
    return None, None


def get_or_open_workbook(path):
    app, wb = find_open_workbook(path)
    if wb is not None:
        return app, wb, False
    app = xw.App(visible=True, add_book=False)
    try:
        wb = app.books.open(path, read_only=False)
    except Exception:
        app.quit()
        raise
    return app, wb, True


def dataframe_from_values(values):
    if not values:
        raise ValueError("The Excel worksheet is empty.")
    if not isinstance(values[0], list):
        values = [values]
    headers = [str(h).strip() if h is not None else h for h in values[0]]
    return pd.DataFrame(values[1:], columns=headers)


def read_dataframe_from_excel(path):
    """Read the current workbook values from open Excel when available, else disk."""
    app, wb = find_open_workbook(path)
    if wb is not None:
        values = wb.sheets[0].used_range.value
        df = dataframe_from_values(values)
    else:
        df = pd.read_excel(path)
        df.columns = [str(c).strip() for c in df.columns]

    missing = [col for col in COLUMNS if col not in df.columns]
    if missing:
        raise ValueError(f"Missing required columns: {missing}")
    df["e_id"] = df["e_id"].apply(normalize_id)
    df["e_salary"] = pd.to_numeric(df["e_salary"], errors="coerce")
    df["e_age"] = pd.to_numeric(df["e_age"], errors="coerce")
    return df


def ids_match(left, right):
    return normalize_id(left) == normalize_id(right)


def save_cell(path, employee_id, column, new_value):
    if column not in EDITABLE:
        raise ValueError(f"Column '{column}' is not allowed to be edited.")
    app, wb, opened_by_app = get_or_open_workbook(path)
    try:
        ws = wb.sheets[0]
        headers = {}
        for col_num in range(1, ws.used_range.last_cell.column + 1):
            header = ws.cells(1, col_num).value
            if header is not None:
                headers[str(header).strip()] = col_num
        if "e_id" not in headers or column not in headers:
            raise ValueError("Required column header not found in the worksheet.")

        id_col = headers["e_id"]
        target_col = headers[column]
        last_row = ws.used_range.last_cell.row
        found_row = None
        for row_num in range(2, last_row + 1):
            current_id = ws.cells(row_num, id_col).value
            if current_id is not None and ids_match(current_id, employee_id):
                found_row = row_num
                break
        if found_row is None:
            raise ValueError(f"Employee ID {employee_id} not found in Excel.")

        ws.cells(found_row, target_col).value = new_value
        wb.save()
        return f"Updated employee {normalize_id(employee_id)}: {column} = {new_value}. Saved in the original workbook."
    finally:
        # Leave Excel/workbook open if the user already had it open.
        if opened_by_app:
            wb.close()
            app.quit()


def load_data(path):
    return read_dataframe_from_excel(path)


def get_answer(prompt, df):
    p = prompt.lower()
    # Each new question clears any previously saved result table.
    st.session_state["answer_table"] = None

    if "how many employees" in p:
        dept = find_department(p, df)
        if dept:
            filtered = df[df["e_dept"].astype(str).str.lower() == dept.lower()]
            return f"There are {len(filtered)} employees in {dept}."
        return f"Total employees: {len(df)}"

    if any(word in p for word in ["show", "list", "display"]) and ("department" in p or " in " in p):
        dept = find_department(p, df)
        if dept:
            filtered = df[df["e_dept"].astype(str).str.lower() == dept.lower()]
            if filtered.empty:
                return f"No employees found in {dept}."
            st.session_state["answer_table"] = filtered.copy()
            return f"Found {len(filtered)} employees in {dept}:"

    if "highest salary" in p or "maximum salary" in p:
        valid = df.dropna(subset=["e_salary"])
        if valid.empty:
            return "No salary data available."
        row = valid.loc[valid["e_salary"].idxmax()]
        return f"{row['e_f_name']} {row['e_l_name']} has the highest salary: {row['e_salary']:,.0f}"

    if "lowest salary" in p or "minimum salary" in p:
        valid = df.dropna(subset=["e_salary"])
        if valid.empty:
            return "No salary data available."
        row = valid.loc[valid["e_salary"].idxmin()]
        return f"{row['e_f_name']} {row['e_l_name']} has the lowest salary: {row['e_salary']:,.0f}"

    if "average salary" in p:
        return f"Average salary: {df['e_salary'].mean():,.2f}"
    if "total salary" in p or "salary expense" in p:
        return f"Total salary: {df['e_salary'].sum():,.2f}"

    match = re.search(r"\b(\d+)\b", p)
    if match and any(word in p for word in ["find", "search", "details"]):
        emp_id = normalize_id(match.group(1))
        result = df[df["e_id"].apply(normalize_id) == emp_id]
        if result.empty:
            return f"Employee ID {emp_id} not found."
        st.session_state["answer_table"] = result.copy()
        row = result.iloc[0]
        return f"Found {row['e_f_name']} {row['e_l_name']}. Employee details:"

    return (
        "I couldn't understand the question. Try:\n"
        "- How many employees are there?\n"
        "- How many employees are in IT?\n"
        "- Show employees in HR\n"
        "- Who has the highest salary?\n"
        "- Calculate average salary\n"
        "- Find employee ID 101"
    )


def find_department(prompt, df):
    departments = df["e_dept"].dropna().astype(str).unique()
    for dept in departments:
        if dept.lower() in prompt.lower():
            return dept
    return None


def prepare_update(prompt, df):
    p = prompt.lower()
    id_match = re.search(r"\b(\d+)\b", p)
    if not id_match:
        return None
    employee_id = normalize_id(id_match.group(1))
    employee = df[df["e_id"].apply(normalize_id) == employee_id]
    if employee.empty:
        return {"error": f"Employee {employee_id} not found. Check that the chatbot is connected to the correct workbook and that this ID exists."}

    match = re.search(r"salary\s+(?:to|as)\s+(\d+(?:\.\d+)?)", p)
    if match:
        return {"action": "update", "employee_id": employee_id, "column": "e_salary", "value": float(match.group(1))}
    match = re.search(r"age\s+(?:to|as)\s+(\d+)", p)
    if match:
        return {"action": "update", "employee_id": employee_id, "column": "e_age", "value": int(match.group(1))}
    match = re.search(r"department\s+(?:to|as)\s+([a-zA-Z]+)", p)
    if match:
        return {"action": "update", "employee_id": employee_id, "column": "e_dept", "value": match.group(1).title()}
    match = re.search(r"email\s+(?:to|as)\s+([\w.@+-]+)", p)
    if match:
        return {"action": "update", "employee_id": employee_id, "column": "e_email", "value": match.group(1)}
    match = re.search(r"first name\s+(?:to|as)\s+([a-zA-Z]+)", p)
    if match:
        return {"action": "update", "employee_id": employee_id, "column": "e_f_name", "value": match.group(1).title()}
    match = re.search(r"last name\s+(?:to|as)\s+([a-zA-Z]+)", p)
    if match:
        return {"action": "update", "employee_id": employee_id, "column": "e_l_name", "value": match.group(1).title()}
    return None


if file_path:
    file_path = file_path.strip().strip('"')
    if not os.path.exists(file_path):
        st.error("File not found. Check the path you entered.")
    else:
        try:
            df = load_data(file_path)
            st.success("Connected to Excel workbook!")
            st.subheader("Live Excel Data")
            st.dataframe(df, use_container_width=True)
            st.info("Confirmed updates are saved to the same workbook. If Excel is open, the cell should update immediately.")

            if "history" not in st.session_state:
                st.session_state.history = []
            if "pending" not in st.session_state:
                st.session_state.pending = None
            if "answer_table" not in st.session_state:
                st.session_state.answer_table = None

            # Render saved chat messages, including result tables retained across reruns.
            for msg in st.session_state.history:
                with st.chat_message(msg["role"]):
                    st.write(msg["content"])
                    if msg.get("table") is not None:
                        st.dataframe(msg["table"], use_container_width=True, hide_index=True)

            if st.session_state.pending:
                pending = st.session_state.pending
                st.warning("Review this change before applying it.")
                st.json(pending)
                col1, col2 = st.columns(2)
                with col1:
                    if st.button("Confirm and Save to Excel", type="primary"):
                        try:
                            result = save_cell(file_path, pending["employee_id"], pending["column"], pending["value"])
                            st.session_state.pending = None
                            st.success(result)
                            st.session_state.history.append({"role": "assistant", "content": result})
                            st.rerun()
                        except Exception as e:
                            st.error(f"Save failed: {e}")
                            st.warning("Check that the workbook is not Read-Only/Protected View and Excel allows editing. This app edits through Excel, so the workbook can remain open.")
                with col2:
                    if st.button("Cancel"):
                        st.session_state.pending = None
                        st.rerun()

            prompt = st.chat_input("Ask or update your Excel data...")
            if prompt:
                st.session_state["answer_table"] = None
                st.session_state.history.append({"role": "user", "content": prompt})
                if any(word in prompt.lower() for word in ["update", "change", "modify"]):
                    update = prepare_update(prompt, df)
                    if update and "error" in update:
                        answer = update["error"]
                    elif update:
                        st.session_state.pending = update
                        answer = (
                            f"Proposed change: Employee {update['employee_id']}, "
                            f"{update['column']} → {update['value']}. Review and confirm."
                        )
                    else:
                        answer = (
                            "I couldn't understand the update. Try:\n"
                            "Change employee 101 salary to 35000\n"
                            "Update employee 102 age to 25\n"
                            "Change employee 103 department to HR\n"
                            "Update employee 104 email to new@email.com\n"
                            "Change employee 105 first name to Rahul\n"
                            "Change employee 106 last name to Sharma"
                        )
                else:
                    answer = get_answer(prompt, df)
                st.session_state.history.append({
                    "role": "assistant",
                    "content": answer,
                    "table": st.session_state.get("answer_table")
                })
                st.rerun()
        except Exception as e:
            st.error(f"Error reading Excel file: {e}")
else:
    st.info("Enter your Excel workbook path above to connect.")
