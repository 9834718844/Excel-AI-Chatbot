import re
import pandas as pd
import streamlit as st
from supabase import create_client, Client

st.set_page_config(page_title="Employee AI Chatbot", page_icon="🤖", layout="wide")
st.title("🤖 Employee AI Chatbot")
st.caption("Cloud-connected employee chatbot • Supabase database")

TABLE_NAME = "employees"
COLUMNS = [
    "e_id", "e_f_name", "e_l_name", "e_email",
    "e_dept", "e_salary", "ej_date", "e_age"
]
EDITABLE = [
    "e_f_name", "e_l_name", "e_email",
    "e_dept", "e_salary", "ej_date", "e_age"
]


@st.cache_resource
def get_supabase_client() -> Client:
    """Create one reusable Supabase client using server-side Streamlit secrets."""
    url = st.secrets["supabase"]["url"]
    key = st.secrets["supabase"]["secret_key"]
    return create_client(url, key)


def normalize_id(value):
    if pd.isna(value):
        return ""
    value = str(value).strip()
    try:
        number = float(value)
        return str(int(number)) if number.is_integer() else str(number)
    except (ValueError, TypeError):
        return value


def load_employees(client: Client) -> pd.DataFrame:
    """Read every row in pages, avoiding the API's default row limit."""
    rows = []
    page_size = 1000
    start = 0

    while True:
        response = (
            client.table(TABLE_NAME)
            .select("*")
            .order("e_id")
            .range(start, start + page_size - 1)
            .execute()
        )
        batch = response.data or []
        rows.extend(batch)
        if len(batch) < page_size:
            break
        start += page_size

    df = pd.DataFrame(rows)
    if df.empty:
        return pd.DataFrame(columns=COLUMNS)

    missing = [column for column in COLUMNS if column not in df.columns]
    if missing:
        raise ValueError(
            f"Supabase table '{TABLE_NAME}' is missing these columns: {missing}"
        )

    df["e_id"] = df["e_id"].apply(normalize_id)
    df["e_salary"] = pd.to_numeric(df["e_salary"], errors="coerce")
    df["e_age"] = pd.to_numeric(df["e_age"], errors="coerce")
    return df


def update_employee(client: Client, employee_id, column, value):
    """Update one allowed column for one employee ID."""
    if column not in EDITABLE:
        raise ValueError(f"Editing column '{column}' is not allowed.")

    response = (
        client.table(TABLE_NAME)
        .update({column: value})
        .eq("e_id", employee_id)
        .execute()
    )
    if not response.data:
        raise ValueError(
            f"No row was updated for employee ID {employee_id}. "
            "Check the ID and table permissions."
        )
    return response.data[0]


def find_department(prompt, df):
    for dept in df["e_dept"].dropna().astype(str).unique():
        if dept.lower() in prompt.lower():
            return dept
    return None


def get_answer(prompt, df):
    p = prompt.lower()
    st.session_state["answer_table"] = None

    if "how many employees" in p or "total employees" in p:
        dept = find_department(p, df)
        if dept:
            filtered = df[df["e_dept"].astype(str).str.lower() == dept.lower()]
            return f"There are {len(filtered)} employees in {dept}."
        return f"Total employees: {len(df)}"

    if any(word in p for word in ["show", "list", "display"]) and (
        "department" in p or " in " in p
    ):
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
        return (
            f"{row['e_f_name']} {row['e_l_name']} has the highest salary: "
            f"{row['e_salary']:,.2f}"
        )

    if "lowest salary" in p or "minimum salary" in p:
        valid = df.dropna(subset=["e_salary"])
        if valid.empty:
            return "No salary data available."
        row = valid.loc[valid["e_salary"].idxmin()]
        return (
            f"{row['e_f_name']} {row['e_l_name']} has the lowest salary: "
            f"{row['e_salary']:,.2f}"
        )

    if "average salary" in p:
        return f"Average salary: {df['e_salary'].mean():,.2f}"

    if "total salary" in p or "salary expense" in p:
        return f"Total salary: {df['e_salary'].sum():,.2f}"

    match = re.search(r"\b(\d+)\b", p)
    if match and any(word in p for word in ["find", "search", "details"]):
        emp_id = normalize_id(match.group(1))
        result = df[df["e_id"] == emp_id]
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


def prepare_update(prompt, df):
    p = prompt.lower()
    id_match = re.search(r"\b(\d+)\b", p)
    if not id_match:
        return None

    employee_id = normalize_id(id_match.group(1))
    employee = df[df["e_id"] == employee_id]
    if employee.empty:
        return {"error": f"Employee {employee_id} not found."}

    patterns = [
        (r"salary\s+(?:to|as)\s+(\d+(?:\.\d+)?)", "e_salary", float),
        (r"age\s+(?:to|as)\s+(\d+)", "e_age", int),
        (r"department\s+(?:to|as)\s+([a-zA-Z ]+)", "e_dept", str),
        (r"email\s+(?:to|as)\s+([\w.@+-]+)", "e_email", str),
        (r"first name\s+(?:to|as)\s+([a-zA-Z]+)", "e_f_name", str),
        (r"last name\s+(?:to|as)\s+([a-zA-Z]+)", "e_l_name", str),
    ]

    for pattern, column, converter in patterns:
        match = re.search(pattern, p)
        if match:
            value = converter(match.group(1).strip())
            if column in ["e_dept", "e_f_name", "e_l_name"]:
                value = value.title()
            return {
                "action": "update",
                "employee_id": employee_id,
                "column": column,
                "value": value,
            }
    return None


try:
    supabase = get_supabase_client()
    df = load_employees(supabase)
    st.success(f"Connected to Supabase • {len(df):,} employee records loaded")

    with st.expander("View employee database", expanded=True):
        st.dataframe(df, use_container_width=True, hide_index=True)

    if "history" not in st.session_state:
        st.session_state.history = []
    if "pending" not in st.session_state:
        st.session_state.pending = None
    if "answer_table" not in st.session_state:
        st.session_state.answer_table = None

    st.subheader("Chat with your employee database")

    for msg in st.session_state.history:
        with st.chat_message(msg["role"]):
            st.write(msg["content"])
            if msg.get("table") is not None:
                st.dataframe(msg["table"], use_container_width=True, hide_index=True)

    if st.session_state.pending:
        pending = st.session_state.pending
        st.warning("Review this proposed database change before applying it.")
        st.json(pending)
        col1, col2 = st.columns(2)
        with col1:
            if st.button("Confirm and update Supabase", type="primary"):
                try:
                    updated = update_employee(
                        supabase,
                        pending["employee_id"],
                        pending["column"],
                        pending["value"],
                    )
                    st.session_state.pending = None
                    st.session_state.history.append({
                        "role": "assistant",
                        "content": (
                            f"Updated employee {pending['employee_id']} in Supabase: "
                            f"{pending['column']} = {pending['value']}."
                        ),
                    })
                    st.rerun()
                except Exception as exc:
                    st.error(f"Update failed: {exc}")
        with col2:
            if st.button("Cancel update"):
                st.session_state.pending = None
                st.rerun()

    prompt = st.chat_input("Ask about employees or request an update...")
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
                    f"{update['column']} → {update['value']}. "
                    "Review the details above and confirm to save to Supabase."
                )
            else:
                answer = (
                    "I couldn't understand that update. Examples:\n"
                    "- Change employee 63 salary to 35000\n"
                    "- Update employee 64 age to 25\n"
                    "- Change employee 65 department to HR\n"
                    "- Update employee 66 email to new@email.com\n"
                    "- Change employee 67 first name to Rahul"
                )
        else:
            answer = get_answer(prompt, df)

        st.session_state.history.append({
            "role": "assistant",
            "content": answer,
            "table": st.session_state.get("answer_table"),
        })
        st.rerun()

except KeyError:
    st.error(
        "Supabase secrets are missing. Create .streamlit/secrets.toml using "
        "the example provided, then restart the app."
    )
except Exception as exc:
    st.error(f"Could not connect to Supabase: {exc}")
    st.info(
        "Check your Project URL, server-side Secret key, internet connection, "
        "table name, column names, and Supabase Row Level Security policies."
    )
