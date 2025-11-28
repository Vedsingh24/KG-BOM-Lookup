# Login_Access_Control.py
"""
Plain-text user management.
users.xlsx columns:
    username | password | role | active
"""

import os
import io
from typing import Optional
import pandas as pd

USERS_LOCAL_FILE = "./users.xlsx"
USERS_SHEET = "users"

# -------------------------
# Load / Save Users
# -------------------------
def load_users_local() -> pd.DataFrame:
    """
    Loads users.xlsx.
    If not existing, creates default admin user: admin / admin123
    """
    if not os.path.exists(USERS_LOCAL_FILE):
        df = pd.DataFrame([{
            "username": "admin",
            "password": "admin123",   # plain text
            "role": "admin",
            "active": "True"
        }])
        df.to_excel(USERS_LOCAL_FILE, index=False, sheet_name=USERS_SHEET)
        return df

    try:
        df = pd.read_excel(USERS_LOCAL_FILE, sheet_name=USERS_SHEET, dtype=str)
        return df
    except Exception as e:
        raise RuntimeError(f"Failed to load local users file: {e}")


def save_users_local(df: pd.DataFrame):
    df.to_excel(USERS_LOCAL_FILE, index=False, sheet_name=USERS_SHEET)


# -------------------------
# Authentication
# -------------------------
def authenticate(username: str, password: str, users_df: Optional[pd.DataFrame] = None):
    """
    Simple plain-text authentication.
    """
    if users_df is None:
        users_df = load_users_local()
    row = users_df.loc[users_df["username"] == username]

    if row.empty:
        return {"success": False, "message": "Unknown user", "role": None}

    row = row.iloc[0]

    if str(row.get("active", "True")).lower() not in ("true", "1", "yes"):
        return {"success": False, "message": "User inactive", "role": None}

    if password == row.get("password"):
        return {"success": True, "message": "Authenticated", "role": row.get("role", "user")}

    return {"success": False, "message": "Invalid password", "role": None}


# -------------------------
# Admin helpers
# -------------------------
def add_user(username: str, password: str, role="user"):
    df = load_users_local()
    if username in df["username"].values:
        raise ValueError("User already exists")

    new = {
        "username": username,
        "password": password,
        "role": role,
        "active": "True"
    }

    df = pd.concat([df, pd.DataFrame([new])], ignore_index=True)
    save_users_local(df)
    return df


def remove_user(username: str):
    df = load_users_local()
    df = df[df["username"] != username]
    save_users_local(df)
    return df


def set_user_active(username: str, active: bool):
    df = load_users_local()
    df.loc[df["username"] == username, "active"] = str(active)
    save_users_local(df)
    return df


if __name__ == "__main__":
    df = load_users_local()
    print("Users loaded:", df)
