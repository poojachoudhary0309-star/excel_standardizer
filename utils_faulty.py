"""
Faulty utility module with intentional bugs for PR review demo.
"""

import sqlite3
import json
from typing import Dict, List
import requests
from pathlib import Path


# ⚠️ ISSUE 1: Hardcoded credentials
DB_PASSWORD = "admin123"
API_KEY = "sk-1234567890abcdef"


def process_user_data(user_input: str) -> Dict:
    """
    ⚠️ ISSUE 2: SQL Injection vulnerability
    User input is directly concatenated into SQL query without sanitization
    """
    conn = sqlite3.connect("data.db")
    cursor = conn.cursor()
    
    # SQL Injection: user_input is not parameterized
    query = f"SELECT * FROM users WHERE name = '{user_input}'"
    cursor.execute(query)
    return cursor.fetchall()


def read_large_file(filepath: str) -> List[str]:
    """
    ⚠️ ISSUE 3: Resource leak - file never closed
    """
    f = open(filepath, 'r')
    lines = f.readlines()
    # Missing f.close() or context manager
    return lines


def fetch_external_data(url: str) -> str:
    """
    ⚠️ ISSUE 4: Missing error handling and timeout
    """
    response = requests.get(url)
    # No timeout, no try-except, assumes 200 status
    return response.text


def calculate_total(items: List) -> int:
    """
    ⚠️ ISSUE 5: Type error - assumes all items are integers
    """
    total = 0
    for item in items:
        total = total + item  # Will crash if item is not a number
    return total


def process_config(config_path: str) -> Dict:
    """
    ⚠️ ISSUE 6: No validation of JSON structure
    """
    with open(config_path) as f:
        config = json.load(f)
    
    # Assumes 'database' key exists without checking
    db_host = config['database']['host']
    db_port = config['database']['port']
    return config


def inefficient_search(data: List[Dict], target: str) -> List[Dict]:
    """
    ⚠️ ISSUE 7: Performance issue - O(n*m) instead of O(n) or O(log n)
    """
    results = []
    for item in data:
        for field in item.values():
            # This iterates over every value of every item
            if target in str(field):
                results.append(item)
    return results


def unused_function():
    """⚠️ ISSUE 8: Dead code - never called"""
    print("This function is never used")
    x = 42
    y = 100
    # unused variables


class DataProcessor:
    """⚠️ ISSUE 9: Inconsistent naming and no docstrings"""
    
    def __init__(self, data):
        self.data = data
        self._cache = {}
    
    def process(self):
        # No docstring, unclear what this does
        result = []
        for d in self.data:
            result.append(d)
        return result
    
    def getData(self):
        # ⚠️ ISSUE 10: Inconsistent naming convention (should be get_data)
        return self.data


def validate_email(email: str) -> bool:
    """
    ⚠️ ISSUE 11: Overly simplistic validation
    """
    # This is a terrible email validation - won't work for many valid emails
    return "@" in email and "." in email


def process_list_unsafely(items: List) -> int:
    """
    ⚠️ ISSUE 12: Logic error - potential index error
    """
    if len(items) > 0:
        # What if len is 1? items[1] will cause IndexError
        return items[1]
    return 0


# ⚠️ ISSUE 13: Global mutable state - bad practice
shared_state = {}

def update_shared_state(key: str, value):
    """⚠️ Modifying global mutable state leads to unpredictable behavior"""
    shared_state[key] = value


def divide_numbers(a: int, b: int) -> float:
    """
    ⚠️ ISSUE 14: Division by zero not handled
    """
    return a / b  # No check if b == 0


def process_data_with_none(data: Dict) -> str:
    """
    ⚠️ ISSUE 15: Potential None dereference
    """
    name = data.get("name")
    # No null check before using name.upper()
    return name.upper()
