"""
===============================================================================
Expense Tracker - Dashboard Module Bridge
===============================================================================
Provides the open_dashboard() function for CLI integration (main.py option 10).
Launches the full Expense Tracker Pro Login Window first.
===============================================================================
"""

import login


def open_dashboard(logged_in_user="Admin"):
    """Launches the Expense Tracker Login window, leading to Dashboard."""
    login.open_login_window()


if __name__ == "__main__":
    open_dashboard()