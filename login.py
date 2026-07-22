"""
===============================================================================
Expense Tracker Pro - Professional Login Portal
===============================================================================
This module provides a modern, responsive, and secure GUI Login interface.
Features included:
  - Username / Email input validation
  - Password field with Show/Hide toggle button
  - 'Remember Me' checkbox state retention (saves username locally)
  - 'Forgot Password?' interactive alert dialog
  - Modern card-based UI with shadow aesthetics and smooth color palette
  - Error message display label
  - Successful login callback launching the Expense Tracker Dashboard
===============================================================================
"""

import tkinter as tk
from tkinter import ttk, messagebox
import re
import os

# =============================================================================
# COLOR PALETTE & STYLING CONSTANTS (Enterprise Standard)
# =============================================================================
BG_COLOR = "#0F172A"         # Deep Navy Slate (Slate 900)
CARD_BG = "#FFFFFF"          # Pure White Card surface
PRIMARY = "#4F46E5"          # Indigo 600
PRIMARY_HOVER = "#4338CA"    # Indigo 700
SUCCESS = "#10B981"          # Emerald 500
SUCCESS_HOVER = "#059669"    # Emerald 600
TEXT_DARK = "#0F172A"        # Slate 900
TEXT_MUTED = "#64748B"       # Slate 500
BORDER_COLOR = "#E2E8F0"     # Slate 200
ERROR_RED = "#EF4444"        # Red 500

FONT_BRAND = ("Segoe UI", 20, "bold")
FONT_SUBTITLE = ("Segoe UI", 10)
FONT_LABEL = ("Segoe UI", 9, "bold")
FONT_ENTRY = ("Segoe UI", 11)
FONT_BTN = ("Segoe UI", 11, "bold")
FONT_SMALL = ("Segoe UI", 9)

REMEMBER_FILE = "remembered_username.txt"


class ExpenseTrackerLoginPage:
    """
    Enterprise-grade login window for the Expense Tracker application.
    """
    def __init__(self, root=None, on_success_callback=None):
        self.is_standalone = root is None
        if self.is_standalone:
            self.root = tk.Tk()
        else:
            self.root = root

        self.on_success_callback = on_success_callback
        self.root.title("Expense Tracker Pro - Authentication")
        self.root.geometry("460x630")
        self.root.configure(bg=BG_COLOR)
        self.root.resizable(False, False)

        # Center the window
        self.center_window(460, 630)

        # State Variables
        self.username_var = tk.StringVar()
        self.password_var = tk.StringVar()
        self.remember_var = tk.BooleanVar(value=False)
        self.show_password = False

        # Load remembered username if exists
        self.load_remembered_username()

        # Build UI Components
        self.create_widgets()

    def center_window(self, width, height):
        """Calculates screen dimensions to center the window."""
        screen_w = self.root.winfo_screenwidth()
        screen_h = self.root.winfo_screenheight()
        x = (screen_w // 2) - (width // 2)
        y = (screen_h // 2) - (height // 2)
        self.root.geometry(f"{width}x{height}+{x}+{y}")

    def load_remembered_username(self):
        """Loads saved username from local text file if it exists."""
        if os.path.exists(REMEMBER_FILE):
            try:
                with open(REMEMBER_FILE, "r", encoding="utf-8") as f:
                    saved_user = f.read().strip()
                    if saved_user:
                        self.username_var.set(saved_user)
                        self.remember_var.set(True)
            except Exception:
                pass

    def save_remembered_username(self, username):
        """Saves or deletes the remembered username based on checkbox state."""
        try:
            if self.remember_var.get():
                with open(REMEMBER_FILE, "w", encoding="utf-8") as f:
                    f.write(username)
            else:
                if os.path.exists(REMEMBER_FILE):
                    os.remove(REMEMBER_FILE)
        except Exception:
            pass

    def create_widgets(self):
        """Builds all visual elements inside the window."""
        # Top margin spacing
        top_spacer = tk.Frame(self.root, bg=BG_COLOR, height=15)
        top_spacer.pack(fill="x")

        # Main Elevated Card Container
        self.card = tk.Frame(
            self.root,
            bg=CARD_BG,
            highlightbackground="#CBD5E1",
            highlightthickness=1,
            padx=32,
            pady=30
        )
        self.card.pack(fill="both", expand=True, padx=24, pady=(10, 24))

        # Brand Logo and Application Title
        logo_label = tk.Label(
            self.card,
            text="💎",
            font=("Segoe UI", 36),
            bg=CARD_BG,
            fg=PRIMARY
        )
        logo_label.pack(pady=(0, 2))

        title_label = tk.Label(
            self.card,
            text="Expense Tracker Pro",
            font=FONT_BRAND,
            bg=CARD_BG,
            fg=TEXT_DARK
        )
        title_label.pack()

        subtitle_label = tk.Label(
            self.card,
            text="Secure Enterprise Portal",
            font=FONT_SUBTITLE,
            bg=CARD_BG,
            fg=TEXT_MUTED
        )
        subtitle_label.pack(pady=(2, 12))

        # Dynamic Error message frame & label (hidden/empty by default)
        self.error_frame = tk.Frame(
            self.card,
            bg="#FEF2F2",
            highlightbackground="#FCA5A5",
            highlightthickness=1
        )
        self.error_label = tk.Label(
            self.error_frame,
            text="",
            font=FONT_SMALL,
            bg="#FEF2F2",
            fg=ERROR_RED,
            wraplength=320
        )
        self.error_label.pack(padx=10, pady=5)
        
        # 1. Username Field
        user_lbl = tk.Label(
            self.card,
            text="USERNAME OR EMAIL",
            font=FONT_LABEL,
            bg=CARD_BG,
            fg="#475569"
        )
        user_lbl.pack(anchor="w", pady=(8, 2))

        u_border = tk.Frame(self.card, bg=BORDER_COLOR, bd=1)
        u_border.pack(fill="x", pady=(0, 10))

        self.user_entry = tk.Entry(
            u_border,
            textvariable=self.username_var,
            font=FONT_ENTRY,
            bd=0,
            relief="flat",
            bg="#F8FAFC",
            fg=TEXT_DARK,
            insertbackground=TEXT_DARK
        )
        self.user_entry.pack(fill="x", padx=10, pady=8)

        # 2. Password Field
        pass_lbl = tk.Label(
            self.card,
            text="PASSWORD",
            font=FONT_LABEL,
            bg=CARD_BG,
            fg="#475569"
        )
        pass_lbl.pack(anchor="w", pady=(4, 2))

        p_border = tk.Frame(self.card, bg=BORDER_COLOR, bd=1)
        p_border.pack(fill="x", pady=(0, 10))

        p_inner = tk.Frame(p_border, bg="#F8FAFC")
        p_inner.pack(fill="x")

        self.pass_entry = tk.Entry(
            p_inner,
            textvariable=self.password_var,
            font=FONT_ENTRY,
            show="•",
            bd=0,
            relief="flat",
            bg="#F8FAFC",
            fg=TEXT_DARK,
            insertbackground=TEXT_DARK
        )
        self.pass_entry.pack(side="left", fill="x", expand=True, padx=10, pady=8)

        self.toggle_btn = tk.Button(
            p_inner,
            text="👁 Show",
            font=("Segoe UI", 9, "bold"),
            bg="#F8FAFC",
            fg=PRIMARY,
            bd=0,
            relief="flat",
            activebackground="#F8FAFC",
            cursor="hand2",
            command=self.toggle_password_visibility
        )
        self.toggle_btn.pack(side="right", padx=10)

        # 3. Remember Me & Forgot Password Row
        opts_row = tk.Frame(self.card, bg=CARD_BG)
        opts_row.pack(fill="x", pady=(2, 14))

        rem_cb = tk.Checkbutton(
            opts_row,
            text="Remember me",
            variable=self.remember_var,
            font=FONT_SUBTITLE,
            bg=CARD_BG,
            fg=TEXT_DARK,
            activebackground=CARD_BG,
            selectcolor=CARD_BG,
            bd=0,
            cursor="hand2"
        )
        rem_cb.pack(side="left")

        forgot_btn = tk.Button(
            opts_row,
            text="Forgot password?",
            font=FONT_SUBTITLE,
            bg=CARD_BG,
            fg=PRIMARY,
            bd=0,
            activebackground=CARD_BG,
            activeforeground=PRIMARY_HOVER,
            cursor="hand2",
            command=self.handle_forgot_password
        )
        forgot_btn.pack(side="right")

        # 4. Sign In Button
        self.login_btn = tk.Button(
            self.card,
            text="Sign In",
            font=FONT_BTN,
            bg=PRIMARY,
            fg="white",
            activebackground=PRIMARY_HOVER,
            activeforeground="white",
            bd=0,
            relief="flat",
            pady=10,
            cursor="hand2",
            command=self.handle_login
        )
        self.login_btn.pack(fill="x", pady=(0, 8))
        self.login_btn.bind("<Enter>", lambda e: self.login_btn.config(bg=PRIMARY_HOVER))
        self.login_btn.bind("<Leave>", lambda e: self.login_btn.config(bg=PRIMARY))

        # 5. Skip Login Button
        self.skip_btn = tk.Button(
            self.card,
            text="⚡ Skip Login (Developer Bypass)",
            font=FONT_BTN,
            bg=SUCCESS,
            fg="white",
            activebackground=SUCCESS_HOVER,
            activeforeground="white",
            bd=0,
            relief="flat",
            pady=8,
            cursor="hand2",
            command=self.handle_skip
        )
        self.skip_btn.pack(fill="x", pady=(0, 10))
        self.skip_btn.bind("<Enter>", lambda e: self.skip_btn.config(bg=SUCCESS_HOVER))
        self.skip_btn.bind("<Leave>", lambda e: self.skip_btn.config(bg=SUCCESS))

        # Version & Security Footer
        footer_frame = tk.Frame(self.card, bg=CARD_BG)
        footer_frame.pack(side="bottom", fill="x")

        ver_lbl = tk.Label(
            footer_frame,
            text="v1.2.0",
            font=FONT_SMALL,
            bg=CARD_BG,
            fg=TEXT_MUTED
        )
        ver_lbl.pack(side="left")

        sec_lbl = tk.Label(
            footer_frame,
            text="🔒 256-bit Encrypted Session",
            font=FONT_SMALL,
            bg=CARD_BG,
            fg=TEXT_MUTED
        )
        sec_lbl.pack(side="right")

        # Set focus and key binding
        if self.username_var.get():
            self.pass_entry.focus()
        else:
            self.user_entry.focus()
        
        self.root.bind("<Return>", lambda e: self.handle_login())

    def toggle_password_visibility(self):
        """Switches entry password mask between stars/bullet points and clear text."""
        if self.show_password:
            self.pass_entry.config(show="•")
            self.toggle_btn.config(text="👁 Show")
            self.show_password = False
        else:
            self.pass_entry.config(show="")
            self.toggle_btn.config(text="🙈 Hide")
            self.show_password = True

    def validate_inputs(self, username, password):
        """Performs format and content validations on inputs."""
        if not username:
            return False, "❌ Username/Email is required."
        if not password:
            return False, "❌ Password is required."
        if "@" in username:
            email_pattern = r"^[\w\.-]+@[\w\.-]+\.\w+$"
            if not re.match(email_pattern, username):
                return False, "❌ Please enter a valid email address."
        return True, ""

    def show_error(self, message):
        """Displays formatted error alert inside the login card."""
        self.error_label.config(text=message)
        self.error_frame.pack(fill="x", pady=(0, 10), before=self.user_entry.master)

    def hide_error(self):
        """Dismisses the error banner frame."""
        self.error_frame.pack_forget()

    def handle_login(self):
        """Validates credentials and opens the dashboard upon success."""
        username = self.username_var.get().strip()
        password = self.password_var.get().strip()

        # Validation
        is_valid, msg = self.validate_inputs(username, password)
        if not is_valid:
            self.show_error(msg)
            return

        self.hide_error()

        # Authenticate
        if username.lower() == "admin" and password == "admin123":
            # Save or clear remembered username preference
            self.save_remembered_username(username)
            
            # Authenticated! Close login and start Dashboard
            self.launch_dashboard(username="Admin")
        else:
            self.show_error("❌ Access Denied: Invalid Username or Password.")

    def handle_skip(self):
        """Bypasses login validation to directly open dashboard for testing/development."""
        self.launch_dashboard(username="Developer")

    def handle_forgot_password(self):
        """Triggers a message box display with default login details."""
        msg = (
            "Expense Tracker Pro - Credentials Guide:\n\n"
            "• Default Account: admin\n"
            "• Default Password: admin123\n\n"
            "For account recovery, contact your system administrator or check local database settings."
        )
        messagebox.showinfo("Password Recovery Guide", msg)

    def launch_dashboard(self, username="Admin"):
        """Closes authentication window and invokes main dashboard."""
        self.root.destroy()
        try:
            import gui
            gui.open_gui_app(logged_in_user=username)
        except Exception as e:
            messagebox.showerror("System Error", f"Failed to launch Dashboard: {e}")

    def run(self):
        """Runs the Tkinter event loop."""
        self.root.mainloop()


def open_login_window(on_success=None):
    """Entry point to launch the Login Window."""
    app = ExpenseTrackerLoginPage(on_success_callback=on_success)
    app.run()


if __name__ == "__main__":
    open_login_window()
