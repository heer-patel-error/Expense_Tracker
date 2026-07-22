"""
===============================================================================
Expense Tracker - Professional Matplotlib Visualizations Module
===============================================================================
This module generates modern, publication-quality Matplotlib charts:
  - Pie / Donut Chart (Category Distribution & Share)
  - Bar Chart (Category Breakdown with Amount Labels)
  - Monthly Line / Bar Trend Chart (Spending over time)
  - Combined Interactive Multi-chart Window
===============================================================================
"""

import csv
from datetime import datetime
from collections import defaultdict
import matplotlib.pyplot as plt
from tkinter import messagebox

# Color Palette for Charts
CHART_COLORS = [
    "#3B82F6", "#10B981", "#F59E0B", "#EF4444",
    "#8B5CF6", "#EC4899", "#14B8A6", "#6B7280"
]


def load_chart_data():
    """Reads expense data from CSV file."""
    category_totals = defaultdict(float)
    monthly_totals = defaultdict(float)

    try:
        with open("expenses.csv", "r", newline="", encoding="utf-8") as file:
            reader = csv.reader(file)
            next(reader, None)  # Skip header

            for row in reader:
                if len(row) < 4:
                    continue
                date_str, category, desc, amount_str = row[0], row[1].title(), row[2], row[3]
                try:
                    amount = float(amount_str)
                except ValueError:
                    continue

                category_totals[category] += amount

                # Format month key e.g. "2026-07"
                if len(date_str) >= 7:
                    month_key = date_str[:7]
                    monthly_totals[month_key] += amount
    except FileNotFoundError:
        pass

    return category_totals, monthly_totals


def show_chart():
    """Displays Category Pie / Donut Chart in a popup window."""
    category_totals, _ = load_chart_data()

    if not category_totals:
        messagebox.showinfo("Info", "No expenses found to build chart.")
        return

    categories = list(category_totals.keys())
    amounts = list(category_totals.values())
    colors = CHART_COLORS[:len(categories)]

    plt.figure(figsize=(7, 7))
    plt.style.use('ggplot')

    wedges, texts, autotexts = plt.pie(
        amounts,
        labels=categories,
        colors=colors,
        autopct="%1.1f%%",
        startangle=140,
        pctdistance=0.75,
        wedgeprops=dict(width=0.4, edgecolor='white', linewidth=2)
    )

    plt.setp(autotexts, size=9, weight="bold", color="white")
    plt.setp(texts, size=10, weight="bold")
    plt.title("Expense Distribution by Category", fontsize=14, pad=20, fontweight="bold")
    plt.tight_layout()
    plt.show()


def category_bar_chart():
    """Displays Category Bar Chart."""
    category_totals, _ = load_chart_data()

    if not category_totals:
        messagebox.showinfo("Info", "No expenses found to build bar chart.")
        return

    categories = list(category_totals.keys())
    amounts = list(category_totals.values())
    colors = CHART_COLORS[:len(categories)]

    fig, ax = plt.subplots(figsize=(8, 5))
    bars = ax.bar(categories, amounts, color=colors, width=0.5)

    ax.set_title("Total Expense by Category", fontsize=13, fontweight="bold", pad=15)
    ax.set_xlabel("Category", fontsize=10, fontweight="bold")
    ax.set_ylabel("Total Amount (₹)", fontsize=10, fontweight="bold")

    # Display numeric amount on top of each bar
    for bar in bars:
        yval = bar.get_height()
        ax.text(
            bar.get_x() + bar.get_width() / 2.0,
            yval + (max(amounts) * 0.01),
            f"₹{yval:,.2f}",
            ha="center",
            va="bottom",
            fontsize=9,
            fontweight="bold"
        )

    plt.xticks(rotation=20)
    plt.tight_layout()
    plt.show()


def monthly_chart():
    """Displays Monthly Spending Trend Line Chart."""
    _, monthly_totals = load_chart_data()

    if not monthly_totals:
        messagebox.showinfo("Info", "No monthly expense data found.")
        return

    sorted_months = sorted(monthly_totals.keys())
    labels = []
    for m in sorted_months:
        try:
            labels.append(datetime.strptime(m, "%Y-%m").strftime("%b %Y"))
        except ValueError:
            labels.append(m)

    amounts = [monthly_totals[m] for m in sorted_months]

    fig, ax = plt.subplots(figsize=(8, 5))
    ax.plot(labels, amounts, marker='o', color='#2563EB', linewidth=2.5, markersize=8)
    ax.fill_between(labels, amounts, color='#2563EB', alpha=0.15)

    ax.set_title("Monthly Spending Trend", fontsize=13, fontweight="bold", pad=15)
    ax.set_xlabel("Month", fontsize=10, fontweight="bold")
    ax.set_ylabel("Total Amount (₹)", fontsize=10, fontweight="bold")
    ax.grid(True, linestyle="--", alpha=0.6)

    for i, amount in enumerate(amounts):
        ax.annotate(
            f"₹{amount:,.0f}",
            (labels[i], amounts[i]),
            textcoords="offset points",
            xytext=(0, 8),
            ha='center',
            fontsize=9,
            fontweight='bold'
        )

    plt.tight_layout()
    plt.show()


def show_all_charts():
    """Launches a comprehensive dashboard window with Pie, Bar, and Line charts side-by-side."""
    category_totals, monthly_totals = load_chart_data()

    if not category_totals:
        messagebox.showinfo("Info", "No expense data found for visualization.")
        return

    fig, axes = plt.subplots(1, 2, figsize=(13, 5))

    # 1. Donut / Pie Chart
    categories = list(category_totals.keys())
    amounts = list(category_totals.values())
    colors = CHART_COLORS[:len(categories)]

    wedges, texts, autotexts = axes[0].pie(
        amounts,
        labels=categories,
        colors=colors,
        autopct="%1.1f%%",
        startangle=140,
        wedgeprops=dict(width=0.4, edgecolor='white', linewidth=2)
    )
    axes[0].set_title("Category Distribution", fontsize=12, fontweight="bold")

    # 2. Bar Chart
    bars = axes[1].bar(categories, amounts, color=colors, width=0.5)
    axes[1].set_title("Total Spend per Category", fontsize=12, fontweight="bold")
    axes[1].set_ylabel("Amount (₹)", fontsize=10)
    for bar in bars:
        yval = bar.get_height()
        axes[1].text(
            bar.get_x() + bar.get_width() / 2.0,
            yval,
            f"₹{yval:,.0f}",
            ha="center",
            va="bottom",
            fontsize=8
        )

    plt.tight_layout()
    plt.show()
