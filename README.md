# BreakBite-Campus-Food-PreOrder
Campus Food Pre-Order and Pickup Scheduling System in Python
# BreakBite — Campus Food Pre-Order & Pickup Scheduling System

**Course:** Computational Thinking and Programming (2026CSAE100)  
**Batch:** 108 | **Section:** 54  
**Team:** Tanmay Dhummy (S26CSEU3103), Vidit Chaudhary (S26CSEU3052), Adarsh Gupta (S26CSEU3132), Deep Singh Parihar (S26CSEU3105)

## About the Project
BreakBite is a Python-based pre-ordering and pickup scheduling system built for our 5 campus food spots (**Quench**, **Hotspot**, **Southern stories**, **Snapeats**, and **Infinity kitchen**). Students pre-order from class, get assigned a capacity-controlled 10-minute pickup slot, verify UPI payments via OCR screenshot scanning, and generate an Excel-ready `orders.csv` queue for canteen staff.

## Key Features
- **Student Login & Validation:** Regex-validated university Roll Number login using OOP (`User`, `Student`, `Order`).
- **Capacity-Based Slot Scheduler:** Caps each food spot at 10 items per 10-minute slot, auto-shifts overflowing orders, and computes exact kitchen `cook_start` times.
- **UPI Payment & OCR Verifier:** Displays the canteen's UPI ID and uses Tesseract OCR + regex + Python `set` duplicate checking (with manual 12-digit UTR fallback).
- **Break & Budget Recommender:** Nested decision tree suggesting feasible campus items based on break time and budget.
- **Sales Summary & Visualization:** Aggregates revenue, busiest pickup slot, and top items into a summary table and Matplotlib bar chart (`revenue_chart.png`).

## Project Files
- `breakbite.py` — Complete Python source code
- `menu.csv` — 150 real campus food items, prices, and prep times
- `spots.csv` — 5 campus food spots with UPI IDs and merchant names
- `orders.csv` — Confirmed orders exported in Excel-compatible format

## How to Run
1. Install required libraries:
   
```bash
  Install Tesseract OCR on Windows:

PowerShell
   winget install UB-Mannheim.TesseractOCR pip 
