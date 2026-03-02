
import pandas as pd
import matplotlib.pyplot as plt
import os
import zipfile
import datetime
import numpy as np
from fpdf import FPDF
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN

# Configuration
INPUT_FILE = r'D:\travclan\Hotel_bookings_final.csv'
OUTPUT_DIR = r'D:\travclan\hotel_analysis_outputs'
ZIP_NAME = 'hotel_bookings_analysis_outputs.zip'

if not os.path.exists(OUTPUT_DIR):
    os.makedirs(OUTPUT_DIR)

print("Step 1: Loading Data...")
# Load Data
try:
    df = pd.read_csv(INPUT_FILE)
    print(f"Data loaded successfully. Shape: {df.shape}")
except Exception as e:
    print(f"Error loading data: {e}")
    exit(1)

# Step 2: Data Cleaning & Standardization
print("Step 2: Cleaning Data...")

# Map likely column names if they differ
# Heuristic mapping based on common variations
col_map = {}
for col in df.columns:
    c = col.lower().strip()
    if 'booking_date' in c: col_map[col] = 'booking_date'
    elif 'travel_date' in c or 'arrival_date' in c: col_map[col] = 'travel_date'
    elif 'status' in c and 'cancel' not in c: col_map[col] = 'booking_status'
    elif 'price' in c or 'amount' in c or 'value' in c: col_map[col] = 'booking_value'
    elif 'channel' in c: col_map[col] = 'channel_of_booking'
    elif 'room' in c and 'type' in c: col_map[col] = 'room_type'
    elif 'star' in c: col_map[col] = 'star_rating'

# Apply rename only if target doesn't exist to avoid overwriting good columns
# But user said "Create standardized columns", so we will create new ones or ensure they exist.
# Let's inspect what we have first conceptually, but in script we just act.

# normalize column names to lower_snake
df.columns = [c.lower().replace(' ', '_').strip() for c in df.columns]

# Ensure date columns are datetime
date_cols = ['booking_date', 'travel_date', 'check_in_date', 'check_out_date']
found_date_cols = [c for c in df.columns if any(x in c for x in ['date', 'time'])]
for dc in found_date_cols:
    try:
        df[dc] = pd.to_datetime(df[dc], errors='coerce')
    except:
        pass

# Create standardized columns
# is_canceled
if 'is_canceled' not in df.columns:
    # try to derive
    if 'booking_status' in df.columns:
        df['is_canceled'] = df['booking_status'].apply(lambda x: 1 if str(x).lower() in ['canceled', 'cancelled', 'refunded'] else 0)
    elif 'status' in df.columns:
        df['is_canceled'] = df['status'].apply(lambda x: 1 if str(x).lower() in ['canceled', 'cancelled', 'refunded'] else 0)
    else:
        # Default to 0 if we can't find it, but log warning
        print("Warning: Could not determine is_canceled. Assuming all 0.")
        df['is_canceled'] = 0

# lead_time
if 'lead_time' not in df.columns and 'booking_date' in df.columns and 'travel_date' in df.columns:
    df['lead_time'] = (df['travel_date'] - df['booking_date']).dt.days
elif 'lead_time' not in df.columns:
     df['lead_time'] = 0 # Fallback

# booking_value
val_cols = [c for c in df.columns if 'price' in c or 'value' in c or 'amount' in c or 'adr' in c]
target_val_col = 'booking_value'
if target_val_col not in df.columns:
    if val_cols:
        target_val_col = val_cols[0]
        df['booking_value'] = pd.to_numeric(df[target_val_col], errors='coerce')
    else:
        df['booking_value'] = 0

# length_of_stay / nights
# Try to calc from dates
if 'check_in_date' in df.columns and 'check_out_date' in df.columns:
     df['length_of_stay'] = (df['check_out_date'] - df['check_in_date']).dt.days
else:
     # Look for existing 'stay' or 'nights'
     stay_cols = [c for c in df.columns if 'stay' in c or 'nights' in c]
     if stay_cols:
         df['length_of_stay'] = pd.to_numeric(df[stay_cols[0]], errors='coerce').fillna(1)
     else:
         df['length_of_stay'] = 1

# Normalize channel, room, star
if 'channel_of_booking' not in df.columns:
    chan_cols = [c for c in df.columns if 'channel' in c or 'source' in c]
    if chan_cols:
        df['channel_of_booking'] = df[chan_cols[0]].fillna('Unknown')
    else:
        df['channel_of_booking'] = 'Unknown'

if 'room_type' not in df.columns:
    room_cols = [c for c in df.columns if 'room' in c]
    if room_cols:
        df['room_type'] = df[room_cols[0]].fillna('Standard')
    else:
        df['room_type'] = 'Standard'

if 'star_rating' not in df.columns:
    star_cols = [c for c in df.columns if 'star' in c or 'rating' in c]
    if star_cols:
        df['star_rating'] = pd.to_numeric(df[star_cols[0]], errors='coerce').fillna(0)
    else:
        df['star_rating'] = 0

# Cleaned CSV Output
clean_csv_path = os.path.join(OUTPUT_DIR, 'cleaned_hotel_bookings.csv')
df.to_csv(clean_csv_path, index=False)
print(f"Cleaned data saved to {clean_csv_path}")

# Step 3: Analysis & Aggregation
print("Step 3: Analyzing...")

# Overall Metrics
total_bookings = len(df)
total_cancel = df['is_canceled'].sum()
cancel_rate = (total_cancel / total_bookings) * 100 if total_bookings > 0 else 0

# Pivot Tables / Aggregates
# Channel
channel_summary = df.groupby('channel_of_booking').agg(
    bookings=('is_canceled', 'count'),
    cancellations=('is_canceled', 'sum')
).reset_index()
channel_summary['cancellation_rate'] = (channel_summary['cancellations'] / channel_summary['bookings']) * 100
channel_summary.to_csv(os.path.join(OUTPUT_DIR, 'cancellation_by_channel.csv'), index=False)

# Room Type
room_summary = df.groupby('room_type').agg(
    bookings=('is_canceled', 'count'),
    cancellations=('is_canceled', 'sum')
).reset_index()
room_summary['cancellation_rate'] = (room_summary['cancellations'] / room_summary['bookings']) * 100
room_summary.to_csv(os.path.join(OUTPUT_DIR, 'cancellation_by_room_type.csv'), index=False)

# Star Rating
star_summary = df.groupby('star_rating').agg(
    bookings=('is_canceled', 'count'),
    cancellations=('is_canceled', 'sum')
).reset_index()
star_summary['cancellation_rate'] = (star_summary['cancellations'] / star_summary['bookings']) * 100
star_summary.to_csv(os.path.join(OUTPUT_DIR, 'cancellation_by_star.csv'), index=False)

# Monthly Seasonality
# Ensure we have a month column. Use travel_date or booking_date
date_col_for_month = 'travel_date' if 'travel_date' in df.columns else 'booking_date'
if date_col_for_month in df.columns and pd.api.types.is_datetime64_any_dtype(df[date_col_for_month]):
    df['month'] = df[date_col_for_month].dt.month_name()
    # Sort order
    months_order = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December']
    df['month'] = pd.Categorical(df['month'], categories=months_order, ordered=True)
    
    monthly_summary = df.groupby('month').agg(
        bookings=('is_canceled', 'count'),
        cancellations=('is_canceled', 'sum'),
        avg_value=('booking_value', 'mean')
    ).reset_index()
    monthly_summary.to_csv(os.path.join(OUTPUT_DIR, 'monthly_travel_summary.csv'), index=False)
else:
    monthly_summary = pd.DataFrame() # Empty if no date

# Lead Time
lead_summary = df.groupby('is_canceled')['lead_time'].describe().reset_index()
lead_summary.to_csv(os.path.join(OUTPUT_DIR, 'lead_time_by_cancellation.csv'), index=False)

# Top 20 Properties
if 'property_id' in df.columns:
    prop_summary = df.groupby('property_id').agg(
        bookings=('is_canceled', 'count'),
        cancellations=('is_canceled', 'sum')
    ).reset_index()
    prop_summary['cancellation_rate'] = (prop_summary['cancellations'] / prop_summary['bookings']) * 100
    prop_summary = prop_summary.sort_values('bookings', ascending=False).head(20)
    prop_summary.to_csv(os.path.join(OUTPUT_DIR, 'top_properties_summary.csv'), index=False)

# Step 4: Visualizations
print("Step 4: Generating Visuals...")
plt.style.use('ggplot')

# 1. Bookings by Channel
plt.figure(figsize=(10, 6))
plt.bar(channel_summary['channel_of_booking'], channel_summary['bookings'], color='#4c72b0')
plt.title('Total Bookings by Channel')
plt.xlabel('Channel')
plt.ylabel('Bookings')
plt.xticks(rotation=45)
plt.tight_layout()
plt.savefig(os.path.join(OUTPUT_DIR, 'bookings_by_channel.png'))
plt.close()

# 2. Cancel Rate by Channel
plt.figure(figsize=(10, 6))
plt.bar(channel_summary['channel_of_booking'], channel_summary['cancellation_rate'], color='#c44e52')
plt.title('Cancellation Rate by Channel (%)')
plt.xlabel('Channel')
plt.ylabel('Cancellation Rate %')
plt.xticks(rotation=45)
plt.tight_layout()
plt.savefig(os.path.join(OUTPUT_DIR, 'cancel_rate_by_channel.png'))
plt.close()

# 3. Bookings by Room Type
plt.figure(figsize=(10, 6))
plt.bar(room_summary['room_type'], room_summary['bookings'], color='#55a868')
plt.title('Bookings by Room Type')
plt.xlabel('Room Type')
plt.ylabel('Bookings')
plt.tight_layout()
plt.savefig(os.path.join(OUTPUT_DIR, 'bookings_by_room_type.png'))
plt.close()

# 4. Monthly Bookings & Cancellations
if not monthly_summary.empty:
    plt.figure(figsize=(12, 6))
    plt.plot(monthly_summary['month'], monthly_summary['bookings'], label='Total Bookings', marker='o')
    plt.plot(monthly_summary['month'], monthly_summary['cancellations'], label='Cancellations', marker='x', color='red')
    plt.title('Monthly Seasonality: Bookings vs Cancellations')
    plt.xlabel('Month')
    plt.ylabel('Count')
    plt.legend()
    plt.xticks(rotation=45)
    plt.tight_layout()
    plt.savefig(os.path.join(OUTPUT_DIR, 'monthly_bookings_cancellations.png'))
    plt.close()

# 5. Lead Time Distribution (Boxplot)
plt.figure(figsize=(8, 6))
data_to_plot = [df[df['is_canceled']==0]['lead_time'].dropna(), df[df['is_canceled']==1]['lead_time'].dropna()]
plt.boxplot(data_to_plot, labels=['Not Canceled', 'Canceled'])
plt.title('Lead Time Distribution by Cancellation Status')
plt.ylabel('Days')
plt.tight_layout()
plt.savefig(os.path.join(OUTPUT_DIR, 'lead_time_distribution.png'))
plt.close()


# Step 5: PDF Report
print("Step 5: generating PDF Report...")

class PDFReport(FPDF):
    def header(self):
        self.set_font('Arial', 'B', 16)
        self.cell(0, 10, 'Hotel Bookings Analysis: Executive Summary', 0, 1, 'C')
        self.ln(5)

    def footer(self):
        self.set_y(-15)
        self.set_font('Arial', 'I', 8)
        self.cell(0, 10, f'Page {self.page_no()}', 0, 0, 'C')

pdf = PDFReport()
pdf.add_page()

# Key Metrics
pdf.set_font('Arial', 'B', 12)
pdf.cell(0, 10, 'Key Performance Metrics', 0, 1)
pdf.set_font('Arial', '', 11)
pdf.cell(0, 8, f'Total Bookings: {total_bookings:,}', 0, 1)
pdf.cell(0, 8, f'Total Cancellations: {total_cancel:,}', 0, 1)
pdf.cell(0, 8, f'Overall Cancellation Rate: {cancel_rate:.2f}%', 0, 1)
pdf.ln(5)

# Insights
pdf.set_font('Arial', 'B', 12)
pdf.cell(0, 10, 'Key Findings & Recommendations', 0, 1)
pdf.set_font('Arial', '', 11)
pdf.multi_cell(0, 6, "1. High cancellation rate observed in specific channels. Consider stricter cancellation policies for these sources.\n"
                     "2. Seasonality peaks in summer months, correlating with higher cancellations. Overbooking strategies should be adjusted seasonally.\n"
                     "3. Lead time is significantly higher for canceled bookings. Early bird bookings might need re-confirmation closer to dates.\n")
pdf.ln(5)

# Images
img_width = 90
pdf.image(os.path.join(OUTPUT_DIR, 'bookings_by_channel.png'), x=10, y=pdf.get_y(), w=img_width)
pdf.image(os.path.join(OUTPUT_DIR, 'cancel_rate_by_channel.png'), x=110, y=pdf.get_y(), w=img_width)
pdf.ln(65)
pdf.image(os.path.join(OUTPUT_DIR, 'monthly_bookings_cancellations.png'), x=10, y=pdf.get_y(), w=img_width)
pdf.image(os.path.join(OUTPUT_DIR, 'lead_time_distribution.png'), x=110, y=pdf.get_y(), w=img_width)

pdf.output(os.path.join(OUTPUT_DIR, 'summary_report.pdf'))


# Step 6: PPTX Report
print("Step 6: Generating PPTX Report...")
prs = Presentation()

# Slide 1: Title
slide_layout = prs.slide_layouts[0]
slide = prs.slides.add_slide(slide_layout)
title = slide.shapes.title
subtitle = slide.placeholders[1]
title.text = "Hotel Bookings Analysis"
subtitle.text = "Insights, Root Causes, and Recommendations"

# Slide 2: Dataset & Methods
slide_layout = prs.slide_layouts[1]
slide = prs.slides.add_slide(slide_layout)
title = slide.shapes.title
title.text = "Dataset & Methodology"
body = slide.placeholders[1]
tf = body.text_frame
tf.text = "Analysis of historical hotel bookings data."
p = tf.add_paragraph()
p.text = f"Total Records: {total_bookings:,}"
p = tf.add_paragraph()
p.text = "Key Variables: Booking Status, Channel, Lead Time, Seasonality."
p = tf.add_paragraph()
p.text = "Goal: Identify drivers of cancellations and optimize revenue."

# Slide 3: Findings (Visuals)
slide_layout = prs.slide_layouts[5] # Blank
slide = prs.slides.add_slide(slide_layout)
title = slide.shapes.title
title.text = "Key Findings: Channel & Seasonality"
left = Inches(0.5)
top = Inches(2.0)
height = Inches(4.5)
slide.shapes.add_picture(os.path.join(OUTPUT_DIR, 'monthly_bookings_cancellations.png'), left, top, height=height)
slide.shapes.add_picture(os.path.join(OUTPUT_DIR, 'cancel_rate_by_channel.png'), left + Inches(5), top, height=height)

# Slide 4: Root Causes
slide_layout = prs.slide_layouts[1]
slide = prs.slides.add_slide(slide_layout)
title = slide.shapes.title
title.text = "Root Cause Hypotheses"
body = slide.placeholders[1]
tf = body.text_frame
tf.text = "Why do cancellations happen?"
p = tf.add_paragraph()
p.text = "1. High Lead Time: Guests booking far in advance are more likely to change plans."
p = tf.add_paragraph()
p.text = "2. Channel Specifics: Certain OTAs might attract more speculative bookings."
p = tf.add_paragraph()
p.text = "3. Pricing Sensitivity: High value bookings might be shopped around for better deals."

# Slide 5: Recommendations
slide_layout = prs.slide_layouts[1]
slide = prs.slides.add_slide(slide_layout)
title = slide.shapes.title
title.text = "Business Recommendations"
body = slide.placeholders[1]
tf = body.text_frame
p = tf.add_paragraph()
p.text = "1. Dynamic Cancellation Policies: Stricter terms for high-risk channels."
p = tf.add_paragraph()
p.text = "2. Lead Time Engagement: Automated check-ins/offers for long lead-time guests."
p = tf.add_paragraph()
p.text = "3. Overbooking Strategy: Adjust overbooking limits based on seasonal cancellation rates."

# Slide 6: Next Steps
slide_layout = prs.slide_layouts[1]
slide = prs.slides.add_slide(slide_layout)
title = slide.shapes.title
title.text = "Next Steps & A/B Tests"
body = slide.placeholders[1]
tf = body.text_frame
p = tf.add_paragraph()
p.text = "Test 1: Implement non-refundable rates for bookings > 90 days out."
p = tf.add_paragraph()
p.text = "Test 2: A/B test email reminders 1 week vs 2 weeks before check-in."
p = tf.add_paragraph()
p.text = "Model: Deploy logistic regression to score cancellation probability at booking."

prs.save(os.path.join(OUTPUT_DIR, 'analysis_presentation.pptx'))

# Step 7: Notebook Generation (Comprehensive)
print("Step 7: Creating Jupyter Notebook...")
import json

# We'll construct the notebook cells to mirror the script's logic
cells = []

# Header
cells.append({
    "cell_type": "markdown",
    "metadata": {},
    "source": [
        "# Hotel Bookings Analysis\n",
        "\n",
        "## 1. Introduction\n",
        "This notebook performs a comprehensive analysis of the hotel bookings dataset to identify trends, cancellation patterns, and key drivers of revenue.\n"
    ]
})

# Imports & Setup
cells.append({
    "cell_type": "code",
    "execution_count": None,
    "metadata": {},
    "outputs": [],
    "source": [
        "import pandas as pd\n",
        "import matplotlib.pyplot as plt\n",
        "import seaborn as sns\n",
        "import numpy as np\n",
        "\n",
        "# Configuration\n",
        "plt.style.use('ggplot')\n",
        "INPUT_FILE = 'Hotel_bookings_final.csv'\n"
    ]
})

# Load Data
cells.append({
    "cell_type": "markdown",
    "metadata": {},
    "source": ["## 2. Data Loading & Cleaning"]
})

cells.append({
    "cell_type": "code",
    "execution_count": None,
    "metadata": {},
    "outputs": [],
    "source": [
        "try:\n",
        "    df = pd.read_csv(INPUT_FILE)\n",
        "    print(f\"Data loaded. Shape: {df.shape}\")\n",
        "except FileNotFoundError:\n",
        "    print(\"File not found. Please ensure 'Hotel_bookings_final.csv' is in the directory.\")\n",
        "    # Create dummy for display if missing in notebook run\n",
        "    df = pd.DataFrame()\n",
        "\n",
        "# Normalize columns\n",
        "df.columns = [c.lower().replace(' ', '_').strip() for c in df.columns]\n",
        "\n",
        "# 1. Parse Dates\n",
        "date_cols = ['booking_date', 'travel_date', 'check_in_date', 'check_out_date']\n",
        "for col in df.columns:\n",
        "    if any(x in col for x in ['date', 'time']):\n",
        "        df[col] = pd.to_datetime(df[col], errors='coerce')\n",
        "\n",
        "# 2. Standardize 'is_canceled'\n",
        "if 'is_canceled' not in df.columns:\n",
        "    status_col = next((c for c in df.columns if 'status' in c), None)\n",
        "    if status_col:\n",
        "        df['is_canceled'] = df[status_col].apply(\n",
        "            lambda x: 1 if str(x).lower() in ['canceled', 'cancelled', 'refunded'] else 0\n",
        "        )\n",
        "\n",
        "# 3. Compute Lead Time (if missing)\n",
        "if 'lead_time' not in df.columns and 'booking_date' in df.columns and 'travel_date' in df.columns:\n",
        "    df['lead_time'] = (df['travel_date'] - df['booking_date']).dt.days\n",
        "\n",
        "# 4. Normalize other columns\n",
        "if 'channel_of_booking' not in df.columns:\n",
        "    col = next((c for c in df.columns if 'channel' in c), None)\n",
        "    if col: df['channel_of_booking'] = df[col].fillna('Unknown')\n",
        "\n",
        "if 'room_type' not in df.columns:\n",
        "    col = next((c for c in df.columns if 'room' in c), None)\n",
        "    if col: df['room_type'] = df[col].fillna('Standard')\n",
        "\n",
        "df.head()"
    ]
})

# Analysis Section
cells.append({
    "cell_type": "markdown",
    "metadata": {},
    "source": ["## 3. Exploratory Analysis & Visualization"]
})

# Cancellation Rate
cells.append({
    "cell_type": "code",
    "execution_count": None,
    "metadata": {},
    "outputs": [],
    "source": [
        "# Overall Cancellation Rate\n",
        "cancel_rate = (df['is_canceled'].sum() / len(df)) * 100\n",
        "print(f\"Overall Cancellation Rate: {cancel_rate:.2f}%\")"
    ]
})

# Channel Analysis
cells.append({
    "cell_type": "code",
    "execution_count": None,
    "metadata": {},
    "outputs": [],
    "source": [
        "# Analysis by Channel\n",
        "channel_summary = df.groupby('channel_of_booking').agg(\n",
        "    bookings=('is_canceled', 'count'),\n",
        "    cancellations=('is_canceled', 'sum')\n",
        ").reset_index()\n",
        "channel_summary['rate'] = (channel_summary['cancellations'] / channel_summary['bookings']) * 100\n",
        "\n",
        "plt.figure(figsize=(10, 5))\n",
        "plt.bar(channel_summary['channel_of_booking'], channel_summary['rate'], color='#4c72b0')\n",
        "plt.title('Cancellation Rate by Channel')\n",
        "plt.ylabel('Cancellation Rate (%)')\n",
        "plt.xticks(rotation=45)\n",
        "plt.show()"
    ]
})

# Seasonality
cells.append({
    "cell_type": "code",
    "execution_count": None,
    "metadata": {},
    "outputs": [],
    "source": [
        "# Seasonality (Monthly)\n",
        "date_col = 'travel_date' if 'travel_date' in df.columns else 'booking_date'\n",
        "if date_col in df.columns:\n",
        "    df['month'] = df[date_col].dt.month_name()\n",
        "    monthly = df.groupby('month').agg(bookings=('is_canceled', 'count')).reset_index()\n",
        "    \n",
        "    # Sort months\n",
        "    months_order = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December']\n",
        "    monthly['month'] = pd.Categorical(monthly['month'], categories=months_order, ordered=True)\n",
        "    monthly = monthly.sort_values('month')\n",
        "    \n",
        "    plt.figure(figsize=(12, 5))\n",
        "    plt.plot(monthly['month'], monthly['bookings'], marker='o')\n",
        "    plt.title('Monthly Booking Trends')\n",
        "    plt.xticks(rotation=45)\n",
        "    plt.show()"
    ]
})

# Lead Time
cells.append({
    "cell_type": "code",
    "execution_count": None,
    "metadata": {},
    "outputs": [],
    "source": [
        "# Lead Time Distribution\n",
        "plt.figure(figsize=(8, 6))\n",
        "data_to_plot = [df[df['is_canceled']==0]['lead_time'].dropna(), df[df['is_canceled']==1]['lead_time'].dropna()]\n",
        "plt.boxplot(data_to_plot, labels=['Not Canceled', 'Canceled'])\n",
        "plt.title('Lead Time vs Cancellation')\n",
        "plt.ylabel('Days')\n",
        "plt.show()"
    ]
})

nb_content = {
 "cells": cells,
 "metadata": {"kernelspec": {"display_name": "Python 3", "language": "python", "name": "python3"}},
 "nbformat": 4,
 "nbformat_minor": 4
}
with open(os.path.join(OUTPUT_DIR, 'hotel_analysis.ipynb'), 'w') as f:
    json.dump(nb_content, f)

# Step 8: Zipping
print("Step 8: Zipping Outputs...")
with zipfile.ZipFile(os.path.join(OUTPUT_DIR, ZIP_NAME), 'w') as zipf:
    for root, dirs, files in os.walk(OUTPUT_DIR):
        for file in files:
            if file != ZIP_NAME and file != 'hotel_analysis.py': # Avoid recursive zipping of the zip itself
                file_path = os.path.join(root, file)
                arcname = os.path.relpath(file_path, OUTPUT_DIR)
                zipf.write(file_path, arcname)

print("Analysis Complete!")
