from flask import Flask, render_template, request
import pandas as pd
import os
from sklearn.linear_model import LinearRegression
import matplotlib
import matplotlib.pyplot as plt
import seaborn as sns
import io
import base64
import sqlite3
import platform
from analysis_helpers import get_summary_tables, cluster_departments, get_top_materials
from forecasting import prepare_forecast_data, generate_forecast
from datetime import datetime
from flask import send_file
matplotlib.use('Agg')  # 👈 Use Anti-Grain Geometry backend (non-GUI)



app = Flask(__name__)

# Excel file for storing form data
excel_file = 'material_issues.xlsx'

# ✅ Expected Columns
expected_columns = [
    "Issue Date", "Material Description", "Quantity", "Unit",
    "Issuer Name", "Issuer Department", "Receiver Name", "Receiver Department",
    "Location", "Return Date", "Remarks"
]

# ✅ Initialize Excel file if it doesn't exist
if not os.path.exists(excel_file):
    df_init = pd.DataFrame(columns=expected_columns)
    df_init.to_excel(excel_file, index=False)

@app.route('/')
def index():
    return render_template('form.html')

@app.route('/submit', methods=['POST'])
def submit():
    print("🟡 /submit route was triggered")

    # 🔍 Log form data
    if not request.form:
        print("❌ No form data received")
        return "❌ No form data received. <br><a href='/'>Back to Form</a>"

    for key in request.form:
        print(f"🟢 {key}: {request.form[key]}")

    # ✅ Validate Quantity
    try:
        quantity = float(request.form['quantity'])
        if quantity < 0:
            return "❌ Quantity cannot be negative. <br><a href='/'>Back to Form</a>"
    except ValueError:
        return "❌ Invalid quantity: Please enter a number. <br><a href='/'>Back to Form</a>"

    # ✅ Prepare data dict
    data = {
        "Issue Date": datetime.now().strftime("%Y-%m-%d"),
        "Material Description": request.form.get('material_description', ''),
        "Quantity": quantity,
        "Unit": request.form.get('unit', ''),
        "Issuer Name": request.form.get('issuer_name', ''),
        "Issuer Department": request.form.get('issuer_department', ''),
        "Receiver Name": request.form.get('receiver_name', ''),
        "Receiver Department": request.form.get('receiver_department', ''),
        "Location": request.form.get('location', ''),
        "Return Date": request.form.get('return_date', ''),
        "Remarks": request.form.get('remarks', '')
    }

    print("✅ Form data received:", data)

    # ✅ Save to Excel
    if os.path.exists(excel_file):
        df_existing = pd.read_excel(excel_file)
        df_new = pd.DataFrame([data])
        df_combined = pd.concat([df_existing, df_new], ignore_index=True)
    else:
        df_combined = pd.DataFrame([data])

    df_combined.to_excel(excel_file, index=False)
    print("✅ Data written to Excel file.")
    return "✅ Form submitted and saved successfully! <br><a href='/'>Back to Form</a>"


@app.route('/display', methods=['GET', 'POST'])
def display():
    df = pd.read_excel(excel_file)
    df.columns = df.columns.str.strip().str.title()  # Normalize column names

    # Filters from form
    issuer_dept_filter = request.form.get('issuer_dept_filter', '').strip()
    receiver_dept_filter = request.form.get('receiver_dept_filter', '').strip()
    material_filter = request.form.get('material_filter', '').strip()

    # Apply filters only if columns exist
    if 'Issuer Department' in df.columns and issuer_dept_filter:
        df = df[df['Issuer Department'].str.contains(issuer_dept_filter, case=False, na=False)]

    if 'Receiver Department' in df.columns and receiver_dept_filter:
        df = df[df['Receiver Department'].str.contains(receiver_dept_filter, case=False, na=False)]

    if 'Material Description' in df.columns and material_filter:
        df = df[df['Material Description'].str.contains(material_filter, case=False, na=False)]

    records = df.to_dict(orient='records')

    # Dropdown options with fallback if column is missing
    issuer_depts = sorted(df['Issuer Department'].dropna().unique()) if 'Issuer Department' in df.columns else []
    receiver_depts = sorted(df['Receiver Department'].dropna().unique()) if 'Receiver Department' in df.columns else []
    materials = sorted(df['Material Description'].dropna().unique()) if 'Material Description' in df.columns else []

    return render_template(
        'display.html',
        records=records,
        issuer_dept_filter=issuer_dept_filter,
        receiver_dept_filter=receiver_dept_filter,
        material_filter=material_filter,
        issuer_depts=issuer_depts,
        receiver_depts=receiver_depts,
        materials=materials
    )

@app.route('/report')
def report():
    df = pd.read_excel(excel_file)

    # 🛠️ Normalize column headers to lowercase
    df.columns = df.columns.astype(str).str.strip().str.lower()

    # ✅ Ensure 'quantity' is numeric and filter out missing values
    df['quantity'] = pd.to_numeric(df.get('quantity', pd.Series()), errors='coerce')
    df = df.dropna(subset=['quantity'])

    # ✅ Material Summary
    if 'material description' in df.columns:
        material_summary = df.groupby('material description')['quantity'].sum().reset_index()
    else:
        material_summary = pd.DataFrame(columns=['material description', 'quantity'])
    material_summary_html = material_summary.to_html(index=False, border=1, classes='table')

    # ✅ Issuer Department Summary
    if 'issuer department' in df.columns:
        issuer_department_summary = df['issuer department'].value_counts().reset_index()
        issuer_department_summary.columns = ['Issuer Department', 'Number of Issues']
    else:
        issuer_department_summary = pd.DataFrame(columns=['Issuer Department', 'Number of Issues'])
    issuer_department_summary_html = issuer_department_summary.to_html(index=False, border=1, classes='table')

    # ✅ Receiver Department Summary
    if 'receiver department' in df.columns:
        receiver_department_summary = df['receiver department'].value_counts().reset_index()
        receiver_department_summary.columns = ['Receiver Department', 'Number of Issues']
    else:
        receiver_department_summary = pd.DataFrame(columns=['Receiver Department', 'Number of Issues'])
    receiver_department_summary_html = receiver_department_summary.to_html(index=False, border=1, classes='table')

    # ✅ Max Material Info
    if not material_summary.empty:
        max_row = material_summary.loc[material_summary['quantity'].idxmax()]
        max_material_info = f"{max_row['material description']} ({max_row['quantity']})"
    else:
        max_material_info = "No materials available"

    return render_template('report.html',
                           material_summary=material_summary_html,
                           issuer_department_summary=issuer_department_summary_html,
                           receiver_department_summary=receiver_department_summary_html,
                           max_material=max_material_info)

@app.route('/return_compliance')
def return_compliance():
    df = pd.read_excel(excel_file)
    df.columns = df.columns.str.strip().str.title()

    if 'Issue Date' not in df.columns or 'Return Date' not in df.columns:
        return "Missing 'Issue Date' or 'Return Date' columns in Excel."

    df['Issue Date'] = pd.to_datetime(df['Issue Date'], errors='coerce')
    df['Return Date'] = pd.to_datetime(df['Return Date'], errors='coerce')

    df['Return Delay (days)'] = (df['Return Date'] - df['Issue Date']).dt.days
    df['Return Delay (days)'] = df['Return Delay (days)'].fillna(9999)

    df['On Time'] = df['Return Delay (days)'] <= 7  # example threshold

    on_time_percent = round(100 * df['On Time'].mean(), 2)

    if 'Receiver Department' in df.columns:
        delay_summary = df.groupby('Receiver Department', as_index=False)['Return Delay (days)'].mean()
        delay_summary.columns = ['Receiver Department', 'Avg Delay (days)']
    else:
        delay_summary = pd.DataFrame(columns=['Receiver Department', 'Avg Delay (days)'])

    delay_table = delay_summary.to_html(index=False, classes='table table-striped table-bordered')

    return render_template('return_compliance.html',
                           on_time_percent=on_time_percent,
                           delay_table=delay_table)


@app.route('/forecast')
def forecast():
    df = pd.read_excel(excel_file)

    # 🧼 Standardize column names
    df.columns = df.columns.str.strip().str.title()

    # ✅ Validate required columns
    if 'Issue Date' not in df.columns or 'Quantity' not in df.columns:
        return "❌ Missing 'Issue Date' or 'Quantity' column in the Excel file."

    # 🧼 Clean data types
    df['Issue Date'] = pd.to_datetime(df['Issue Date'], errors='coerce')
    df['Quantity'] = pd.to_numeric(df['Quantity'], errors='coerce')
    df.dropna(subset=['Issue Date', 'Quantity'], inplace=True)

    # ✅ Forecast Preparation
    monthly_df = prepare_forecast_data(df)  # Assumes a monthly sum DataFrame with 'Date' and 'Quantity'
    forecast_df = generate_forecast(monthly_df, periods=3)  # Forecast for next 3 months

    # ✅ HTML Table for forecast
    forecast_html = forecast_df.to_html(index=False, border=1, classes="table table-bordered table-striped")

    # ✅ Generate monthly trend from actual data
    trend = df.groupby(df['Issue Date'].dt.to_period("M"))['Quantity'].sum()
    trend.index = trend.index.astype(str)

    # 📊 Plot the trend
    plt.figure(figsize=(7, 4))
    trend.plot(marker='o', color='#0b5394')
    plt.title('Forecast Trend')
    plt.xlabel('Month')
    plt.ylabel('Quantity')
    plt.grid(True, linestyle='--', alpha=0.5)
    plt.xticks(rotation=45)
    plt.tight_layout()

    # 🎨 Convert plot to base64
    buf = io.BytesIO()
    plt.savefig(buf, format='png')
    buf.seek(0)
    plot_url = base64.b64encode(buf.getvalue()).decode()

    return render_template("forecast.html",
                           forecast_table=forecast_html,
                           plot_url=plot_url)



@app.route('/forecast_linear')
def forecast_linear():
    # Read and clean the Excel data
    df = pd.read_excel(excel_file)
    df['Issue Date'] = pd.to_datetime(df['Issue Date'], errors='coerce')
    df['Quantity'] = pd.to_numeric(df['Quantity'], errors='coerce')
    df.dropna(subset=['Issue Date', 'Quantity'], inplace=True)

    if df.empty:
        forecast_df = pd.DataFrame({'Month': ['N/A'], 'Predicted Quantity': ['No data available']})
        plot_url = ""
        return render_template("forecast_linear.html", forecast_table=forecast_df.to_html(index=False), plot_url=plot_url)

    # Group monthly quantity
    monthly = df.groupby(df['Issue Date'].dt.to_period('M'))['Quantity'].sum().reset_index()
    monthly['Month'] = monthly['Issue Date'].dt.to_timestamp()
    monthly.drop(columns='Issue Date', inplace=True)

    # Calculate 3-month moving average
    monthly['Moving Average'] = monthly['Quantity'].rolling(window=3).mean()

    # Forecast next month based on latest moving average
    if not monthly['Month'].dropna().empty:
        last_ma = monthly['Moving Average'].iloc[-1]
        next_month = monthly['Month'].max() + pd.DateOffset(months=1)
        forecast_month = next_month.strftime('%Y-%m') if pd.notna(next_month) else 'N/A'
        forecast_quantity = round(last_ma, 2) if not pd.isna(last_ma) else 'N/A'
    else:
        forecast_month = 'N/A'
        forecast_quantity = 'N/A'

    forecast_df = pd.DataFrame({
        'Month': [forecast_month],
        'Predicted Quantity': [forecast_quantity]
    })

    # Plot trend with moving average
    plt.figure(figsize=(10, 5))
    plt.plot(monthly['Month'], monthly['Quantity'], marker='o', label='Actual Quantity')
    plt.plot(monthly['Month'], monthly['Moving Average'], marker='s', linestyle='--', label='3-Month MA')
    plt.title('Monthly Quantity with 3-Month Moving Average')
    plt.xlabel('Month')
    plt.ylabel('Quantity')
    plt.xticks(rotation=45)
    plt.legend()
    plt.tight_layout()

    buf = io.BytesIO()
    plt.savefig(buf, format='png')
    buf.seek(0)
    plot_url = base64.b64encode(buf.read()).decode('utf-8')

    return render_template("forecast_linear.html",
                           forecast_table=forecast_df.to_html(index=False, classes="table table-bordered table-striped"),
                           plot_url=plot_url)


@app.route('/advanced_report')
def advanced_report():
    df = pd.read_excel(excel_file)
    df.columns = df.columns.str.strip().str.title()

    # Material Summary
    if 'Material Description' in df.columns:
        material_summary = df['Material Description'].value_counts().reset_index()
        material_summary.columns = ['Material', 'Count']
    else:
        material_summary = pd.DataFrame(columns=['Material', 'Count'])

    # Issuer Department Summary
    if 'Issuer Department' in df.columns:
        issuer_dept_summary = df['Issuer Department'].value_counts().reset_index()
        issuer_dept_summary.columns = ['Issuer Department', 'Count']
    else:
        issuer_dept_summary = pd.DataFrame(columns=['Issuer Department', 'Count'])

    # Receiver Department Summary
    if 'Receiver Department' in df.columns:
        receiver_dept_summary = df['Receiver Department'].value_counts().reset_index()
        receiver_dept_summary.columns = ['Receiver Department', 'Count']
    else:
        receiver_dept_summary = pd.DataFrame(columns=['Receiver Department', 'Count'])

    # Cluster table (dummy for now if no clustering applied)
    cluster_table = pd.DataFrame({
        'Department': df['Receiver Department'].unique() if 'Receiver Department' in df.columns else [],
        'Cluster': ['A'] * len(df['Receiver Department'].unique()) if 'Receiver Department' in df.columns else []
    })

    return render_template('advanced_report.html',
                           material_summary=material_summary.to_html(index=False, classes='table table-striped'),
                           issuer_dept_summary=issuer_dept_summary.to_html(index=False, classes='table table-striped'),
                           receiver_dept_summary=receiver_dept_summary.to_html(index=False, classes='table table-striped'),
                           cluster_table=cluster_table.to_html(index=False, classes='table table-striped'))




@app.route('/dashboard')
def dashboard():
    df = pd.read_excel(excel_file)
    df.columns = df.columns.str.strip().str.title()  # Normalize headers like "Issuer Department"

    # ✅ Check required columns
    if 'Issue Date' not in df.columns or 'Quantity' not in df.columns:
        return "❌ Error: 'Issue Date' or 'Quantity' column not found in the Excel file."

    # ✅ Convert types
    df['Issue Date'] = pd.to_datetime(df['Issue Date'], errors='coerce')
    df['Quantity'] = pd.to_numeric(df['Quantity'], errors='coerce')
    df = df.dropna(subset=['Issue Date', 'Quantity'])

    # ✅ Total entries
    total_entries = len(df)

    # ✅ Top Issuer Department
    if 'Issuer Department' in df.columns and not df['Issuer Department'].dropna().empty:
        top_issuer_dept = df['Issuer Department'].value_counts().idxmax()
    else:
        top_issuer_dept = "N/A"

    # ✅ Average quantity
    avg_quantity = round(df['Quantity'].mean(), 2) if not df['Quantity'].empty else 0

    # ✅ Top materials
    if 'Material Description' in df.columns and not df['Material Description'].dropna().empty:
        top_materials = df['Material Description'].value_counts().head(3).to_dict()
    else:
        top_materials = {}

    # ✅ Trend Plot
    trend = df.groupby(df['Issue Date'].dt.to_period("M"))['Quantity'].sum()
    trend.index = trend.index.astype(str)

    plt.figure(figsize=(7, 4))
    trend.plot(marker='o')
    plt.title('Monthly Material Issue Trend')
    plt.xlabel('Month')
    plt.ylabel('Total Quantity')
    plt.xticks(rotation=45)
    plt.tight_layout()

    buf = io.BytesIO()
    plt.savefig(buf, format='png')
    buf.seek(0)
    trend_img = base64.b64encode(buf.getvalue()).decode()

    # ✅ Return updated template variables
    return render_template("dashboard.html",
                           total_entries=total_entries,
                           top_issuer_dept=top_issuer_dept,
                           avg_quantity=avg_quantity,
                           top_materials=top_materials,
                           trend_img=trend_img)

@app.route('/analytics')
def analytics():
    df = pd.read_excel(excel_file)

    # 🔄 Normalize column headers
    df.columns = df.columns.str.strip().str.lower()
    print("🔍 Columns in Excel:", df.columns.tolist())  # DEBUG: Show real column names

    # ✅ Defensive check: is 'material description' and 'quantity' present?
    if 'material description' not in df.columns or 'quantity' not in df.columns:
        return render_template("analytics.html",
                               top_materials_img=None,
                               receiver_dept_pie_img=None,
                               error="Required columns 'Material Description' or 'Quantity' not found in the Excel file.")

    # ✅ Convert quantity to numeric
    df['quantity'] = pd.to_numeric(df['quantity'], errors='coerce')
    df = df.dropna(subset=['material description', 'quantity'])

    # ✅ Top materials summary
    top_materials_df = df.groupby('material description')['quantity'].sum().nlargest(5).reset_index()
    top_materials_df.columns = ['material', 'quantity']
    top_materials = top_materials_df.set_index('material')['quantity'].to_dict()

    # ✅ Receiver Department summary (safe check)
    if 'receiver department' in df.columns:
        receiver_dept_summary = df['receiver department'].value_counts().reset_index()
        receiver_dept_summary.columns = ['Receiver Department', 'Count']
    else:
        receiver_dept_summary = pd.DataFrame(columns=['Receiver Department', 'Count'])

    # ✅ Top materials bar plot
    plt.figure(figsize=(6, 4))
    sns.barplot(data=top_materials_df, x='material', y='quantity', hue='material', palette="Blues_d", legend=False)
    plt.title('Top 5 Materials')
    plt.xticks(rotation=45)
    plt.tight_layout()
    buf1 = io.BytesIO()
    plt.savefig(buf1, format='png')
    buf1.seek(0)
    top_materials_img = base64.b64encode(buf1.getvalue()).decode()
    plt.close()

    # ✅ Receiver Department pie chart
    plt.figure(figsize=(6, 6))
    if not receiver_dept_summary.empty:
        receiver_dept_summary.set_index('Receiver Department').plot.pie(
            y='Count', autopct='%1.1f%%', legend=False)
    plt.ylabel('')
    plt.title('Receiver Department-wise Demand')
    plt.tight_layout()
    buf2 = io.BytesIO()
    plt.savefig(buf2, format='png')
    buf2.seek(0)
    receiver_dept_pie_img = base64.b64encode(buf2.getvalue()).decode()
    plt.close()

    return render_template(
        "analytics.html",
        top_materials_img=top_materials_img,
        receiver_dept_pie_img=receiver_dept_pie_img,
        error=None
    )


@app.route('/analysis')
def analysis():
    df = pd.read_excel(excel_file)

    # ✅ Clean 'Issue Date' and 'Quantity' columns
    df['Issue Date'] = pd.to_datetime(df['Issue Date'], errors='coerce')
    df['Quantity'] = pd.to_numeric(df['Quantity'], errors='coerce')
    df = df.dropna(subset=['Issue Date', 'Quantity'])

    total_entries = len(df)

    # ✅ Top 3 Materials
    top_materials = df['Material Description'].value_counts().head(3).to_dict()

    # ✅ Use Receiver Department instead of old Department column
    if 'Receiver Department' in df.columns and not df['Receiver Department'].dropna().empty:
        top_dept = df['Receiver Department'].value_counts().idxmax()
    else:
        top_dept = "No receiver department data"

    # ✅ Average Quantity
    avg_quantity = round(df['Quantity'].mean(), 2) if not df.empty else 0

    # ✅ Monthly Trend Plot
    trend = df.groupby(df['Issue Date'].dt.to_period("M"))['Quantity'].sum()
    trend.index = trend.index.astype(str)

    plt.figure(figsize=(7, 4))
    trend.plot(marker='o')
    plt.title('Monthly Quantity Trend')
    plt.xlabel('Month')
    plt.ylabel('Quantity')
    plt.xticks(rotation=45)
    plt.tight_layout()

    buf = io.BytesIO()
    plt.savefig(buf, format='png')
    buf.seek(0)
    trend_img = base64.b64encode(buf.getvalue()).decode()
    plt.close()

    return render_template("analysis.html",
                           total_entries=total_entries,
                           top_materials=top_materials,
                           top_dept=top_dept,
                           avg_quantity=avg_quantity,
                           trend_img=trend_img)


@app.route('/predict')
def predict():
    df = pd.read_excel(excel_file)

    # ✅ Clean column names
    df.columns = df.columns.str.strip().str.title()

    # ✅ Ensure required columns exist
    if 'Issue Date' not in df.columns or 'Quantity' not in df.columns:
        return "❌ 'Issue Date' or 'Quantity' column not found in Excel file."

    # ✅ Clean data
    df['Issue Date'] = pd.to_datetime(df['Issue Date'], errors='coerce')
    df['Quantity'] = pd.to_numeric(df['Quantity'], errors='coerce')
    df = df.dropna(subset=['Issue Date', 'Quantity'])

    # ✅ Forecasting
    monthly_df = prepare_forecast_data(df)
    forecast_df = generate_forecast(monthly_df, periods=1)

    # ✅ Prevent IndexError on empty forecast
    if forecast_df.empty or 'Predicted Quantity' not in forecast_df.columns:
        prediction = "⚠️ Forecast not available"
    else:
        prediction = round(forecast_df['Predicted Quantity'].iloc[0], 2)

    # ✅ Monthly trend for plotting
    trend = df.groupby(df['Issue Date'].dt.to_period("M"))['Quantity'].sum()
    trend.index = trend.index.astype(str)

    # ✅ Plot trend
    plt.figure(figsize=(7, 4))
    trend.plot(marker='o')
    plt.title('Next Month Prediction Trend')
    plt.xlabel('Month')
    plt.ylabel('Quantity')
    plt.xticks(rotation=45)
    plt.tight_layout()

    buf = io.BytesIO()
    plt.savefig(buf, format='png')
    buf.seek(0)
    trend_img = base64.b64encode(buf.getvalue()).decode()

    return render_template("predict.html",
                           prediction=prediction,
                           trend_img=trend_img)

@app.route('/test_insert')
def test_insert():
    test_data = {
        "Issue Date": pd.Timestamp.now().strftime('%Y-%m-%d'),  # Use current date
        "Material Description": "Test Material",
        "Quantity": 10,
        "Unit": "pcs",
        "Issuer Name": "Test Issuer",
        "Receiver Name": "Test Receiver",
        "Issuer Department": "Test Dept A",
        "Receiver Department": "Test Dept B",
        "Location": "Test Location",
        "Return Date": "2025-07-15",
        "Remarks": "Test entry"
    }

    # Load existing Excel file
    df = pd.read_excel(excel_file)

    # Create new row and append
    df_new = pd.DataFrame([test_data])
    df = pd.concat([df, df_new], ignore_index=True)

    # Save updated file
    df.to_excel(excel_file, index=False)

    return "✅ Test data inserted with updated structure"

@app.route('/upload', methods=['GET'])
def upload_page():
    return render_template("upload.html")


@app.route('/upload_excel', methods=['POST'])
def upload_excel():
    file = request.files.get('excel_file')

    if not file:
        return "❌ No file selected"

    try:
        # Read uploaded file into DataFrame
        df = pd.read_excel(file)

        # Normalize headers
        df.columns = df.columns.str.strip().str.title()

        # Save to your main Excel file
        df.to_excel(excel_file, index=False)

        return "✅ Excel uploaded successfully! <br><a href='/display'>View Data</a>"
    except Exception as e:
        return f"❌ Upload failed: {e}"


@app.route('/home')
def home():
    return render_template('home.html')

@app.route('/download_excel')
def download_excel():
    return send_file(excel_file, as_attachment=True)

@app.route('/ping')
def ping():
    return "✅ Flask is running and responsive"


    # Start Flask app
    app.run(host='0.0.0.0', port=5000, debug=True)

if __name__ == '__main__':
    app.run(host='0.0.0.0', port=5000, debug=True)       