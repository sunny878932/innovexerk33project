


# from flask import Flask, render_template, request, jsonify, send_file
# from datetime import datetime
# import pyodbc
# import openpyxl
# import os
# import logging
# import zipfile
# import io
# from tag_map import tag_map

# # Configure logging
# logging.basicConfig(level=logging.DEBUG, format='%(asctime)s - %(levelname)s - %(message)s')

# app = Flask(__name__)
# app.secret_key = 'your_secret_key'

# # ---------- DB CONFIG ----------
# db_config = {
#     'server': r'Administrator\SQLEXPRESS',
#     'database': 'plc_data_update',
#     'username': 'sa',
#     'password': 'Admin@123#',
#     'driver': '{ODBC Driver 17 for SQL Server}'
# }

# # ---------- REPORTS FOLDER ----------
# REPORTS_DIR = r"C:\sql_energy_reports\Daily_Reports"
# os.makedirs(REPORTS_DIR, exist_ok=True)

# # ---------- TABLE TO TEMPLATE MAPPING ----------
# table_mapping = {
#     'EnrgyDta1': {
#         'db_table': 'table1',
#         'template': r"C:\sql_energy_reports\ACDB MFM.xlsx",
#         'display_name': 'ACDB MFM'
#     },
#     'EnrgyDta2': {
#         'db_table': 'table2',
#         'template': r"C:\sql_energy_reports\INVERTER ROOM-1 MFM.xlsx",
#         'display_name': 'ICR-1 MFM'
#     },
#     'EnrgyDta3': {
#         'db_table': 'table3',
#         'template': r"C:\sql_energy_reports\INVERTER ROOM-2 MFM.xlsx",
#         'display_name': 'ICR-2 MFM'
#     },
#     'EnrgyDta4': {
#         'db_table': 'table4',
#         'template': r"C:\sql_energy_reports\INVERTER ROOM-3 MFM.xlsx",
#         'display_name': 'ICR-3 MFM'
#     },
#     'EnrgyDta5': {
#         'db_table': 'table5',
#         'template': r"C:\sql_energy_reports\OUTGOING PANEL MFM.xlsx",
#         'display_name': 'MCR MFM OUT'
#     },
#     'EnrgyDta6': {
#         'db_table': 'table6',
#         'template': r"C:\sql_energy_reports\DAILY GENERATION.xlsx",
#         'display_name': 'Daily Generate Report'
#     },
#     'EnrgyDta7': {
#         'db_table': 'table7',
#         'template': r"C:\sql_energy_reports\INVERTER DATA ICR-1.xlsx",
#         'display_name': 'INVERTER -1'
#     },
#     'EnrgyDta8': {
#         'db_table': 'INV_2',
#         'template': r"C:\sql_energy_reports\INVERTER DATA ICR-2.xlsx",
#         'display_name': 'INVERTER -2'
#     },
#     'EnrgyDta9': {
#         'db_table': 'INV_3',
#         'template': r"C:\sql_energy_reports\INVERTER DATA ICR-3.xlsx",
#         'display_name': 'INVERTER -3'
#     },
#     'EnrgyDta10': {
#         'db_table': 'INV_4',
#         'template': r"C:\sql_energy_reports\INVERTER DATA ICR-4.xlsx",
#         'display_name': 'INVERTER -4'
#     },
#     'EnrgyDta11': {
#         'db_table': 'INV_5',
#         'template': r"C:\sql_energy_reports\INVERTER DATA ICR-5.xlsx",
#         'display_name': 'INVERTER -5'
#     },
#     'EnrgyDta12': {
#         'db_table': 'INV_6',
#         'template': r"C:\sql_energy_reports\INVERTER DATA ICR-6.xlsx",
#         'display_name': 'INVERTER -6'
#     },
#     'EnrgyDta13': {
#         'db_table': 'INV_7',
#         'template': r"C:\sql_energy_reports\INVERTER DATA ICR-7.xlsx",
#         'display_name': 'INVERTER -7'
#     },
#     'EnrgyDta14': {
#         'db_table': 'INV_8',
#         'template': r"C:\sql_energy_reports\INVERTER DATA ICR-8.xlsx",
#         'display_name': 'INVERTER -8'
#     },
#     'EnrgyDta15': {
#         'db_table': 'INV_9',
#         'template': r"C:\sql_energy_reports\INVERTER DATA ICR-9.xlsx",
#         'display_name': 'INVERTER -9'
#     },
#     'EnrgyDta16': {
#         'db_table': 'INV_10',
#         'template': r"C:\sql_energy_reports\INVERTER DATA ICR-10.xlsx",
#         'display_name': 'INVERTER -10'
#     },
#     'EnrgyDta17': {
#         'db_table': 'INV_11',
#         'template': r"C:\sql_energy_reports\INVERTER DATA ICR-11.xlsx",
#         'display_name': 'INVERTER -11'
#     },
#     'EnrgyDta18': {
#         'db_table': 'INV_12',
#         'template': r"C:\sql_energy_reports\INVERTER DATA ICR-12.xlsx",
#         'display_name': 'INVERTER -12'
#     },
#     'EnrgyDta19': {
#         'db_table': 'table8',
#         'template': r"C:\sql_energy_reports\WEATHER.xlsx",
#         'display_name': 'Weather Report'
#     },
#     'SCB1': {
#         'db_table': 'SCB1',
#         'template': r"C:\sql_energy_reports\INVERTER SCB ICR-1.xlsx",
#         'display_name': 'SCB-1'
#     },
#     'SCB2': {
#         'db_table': 'SCB2',
#         'template': r"C:\sql_energy_reports\INVERTER SCB ICR-2.xlsx",
#         'display_name': 'SCB-2'
#     },
#     'SCB3': {
#         'db_table': 'SCB3',
#         'template': r"C:\sql_energy_reports\INVERTER SCB ICR-3.xlsx",
#         'display_name': 'SCB-3'
#     },
#     'SCB4': {
#         'db_table': 'SCB4',
#         'template': r"C:\sql_energy_reports\INVERTER ICR-4 SCB4.xlsx",
#         'display_name': 'SCB-4'
#     },
#     'SCB5': {
#         'db_table': 'SCB5',
#         'template': r"C:\sql_energy_reports\INVERTER ICR-2 SCB5.xlsx",
#         'display_name': 'SCB-5'
#     },
#     'SCB6': {
#         'db_table': 'SCB6',
#         'template': r"C:\sql_energy_reports\INVERTER ICR-2 SCB6.xlsx",
#         'display_name': 'SCB-6'
#     },
#     'SCB7': {
#         'db_table': 'SCB7',
#         'template': r"C:\sql_energy_reports\INVERTER ICR-1 SCB7.xlsx",
#         'display_name': 'SCB-7'
#     },
#     'SCB8': {
#         'db_table': 'SCB8',
#         'template': r"C:\sql_energy_reports\INVERTER ICR-2 SCB8.xlsx",
#         'display_name': 'SCB-8'
#     },
#     'SCB9': {
#         'db_table': 'SCB9',
#         'template': r"C:\sql_energy_reports\INVERTER ICR-1 SCB9.xlsx",
#         'display_name': 'SCB-9'
#     },
#     'SCB10': {
#         'db_table': 'SCB10',
#         'template': r"C:\sql_energy_reports\INVERTER ICR-10 SCB10.xlsx",
#         'display_name': 'SCB-10'
#     },
#     'SCB11': {
#         'db_table': 'SCB11',
#         'template': r"C:\sql_energy_reports\INVERTER ICR-3 SCB11.xlsx",
#         'display_name': 'SCB-11'
#     },
#     'SCB12': {
#         'db_table': 'SCB12',
#         'template': r"C:\sql_energy_reports\INVERTER SCB ICR-12.xlsx",
#         'display_name': 'SCB-12'
#     },
#     'EnrgyDta20': {
#         'db_table': 'TOT',
#         'template': r"C:\sql_energy_reports\OG EXPORT PR&CUF.xlsx",
#         'display_name': 'Total Report'
#     }
# }

# # ---------- DB CONNECTION ----------
# def connect_db():
#     conn_str = (
#         f"DRIVER={db_config['driver']};"
#         f"SERVER={db_config['server']};"
#         f"DATABASE={db_config['database']};"
#         f"UID={db_config['username']};"
#         f"PWD={db_config['password']}"
#     )
#     try:
#         conn = pyodbc.connect(conn_str, timeout=5)
#         logging.debug("Database connection established successfully")
#         return conn
#     except pyodbc.Error as e:
#         logging.error(f"Database connection failed: {str(e)}")
#         raise Exception(f"Database connection failed: {str(e)}")

# # ---------- VALIDATE TABLE COLUMNS ----------
# def validate_columns(cursor, table_name, expected_columns):
#     try:
#         cursor.execute(f"SELECT COLUMN_NAME FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = ?", (table_name,))
#         db_columns = [row[0] for row in cursor.fetchall()]
#         missing_columns = [col for col in expected_columns if col not in db_columns]
#         if missing_columns:
#             logging.warning(f"Columns missing in {table_name}: {missing_columns}")
#             return False, missing_columns
#         logging.debug(f"All expected columns found in {table_name}: {expected_columns}")
#         return True, []
#     except pyodbc.Error as e:
#         logging.error(f"Error validating columns for {table_name}: {str(e)}")
#         return False, []

# # ---------- GENERATE REPORTS ----------
# def generate_reports(selected_tables, start_date, end_date):
#     files = []
#     errors = []
#     try:
#         start_datetime = datetime.strptime(start_date, '%Y-%m-%d')
#         end_datetime = datetime.strptime(end_date, '%Y-%m-%d').replace(hour=23, minute=59, second=59)

#         if start_datetime > end_datetime:
#             logging.warning("Invalid date range: start date after end date")
#             return files, ["Start date must be before end date"]

#         conn = connect_db()
#         cursor = conn.cursor()

#         for selected_table in selected_tables:
#             if selected_table in table_mapping:
#                 mapping = table_mapping[selected_table]
#                 db_table = mapping['db_table']
#                 template_path = mapping['template']
#                 display_name = mapping['display_name']

#                 # Get tag mapping
#                 logging.debug(f"Fetching tag mapping for {db_table}")
#                 tags = tag_map.get(db_table, [])
#                 if not tags:
#                     logging.error(f"No tag mapping found for {db_table}")
#                     files.append((display_name, None))
#                     errors.append(f"No tag mapping found for {display_name}")
#                     continue

#                 columns = ['timestamp'] + [tag[0] for tag in tags]
#                 logging.debug(f"Query columns for {db_table}: {columns}")

#                 # Validate columns exist in DB
#                 valid, missing_columns = validate_columns(cursor, db_table, [tag[0] for tag in tags])
#                 if not valid:
#                     logging.error(f"Missing columns in {db_table}: {missing_columns}")
#                     files.append((display_name, None))
#                     errors.append(f"Missing columns in {display_name}: {missing_columns}")
#                     continue

#                 query_columns = ', '.join(columns)

#                 # First try query with 5-minute interval
#                 query = f"""
#                     SELECT {query_columns}
#                     FROM {db_table}
#                     WHERE timestamp BETWEEN ? AND ?
#                     AND DATEPART(minute, timestamp) % 5 = 0
#                     ORDER BY timestamp
#                 """
#                 logging.debug(f"Executing query with 5-minute filter: {query} with dates {start_datetime}, {end_datetime}")

#                 try:
#                     cursor.execute(query, (start_datetime, end_datetime))
#                     data = cursor.fetchall()
#                     logging.debug(f"Retrieved {len(data)} rows for {db_table} with 5-minute filter")
#                 except pyodbc.Error as e:
#                     logging.error(f"Query failed for {selected_table}: {str(e)}")
#                     files.append((display_name, None))
#                     errors.append(f"Query failed for {display_name}: {str(e)}")
#                     continue

#                 # If no data, try without 5-minute filter
#                 if not data:
#                     logging.warning(f"No data found with 5-minute filter for {db_table}. Trying without filter.")
#                     query = f"""
#                         SELECT {query_columns}
#                         FROM {db_table}
#                         WHERE timestamp BETWEEN ? AND ?
#                         ORDER BY timestamp
#                     """
#                     logging.debug(f"Executing query without 5-minute filter: {query} with dates {start_datetime}, {end_datetime}")
#                     try:
#                         cursor.execute(query, (start_datetime, end_datetime))
#                         data = cursor.fetchall()
#                         logging.debug(f"Retrieved {len(data)} rows for {db_table} without 5-minute filter")
#                     except pyodbc.Error as e:
#                         logging.error(f"Query failed for {selected_table} without 5-minute filter: {str(e)}")
#                         files.append((display_name, None))
#                         errors.append(f"Query failed for {display_name} without 5-minute filter: {str(e)}")
#                         continue

#                 if not data:
#                     logging.warning(f"No data found for {db_table} between {start_date} and {end_date}")
#                     files.append((display_name, None))
#                     errors.append(f"No data found for {display_name} between {start_date} and {end_date}")
#                     continue

#                 # Load template
#                 try:
#                     wb = openpyxl.load_workbook(template_path)
#                     ws = wb.active
#                     logging.debug(f"Loaded template {template_path}")
#                 except Exception as e:
#                     logging.error(f"Failed to load template {template_path}: {str(e)}")
#                     files.append((display_name, None))
#                     errors.append(f"Failed to load template for {display_name}: {str(e)}")
#                     continue

#                 # Determine columns for start and end dates based on table
#                 if selected_table == 'EnrgyDta1':
#                     start_text_cols = [12, 13]
#                     start_date_cols = [13, 14]
#                     end_text_cols = [15, 16]
#                     end_date_cols = [16, 17]
#                 else:
#                     start_text_cols = []
#                     start_date_cols = [5]
#                     end_text_cols = []
#                     end_date_cols = [8]

#                 # Unmerge cells for text and date columns if merged
#                 for col in start_text_cols + start_date_cols + end_text_cols + end_date_cols:
#                     cell_coord = ws.cell(row=3, column=col).coordinate
#                     for merged_range in list(ws.merged_cells.ranges):
#                         if cell_coord in merged_range:
#                             try:
#                                 ws.unmerge_cells(str(merged_range))
#                                 logging.debug(f"Unmerged cells for {cell_coord}")
#                             except Exception as e:
#                                 logging.error(f"Error unmerging cells for {cell_coord}: {str(e)}")
#                                 continue

#                 # Write text and dates in row 3
#                 if selected_table == 'EnrgyDta1':
#                     for col in start_text_cols:
#                         ws.cell(row=3, column=col).value = "Start Date"
#                     for col in start_date_cols:
#                         ws.cell(row=3, column=col).value = start_datetime.date()
#                     for col in end_text_cols:
#                         ws.cell(row=3, column=col).value = "End Date"
#                     for col in end_date_cols:
#                         ws.cell(row=3, column=col).value = end_datetime.date()
#                 else:
#                     for col in start_date_cols:
#                         ws.cell(row=3, column=col).value = start_datetime.date()
#                     for col in end_date_cols:
#                         ws.cell(row=3, column=col).value = end_datetime.date()

#                 # Fill data, checking for merged cells
#                 row = 5
#                 for record in data:
#                     cell = ws.cell(row=row, column=1)
#                     if cell.coordinate not in ws.merged_cells:
#                         cell.value = record[0]
#                     else:
#                         for merged_range in ws.merged_cells.ranges:
#                             if cell.coordinate in merged_range:
#                                 ws.cell(row=merged_range.min_row, column=merged_range.min_col).value = record[0]
#                                 break

#                     for tag, col_index in tags:
#                         tag_index = columns.index(tag)
#                         cell = ws.cell(row=row, column=col_index)
#                         if cell.coordinate not in ws.merged_cells:
#                             cell.value = record[tag_index]
#                         else:
#                             for merged_range in ws.merged_cells.ranges:
#                                 if cell.coordinate in merged_range:
#                                     ws.cell(row=merged_range.min_row, column=merged_range.min_col).value = record[tag_index]
#                                     break
#                     row += 1

#                 # Save file
#                 filename = f"{display_name.replace(' ', '_')}_{start_date}_to_{end_date}.xlsx"
#                 filepath = os.path.join(REPORTS_DIR, filename)
#                 try:
#                     wb.save(filepath)
#                     logging.debug(f"Saved report to {filepath}")
#                     files.append((display_name, filename))
#                 except Exception as e:
#                     logging.error(f"Failed to save report for {selected_table}: {str(e)}")
#                     files.append((display_name, None))
#                     errors.append(f"Failed to save report for {display_name}: {str(e)}")
#                     continue
#             else:
#                 logging.warning(f"Table {selected_table} not supported")
#                 files.append((selected_table, None))
#                 errors.append(f"Table {selected_table} not supported")

#         conn.close()
#         logging.debug("Database connection closed")
#         return files, errors

#     except Exception as e:
#         logging.error(f"Error generating report: {str(e)}")
#         if 'conn' in locals():
#             conn.close()
#             logging.debug("Database connection closed after error")
#         return files, [str(e)]

# # ---------- MAIN ROUTE ----------
# @app.route('/', methods=['GET', 'POST'])
# def index():
#     if request.method == 'POST':
#         # Collect all selected tables
#         selected_tables = (
#             request.form.getlist('tables') +
#             request.form.getlist('scb_tables') +
#             request.form.getlist('inverter_tables')
#         )
#         start_date = request.form.get('start_date')
#         end_date = request.form.get('end_date')

#         if not selected_tables or not start_date or not end_date:
#             logging.warning("Missing required form inputs")
#             return jsonify({
#                 'status': 'error',
#                 'message': 'Please select at least one table and provide both start and end dates.',
#                 'files': []
#             }), 400

#         # Generate reports
#         files, errors = generate_reports(selected_tables, start_date, end_date)

#         # Create zip file
#         zip_buffer = io.BytesIO()
#         with zipfile.ZipFile(zip_buffer, 'w', zipfile.ZIP_DEFLATED) as zip_file:
#             for display_name, filename in files:
#                 if filename:
#                     filepath = os.path.join(REPORTS_DIR, filename)
#                     zip_file.write(filepath, filename)

#         zip_buffer.seek(0)

#         # Prepare response
#         file_list = [display_name for display_name, filename in files if filename]
#         if not file_list:
#             logging.warning("No reports generated successfully")
#             return jsonify({
#                 'status': 'error',
#                 'message': 'No reports generated successfully' + (f": {', '.join(errors)}" if errors else ''),
#                 'files': []
#             }), 500

#         logging.info(f"Generated zip file with {len(file_list)} reports")
#         return send_file(
#             zip_buffer,
#             mimetype='application/zip',
#             as_attachment=True,
#             download_name=f"reports_{start_date}_to_{end_date}.zip"
#         )

#     return render_template('index.html')

# # ---------- MAIN ----------
# if __name__ == '__main__':
#     app.run(host='0.0.0.0', port=5000, debug=True)


# from flask import Flask, render_template, request, jsonify, send_file
# from datetime import datetime
# import pyodbc
# import openpyxl
# import os
# import logging
# import zipfile
# import io
# from tag_map import tag_map

# # Configure logging
# logging.basicConfig(level=logging.DEBUG, format='%(asctime)s - %(levelname)s - %(message)s')

# app = Flask(__name__)
# app.secret_key = 'your_secret_key'

# # ---------- DB CONFIG ----------
# db_config = {
#     'server': r'Administrator\SQLEXPRESS',
#     'database': 'plc_data_update',
#     'username': 'sa',
#     'password': 'Admin@123#',
#     'driver': '{ODBC Driver 17 for SQL Server}'
# }

# # ---------- REPORTS FOLDER ----------
# REPORTS_DIR = r"C:\sql_energy_reports\Daily_Reports"
# os.makedirs(REPORTS_DIR, exist_ok=True)

# # ---------- TABLE TO TEMPLATE MAPPING ----------
# table_mapping = {
#     'EnrgyDta1': {
#         'db_table': 'table1',
#         'template': r"C:\sql_energy_reports\ACDB MFM.xlsx",
#         'display_name': 'ACDB MFM'
#     },
#     'EnrgyDta2': {
#         'db_table': 'table2',
#         'template': r"C:\sql_energy_reports\INVERTER ROOM-1 MFM.xlsx",
#         'display_name': 'ICR-1 MFM'
#     },
#     'EnrgyDta3': {
#         'db_table': 'table3',
#         'template': r"C:\sql_energy_reports\INVERTER ROOM-2 MFM.xlsx",
#         'display_name': 'ICR-2 MFM'
#     },
#     'EnrgyDta4': {
#         'db_table': 'table4',
#         'template': r"C:\sql_energy_reports\INVERTER ROOM-3 MFM.xlsx",
#         'display_name': 'ICR-3 MFM'
#     },
#     'EnrgyDta5': {
#         'db_table': 'table5',
#         'template': r"C:\sql_energy_reports\OUTGOING PANEL MFM.xlsx",
#         'display_name': 'MCR MFM OUT'
#     },
#     'EnrgyDta6': {
#         'db_table': 'table6',
#         'template': r"C:\sql_energy_reports\DAILY GENERATION.xlsx",
#         'display_name': 'Daily Generate Report'
#     },
#     'EnrgyDta7': {
#         'db_table': 'table7',
#         'template': r"C:\sql_energy_reports\INVERTER DATA ICR-1.xlsx",
#         'display_name': 'INVERTER -1'
#     },
#     'EnrgyDta8': {
#         'db_table': 'INV_2',
#         'template': r"C:\sql_energy_reports\INVERTER DATA ICR-2.xlsx",
#         'display_name': 'INVERTER -2'
#     },
#     'EnrgyDta9': {
#         'db_table': 'INV_3',
#         'template': r"C:\sql_energy_reports\INVERTER DATA ICR-3.xlsx",
#         'display_name': 'INVERTER -3'
#     },
#     'EnrgyDta10': {
#         'db_table': 'INV_4',
#         'template': r"C:\sql_energy_reports\INVERTER DATA ICR-4.xlsx",
#         'display_name': 'INVERTER -4'
#     },
#     'EnrgyDta11': {
#         'db_table': 'INV_5',
#         'template': r"C:\sql_energy_reports\INVERTER DATA ICR-5.xlsx",
#         'display_name': 'INVERTER -5'
#     },
#     'EnrgyDta12': {
#         'db_table': 'INV_6',
#         'template': r"C:\sql_energy_reports\INVERTER DATA ICR-6.xlsx",
#         'display_name': 'INVERTER -6'
#     },
#     'EnrgyDta13': {
#         'db_table': 'INV_7',
#         'template': r"C:\sql_energy_reports\INVERTER DATA ICR-7.xlsx",
#         'display_name': 'INVERTER -7'
#     },
#     'EnrgyDta14': {
#         'db_table': 'INV_8',
#         'template': r"C:\sql_energy_reports\INVERTER DATA ICR-8.xlsx",
#         'display_name': 'INVERTER -8'
#     },
#     'EnrgyDta15': {
#         'db_table': 'INV_9',
#         'template': r"C:\sql_energy_reports\INVERTER DATA ICR-9.xlsx",
#         'display_name': 'INVERTER -9'
#     },
#     'EnrgyDta16': {
#         'db_table': 'INV_10',
#         'template': r"C:\sql_energy_reports\INVERTER DATA ICR-10.xlsx",
#         'display_name': 'INVERTER -10'
#     },
#     'EnrgyDta17': {
#         'db_table': 'INV_11',
#         'template': r"C:\sql_energy_reports\INVERTER DATA ICR-11.xlsx",
#         'display_name': 'INVERTER -11'
#     },
#     'EnrgyDta18': {
#         'db_table': 'INV_12',
#         'template': r"C:\sql_energy_reports\INVERTER DATA ICR-12.xlsx",
#         'display_name': 'INVERTER -12'
#     },
#     'EnrgyDta19': {
#         'db_table': 'table8',
#         'template': r"C:\sql_energy_reports\WEATHER.xlsx",
#         'display_name': 'Weather Report'
#     },
#     'SCB1': {
#         'db_table': 'SCB1',
#         'template': r"C:\sql_energy_reports\INVERTER SCB ICR-1.xlsx",
#         'display_name': 'SCB-1'
#     },
#     'SCB2': {
#         'db_table': 'SCB2',
#         'template': r"C:\sql_energy_reports\INVERTER SCB ICR-2.xlsx",
#         'display_name': 'SCB-2'
#     },
#     'SCB3': {
#         'db_table': 'SCB3',
#         'template': r"C:\sql_energy_reports\INVERTER SCB ICR-3.xlsx",
#         'display_name': 'SCB-3'
#     },
#     'SCB4': {
#         'db_table': 'SCB4',
#         'template': r"C:\sql_energy_reports\INVERTER ICR-4 SCB4.xlsx",
#         'display_name': 'SCB-4'
#     },
#     'SCB5': {
#         'db_table': 'SCB5',
#         'template': r"C:\sql_energy_reports\INVERTER ICR-2 SCB5.xlsx",
#         'display_name': 'SCB-5'
#     },
#     'SCB6': {
#         'db_table': 'SCB6',
#         'template': r"C:\sql_energy_reports\INVERTER ICR-2 SCB6.xlsx",
#         'display_name': 'SCB-6'
#     },
#     'SCB7': {
#         'db_table': 'SCB7',
#         'template': r"C:\sql_energy_reports\INVERTER ICR-1 SCB7.xlsx",
#         'display_name': 'SCB-7'
#     },
#     'SCB8': {
#         'db_table': 'SCB8',
#         'template': r"C:\sql_energy_reports\INVERTER ICR-2 SCB8.xlsx",
#         'display_name': 'SCB-8'
#     },
#     'SCB9': {
#         'db_table': 'SCB9',
#         'template': r"C:\sql_energy_reports\INVERTER ICR-1 SCB9.xlsx",
#         'display_name': 'SCB-9'
#     },
#     'SCB10': {
#         'db_table': 'SCB10',
#         'template': r"C:\sql_energy_reports\INVERTER ICR-10 SCB10.xlsx",
#         'display_name': 'SCB-10'
#     },
#     'SCB11': {
#         'db_table': 'SCB11',
#         'template': r"C:\sql_energy_reports\INVERTER ICR-3 SCB11.xlsx",
#         'display_name': 'SCB-11'
#     },
#     'SCB12': {
#         'db_table': 'SCB12',
#         'template': r"C:\sql_energy_reports\INVERTER SCB ICR-12.xlsx",
#         'display_name': 'SCB-12'
#     },
#     'EnrgyDta20': {
#         'db_table': 'TOT',
#         'template': r"C:\sql_energy_reports\OG EXPORT PR&CUF.xlsx",
#         'display_name': 'Total Report'
#     },
#     'EnrgyDta21': {
#         'db_table': 'demo',
#         'template': r"C:\sql_energy_reports\ICR1_WEATHER.xlsx",
#         'display_name': 'Weather Report 1'
#     },
#     'SY_CRP_Data': {
#         'db_table': 'SY_CRP_Data',
#         'template': r"C:\sql_energy_reports\SY_CRP_Data.xlsx",
#         'display_name': 'SY CRP Data Report'
#     }
# }

# # ---------- DB CONNECTION ----------
# def connect_db():
#     conn_str = (
#         f"DRIVER={db_config['driver']};"
#         f"SERVER={db_config['server']};"
#         f"DATABASE={db_config['database']};"
#         f"UID={db_config['username']};"
#         f"PWD={db_config['password']}"
#     )
#     try:
#         conn = pyodbc.connect(conn_str, timeout=5)
#         logging.debug("Database connection established successfully")
#         return conn
#     except pyodbc.Error as e:
#         logging.error(f"Database connection failed: {str(e)}")
#         raise Exception(f"Database connection failed: {str(e)}")

# # ---------- VALIDATE TABLE COLUMNS ----------
# def validate_columns(cursor, table_name, expected_columns):
#     try:
#         cursor.execute(f"SELECT COLUMN_NAME FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = ?", (table_name,))
#         db_columns = [row[0] for row in cursor.fetchall()]
#         missing_columns = [col for col in expected_columns if col not in db_columns]
#         if missing_columns:
#             logging.warning(f"Columns missing in {table_name}: {missing_columns}")
#             return False, missing_columns
#         logging.debug(f"All expected columns found in {table_name}: {db_columns}")
#         return True, []
#     except pyodbc.Error as e:
#         logging.error(f"Error validating columns for {table_name}: {str(e)}")
#         return False, []

# # ---------- GENERATE REPORTS ----------
# def generate_reports(selected_tables, start_date, end_date):
#     files = []
#     errors = []
#     try:
#         start_datetime = datetime.strptime(start_date, '%Y-%m-%d')
#         end_datetime = datetime.strptime(end_date, '%Y-%m-%d').replace(hour=23, minute=59, second=59)

#         if start_datetime > end_datetime:
#             logging.warning("Invalid date range: start date after end date")
#             return files, ["Start date must be before end date"]

#         conn = connect_db()
#         cursor = conn.cursor()

#         for selected_table in selected_tables:
#             if selected_table in table_mapping:
#                 mapping = table_mapping[selected_table]
#                 db_table = mapping['db_table']
#                 template_path = mapping['template']
#                 display_name = mapping['display_name']

#                 # Check if template file exists
#                 if not os.path.exists(template_path):
#                     logging.error(f"Template file not found: {template_path}")
#                     files.append((display_name, None))
#                     errors.append(f"Template file not found for {display_name}: {template_path}")
#                     continue

#                 # Get tag mapping
#                 logging.debug(f"Fetching tag mapping for {db_table}")
#                 tags = tag_map.get(db_table, [])
#                 if not tags:
#                     logging.error(f"No tag mapping found for {db_table}")
#                     files.append((display_name, None))
#                     errors.append(f"No tag mapping found for {display_name}")
#                     continue

#                 columns = ['timestamp'] + [tag[0] for tag in tags]
#                 logging.debug(f"Query columns for {db_table}: {columns}")

#                 # Validate columns exist in DB
#                 valid, missing_columns = validate_columns(cursor, db_table, [tag[0] for tag in tags])
#                 if not valid:
#                     logging.error(f"Missing columns in {db_table}: {missing_columns}")
#                     files.append((display_name, None))
#                     errors.append(f"Missing columns in {display_name}: {missing_columns}")
#                     continue

#                 query_columns = ', '.join(columns)

#                 # First try query with 5-minute interval
#                 query = f"""
#                     SELECT {query_columns}
#                     FROM {db_table}
#                     WHERE timestamp BETWEEN ? AND ?
#                     AND DATEPART(minute, timestamp) % 5 = 0
#                     ORDER BY timestamp
#                 """
#                 logging.debug(f"Executing query with 5-minute filter: {query} with dates {start_datetime}, {end_datetime}")

#                 try:
#                     cursor.execute(query, (start_datetime, end_datetime))
#                     data = cursor.fetchall()
#                     logging.debug(f"Retrieved {len(data)} rows for {db_table} with 5-minute filter")
#                 except pyodbc.Error as e:
#                     logging.error(f"Query failed for {selected_table}: {str(e)}")
#                     files.append((display_name, None))
#                     errors.append(f"Query failed for {display_name}: {str(e)}")
#                     continue

#                 # If no data, try without 5-minute filter
#                 if not data:
#                     logging.warning(f"No data found with 5-minute filter for {db_table}. Trying without filter.")
#                     query = f"""
#                         SELECT {query_columns}
#                         FROM {db_table}
#                         WHERE timestamp BETWEEN ? AND ?
#                         ORDER BY timestamp
#                     """
#                     logging.debug(f"Executing query without 5-minute filter: {query} with dates {start_datetime}, {end_datetime}")
#                     try:
#                         cursor.execute(query, (start_datetime, end_datetime))
#                         data = cursor.fetchall()
#                         logging.debug(f"Retrieved {len(data)} rows for {db_table} without 5-minute filter")
#                     except pyodbc.Error as e:
#                         logging.error(f"Query failed for {selected_table} without 5-minute filter: {str(e)}")
#                         files.append((display_name, None))
#                         errors.append(f"Query failed for {display_name} without 5-minute filter: {str(e)}")
#                         continue

#                 if not data:
#                     logging.warning(f"No data found for {db_table} between {start_date} and {end_date}")
#                     files.append((display_name, None))
#                     errors.append(f"No data found for {display_name} between {start_date} and {end_date}")
#                     continue

#                 # Load template
#                 try:
#                     wb = openpyxl.load_workbook(template_path)
#                     ws = wb.active
#                     logging.debug(f"Loaded template {template_path}")
#                 except Exception as e:
#                     logging.error(f"Failed to load template {template_path}: {str(e)}")
#                     files.append((display_name, None))
#                     errors.append(f"Failed to load template for {display_name}: {str(e)}")
#                     continue

#                 # Determine columns for start and end dates based on table
#                 if selected_table == 'EnrgyDta1':
#                     start_text_cols = [12, 13]
#                     start_date_cols = [13, 14]
#                     end_text_cols = [15, 16]
#                     end_date_cols = [16, 17]
#                 else:
#                     start_text_cols = []
#                     start_date_cols = [5]
#                     end_text_cols = []
#                     end_date_cols = [8]

#                 # Unmerge cells for text and date columns if merged
#                 for col in start_text_cols + start_date_cols + end_text_cols + end_date_cols:
#                     cell_coord = ws.cell(row=3, column=col).coordinate
#                     for merged_range in list(ws.merged_cells.ranges):
#                         if cell_coord in merged_range:
#                             try:
#                                 ws.unmerge_cells(str(merged_range))
#                                 logging.debug(f"Unmerged cells for {cell_coord}")
#                             except Exception as e:
#                                 logging.error(f"Error unmerging cells for {cell_coord}: {str(e)}")
#                                 continue

#                 # Write text and dates in row 3
#                 if selected_table == 'EnrgyDta1':
#                     for col in start_text_cols:
#                         ws.cell(row=3, column=col).value = "Start Date"
#                     for col in start_date_cols:
#                         ws.cell(row=3, column=col).value = start_datetime.date()
#                     for col in end_text_cols:
#                         ws.cell(row=3, column=col).value = "End Date"
#                     for col in end_date_cols:
#                         ws.cell(row=3, column=col).value = end_datetime.date()
#                 else:
#                     for col in start_date_cols:
#                         ws.cell(row=3, column=col).value = start_datetime.date()
#                     for col in end_date_cols:
#                         ws.cell(row=3, column=col).value = end_datetime.date()

#                 # Fill data, checking for merged cells
#                 row = 5
#                 for record in data:
#                     cell = ws.cell(row=row, column=1)
#                     if cell.coordinate not in ws.merged_cells:
#                         cell.value = record[0]
#                     else:
#                         for merged_range in ws.merged_cells.ranges:
#                             if cell.coordinate in merged_range:
#                                 ws.cell(row=merged_range.min_row, column=merged_range.min_col).value = record[0]
#                                 break

#                     for tag, col_index in tags:
#                         tag_index = columns.index(tag)
#                         cell = ws.cell(row=row, column=col_index)
#                         if cell.coordinate not in ws.merged_cells:
#                             cell.value = record[tag_index]
#                         else:
#                             for merged_range in ws.merged_cells.ranges:
#                                 if cell.coordinate in merged_range:
#                                     ws.cell(row=merged_range.min_row, column=merged_range.min_col).value = record[tag_index]
#                                     break
#                     row += 1

#                 # Save file
#                 filename = f"{display_name.replace(' ', '_')}_{start_date}_to_{end_date}.xlsx"
#                 filepath = os.path.join(REPORTS_DIR, filename)
#                 try:
#                     wb.save(filepath)
#                     logging.debug(f"Saved report to {filepath}")
#                     files.append((display_name, filename))
#                 except Exception as e:
#                     logging.error(f"Failed to save report for {selected_table}: {str(e)}")
#                     files.append((display_name, None))
#                     errors.append(f"Failed to save report for {display_name}: {str(e)}")
#                     continue
#             else:
#                 logging.warning(f"Table {selected_table} not supported")
#                 files.append((selected_table, None))
#                 errors.append(f"Table {selected_table} not supported")

#         conn.close()
#         logging.debug("Database connection closed")
#         return files, errors

#     except Exception as e:
#         logging.error(f"Error generating report: {str(e)}")
#         if 'conn' in locals():
#             conn.close()
#             logging.debug("Database connection closed after error")
#         return files, [str(e)]

# # ---------- MAIN ROUTE ----------
# @app.route('/', methods=['GET', 'POST'])
# def index():
#     if request.method == 'POST':
#         # Collect all selected tables
#         selected_tables = (
#             request.form.getlist('tables') +
#             request.form.getlist('scb_tables') +
#             request.form.getlist('inverter_tables') +
#             request.form.getlist('weather_tables')
#         )
#         start_date = request.form.get('start_date')
#         end_date = request.form.get('end_date')

#         # Log form data for debugging
#         logging.debug(f"Received form data: tables={request.form.getlist('tables')}, "
#                      f"scb_tables={request.form.getlist('scb_tables')}, "
#                      f"inverter_tables={request.form.getlist('inverter_tables')}, "
#                      f"weather_tables={request.form.getlist('weather_tables')}, "
#                      f"start_date={start_date}, end_date={end_date}")
#         logging.debug(f"Selected tables: {selected_tables}")

#         if not selected_tables or not start_date or not end_date:
#             logging.warning("Missing required form inputs")
#             return jsonify({
#                 'status': 'error',
#                 'message': 'Please select at least one table and provide both start and end dates.',
#                 'files': []
#             }), 400

#         # Generate reports
#         files, errors = generate_reports(selected_tables, start_date, end_date)

#         # Create zip file
#         zip_buffer = io.BytesIO()
#         with zipfile.ZipFile(zip_buffer, 'w', zipfile.ZIP_DEFLATED) as zip_file:
#             for display_name, filename in files:
#                 if filename:
#                     filepath = os.path.join(REPORTS_DIR, filename)
#                     zip_file.write(filepath, filename)

#         zip_buffer.seek(0)

#         # Prepare response
#         file_list = [display_name for display_name, filename in files if filename]
#         if not file_list:
#             logging.warning("No reports generated successfully")
#             return jsonify({
#                 'status': 'error',
#                 'message': 'No reports generated successfully' + (f": {', '.join(errors)}" if errors else ''),
#                 'files': []
#             }), 500

#         logging.info(f"Generated zip file with {len(file_list)} reports")
#         return send_file(
#             zip_buffer,
#             mimetype='application/zip',
#             as_attachment=True,
#             download_name=f"reports_{start_date}_to_{end_date}.zip"
#         )

#     return render_template('index.html')

# # ---------- MAIN ----------
# if __name__ == '__main__':
#     app.run(host='0.0.0.0', port=5000, debug=True) 







from flask import Flask, render_template, request, jsonify, send_file
from datetime import datetime
import pyodbc
import openpyxl
import os
import logging
import zipfile
import io
from tag_map import tag_map

# Configure logging
logging.basicConfig(level=logging.DEBUG, format='%(asctime)s - %(levelname)s - %(message)s')

app = Flask(__name__)
app.secret_key = 'your_secret_key'

# ---------- DB CONFIG ----------
db_config = {
    'server': r'Administrator\SQLEXPRESS',
    'database': 'plc_data_update',
    'username': 'sa',
    'password': 'Admin@123#',
    'driver': '{ODBC Driver 17 for SQL Server}'
}

# ---------- REPORTS FOLDER ----------
REPORTS_DIR = r"C:\sql_energy_reports\Daily_Reports"
os.makedirs(REPORTS_DIR, exist_ok=True)

# ---------- TABLE TO TEMPLATE MAPPING ----------
table_mapping = {
    'EnrgyDta1': {
        'db_table': 'table1',
        'template': r"C:\sql_energy_reports\ACDB MFM.xlsx",
        'display_name': 'ACDB MFM'
    },
    'EnrgyDta2': {
        'db_table': 'table2',
        'template': r"C:\sql_energy_reports\INVERTER ROOM-1 MFM.xlsx",
        'display_name': 'ICR-1 MFM'
    },
    'EnrgyDta3': {
        'db_table': 'table3',
        'template': r"C:\sql_energy_reports\INVERTER ROOM-2 MFM.xlsx",
        'display_name': 'ICR-2 MFM'
    },
    'EnrgyDta4': {
        'db_table': 'table4',
        'template': r"C:\sql_energy_reports\INVERTER ROOM-3 MFM.xlsx",
        'display_name': 'ICR-3 MFM'
    },
    'EnrgyDta5': {
        'db_table': 'table5',
        'template': r"C:\sql_energy_reports\OUTGOING PANEL MFM.xlsx",
        'display_name': 'MCR MFM OUT'
    },
    'EnrgyDta6': {
        'db_table': 'table6',
        'template': r"C:\sql_energy_reports\DAILY GENERATION.xlsx",
        'display_name': 'Daily Generate Report'
    },
    'EnrgyDta7': {
        'db_table': 'table7',
        'template': r"C:\sql_energy_reports\INVERTER DATA ICR-1.xlsx",
        'display_name': 'INVERTER -1'
    },
    'EnrgyDta8': {
        'db_table': 'INV_2',
        'template': r"C:\sql_energy_reports\INVERTER DATA ICR-2.xlsx",
        'display_name': 'INVERTER -2'
    },
    'EnrgyDta9': {
        'db_table': 'INV_3',
        'template': r"C:\sql_energy_reports\INVERTER DATA ICR-3.xlsx",
        'display_name': 'INVERTER -3'
    },
    'EnrgyDta10': {
        'db_table': 'INV_4',
        'template': r"C:\sql_energy_reports\INVERTER DATA ICR-4.xlsx",
        'display_name': 'INVERTER -4'
    },
    'EnrgyDta11': {
        'db_table': 'INV_5',
        'template': r"C:\sql_energy_reports\INVERTER DATA ICR-5.xlsx",
        'display_name': 'INVERTER -5'
    },
    'EnrgyDta12': {
        'db_table': 'INV_6',
        'template': r"C:\sql_energy_reports\INVERTER DATA ICR-6.xlsx",
        'display_name': 'INVERTER -6'
    },
    'EnrgyDta13': {
        'db_table': 'INV_7',
        'template': r"C:\sql_energy_reports\INVERTER DATA ICR-7.xlsx",
        'display_name': 'INVERTER -7'
    },
    'EnrgyDta14': {
        'db_table': 'INV_8',
        'template': r"C:\sql_energy_reports\INVERTER DATA ICR-8.xlsx",
        'display_name': 'INVERTER -8'
    },
    'EnrgyDta15': {
        'db_table': 'INV_9',
        'template': r"C:\sql_energy_reports\INVERTER DATA ICR-9.xlsx",
        'display_name': 'INVERTER -9'
    },
    'EnrgyDta16': {
        'db_table': 'INV_10',
        'template': r"C:\sql_energy_reports\INVERTER DATA ICR-10.xlsx",
        'display_name': 'INVERTER -10'
    },
    'EnrgyDta17': {
        'db_table': 'INV_11',
        'template': r"C:\sql_energy_reports\INVERTER DATA ICR-11.xlsx",
        'display_name': 'INVERTER -11'
    },
    'EnrgyDta18': {
        'db_table': 'INV_12',
        'template': r"C:\sql_energy_reports\INVERTER DATA ICR-12.xlsx",
        'display_name': 'INVERTER -12'
    },
    'EnrgyDta19': {
        'db_table': 'table8',
        'template': r"C:\sql_energy_reports\WEATHER.xlsx",
        'display_name': 'Weather Report'
    },
    'SCB1': {
        'db_table': 'SCB1',
        'template': r"C:\sql_energy_reports\INVERTER SCB ICR-1.xlsx",
        'display_name': 'SCB-1'
    },
    'SCB2': {
        'db_table': 'SCB2',
        'template': r"C:\sql_energy_reports\INVERTER SCB ICR-2.xlsx",
        'display_name': 'SCB-2'
    },
    'SCB3': {
        'db_table': 'SCB3',
        'template': r"C:\sql_energy_reports\INVERTER SCB ICR-3.xlsx",
        'display_name': 'SCB-3'
    },
    'SCB4': {
        'db_table': 'SCB4',
        'template': r"C:\sql_energy_reports\INVERTER ICR-4 SCB4.xlsx",
        'display_name': 'SCB-4'
    },
    'SCB5': {
        'db_table': 'SCB5',
        'template': r"C:\sql_energy_reports\INVERTER ICR-2 SCB5.xlsx",
        'display_name': 'SCB-5'
    },
    'SCB6': {
        'db_table': 'SCB6',
        'template': r"C:\sql_energy_reports\INVERTER ICR-2 SCB6.xlsx",
        'display_name': 'SCB-6'
    },
    'SCB7': {
        'db_table': 'SCB7',
        'template': r"C:\sql_energy_reports\INVERTER ICR-1 SCB7.xlsx",
        'display_name': 'SCB-7'
    },
    'SCB8': {
        'db_table': 'SCB8',
        'template': r"C:\sql_energy_reports\INVERTER ICR-2 SCB8.xlsx",
        'display_name': 'SCB-8'
    },
    'SCB9': {
        'db_table': 'SCB9',
        'template': r"C:\sql_energy_reports\INVERTER ICR-1 SCB9.xlsx",
        'display_name': 'SCB-9'
    },
    'SCB10': {
        'db_table': 'SCB10',
        'template': r"C:\sql_energy_reports\INVERTER ICR-10 SCB10.xlsx",
        'display_name': 'SCB-10'
    },
    'SCB11': {
        'db_table': 'SCB11',
        'template': r"C:\sql_energy_reports\INVERTER ICR-3 SCB11.xlsx",
        'display_name': 'SCB-11'
    },
    'SCB12': {
        'db_table': 'SCB12',
        'template': r"C:\sql_energy_reports\INVERTER SCB ICR-12.xlsx",
        'display_name': 'SCB-12'
    },
    'EnrgyDta20': {
        'db_table': 'TOT',
        'template': r"C:\sql_energy_reports\OG EXPORT PR&CUF.xlsx",
        'display_name': 'Total Report'
    },
    'SY_CRP_Data': {
        'db_table': 'SY_CRP_Data',
        'template': r"C:\sql_energy_reports\SWYARD_110KV.xlsx",
        'display_name': 'Switchyard 110kV'
    },
    'EnrgyDta21': {
        'db_table': 'demo',
        'template': r"C:\sql_energy_reports\WEATHER.xlsx",
        'display_name': 'Weather Report 1'
    }
}

# ---------- DB CONNECTION ----------
def connect_db():
    conn_str = (
        f"DRIVER={db_config['driver']};"
        f"SERVER={db_config['server']};"
        f"DATABASE={db_config['database']};"
        f"UID={db_config['username']};"
        f"PWD={db_config['password']}"
    )
    try:
        conn = pyodbc.connect(conn_str, timeout=5)
        logging.debug("Database connection established successfully")
        return conn
    except pyodbc.Error as e:
        logging.error(f"Database connection failed: {str(e)}")
        raise Exception(f"Database connection failed: {str(e)}")

# ---------- VALIDATE TABLE COLUMNS ----------
def validate_columns(cursor, table_name, expected_columns):
    try:
        cursor.execute(f"SELECT COLUMN_NAME FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = ?", (table_name,))
        db_columns = [row[0] for row in cursor.fetchall()]
        missing_columns = [col for col in expected_columns if col not in db_columns]
        if missing_columns:
            logging.warning(f"Columns missing in {table_name}: {missing_columns}")
            return False, missing_columns
        logging.debug(f"All expected columns found in {table_name}: {expected_columns}")
        return True, []
    except pyodbc.Error as e:
        logging.error(f"Error validating columns for {table_name}: {str(e)}")
        return False, []

# ---------- GENERATE REPORTS ----------
def generate_reports(selected_tables, start_date, end_date):
    files = []
    errors = []
    try:
        start_datetime = datetime.strptime(start_date, '%Y-%m-%d')
        end_datetime = datetime.strptime(end_date, '%Y-%m-%d').replace(hour=23, minute=59, second=59)

        if start_datetime > end_datetime:
            logging.warning("Invalid date range: start date after end date")
            return files, ["Start date must be before end date"]

        conn = connect_db()
        cursor = conn.cursor()

        for selected_table in selected_tables:
            if selected_table in table_mapping:
                mapping = table_mapping[selected_table]
                db_table = mapping['db_table']
                template_path = mapping['template']
                display_name = mapping['display_name']

                # Check if template file exists
                if not os.path.exists(template_path):
                    logging.error(f"Template file not found: {template_path}")
                    files.append((display_name, None))
                    errors.append(f"Template file not found for {display_name}: {template_path}")
                    continue

                # Get tag mapping
                logging.debug(f"Fetching tag mapping for {db_table}")
                tags = tag_map.get(db_table, [])
                if not tags:
                    logging.error(f"No tag mapping found for {db_table}")
                    files.append((display_name, None))
                    errors.append(f"No tag mapping found for {display_name}")
                    continue

                columns = ['timestamp'] + [tag[0] for tag in tags]
                logging.debug(f"Query columns for {db_table}: {columns}")

                # Validate columns exist in DB
                valid, missing_columns = validate_columns(cursor, db_table, [tag[0] for tag in tags])
                if not valid:
                    logging.error(f"Missing columns in {db_table}: {missing_columns}")
                    files.append((display_name, None))
                    errors.append(f"Missing columns in {display_name}: {missing_columns}")
                    continue

                query_columns = ', '.join(columns)

                # First try query with 5-minute interval
                query = f"""
                    SELECT {query_columns}
                    FROM {db_table}
                    WHERE timestamp BETWEEN ? AND ?
                    AND DATEPART(minute, timestamp) % 5 = 0
                    ORDER BY timestamp
                """
                logging.debug(f"Executing query with 5-minute filter: {query} with dates {start_datetime}, {end_datetime}")

                try:
                    cursor.execute(query, (start_datetime, end_datetime))
                    data = cursor.fetchall()
                    logging.debug(f"Retrieved {len(data)} rows for {db_table} with 5-minute filter")
                except pyodbc.Error as e:
                    logging.error(f"Query failed for {selected_table}: {str(e)}")
                    files.append((display_name, None))
                    errors.append(f"Query failed for {display_name}: {str(e)}")
                    continue

                # If no data, try without 5-minute filter
                if not data:
                    logging.warning(f"No data found with 5-minute filter for {db_table}. Trying without filter.")
                    query = f"""
                        SELECT {query_columns}
                        FROM {db_table}
                        WHERE timestamp BETWEEN ? AND ?
                        ORDER BY timestamp
                    """
                    logging.debug(f"Executing query without 5-minute filter: {query} with dates {start_datetime}, {end_datetime}")
                    try:
                        cursor.execute(query, (start_datetime, end_datetime))
                        data = cursor.fetchall()
                        logging.debug(f"Retrieved {len(data)} rows for {db_table} without 5-minute filter")
                    except pyodbc.Error as e:
                        logging.error(f"Query failed for {selected_table} without 5-minute filter: {str(e)}")
                        files.append((display_name, None))
                        errors.append(f"Query failed for {display_name} without 5-minute filter: {str(e)}")
                        continue

                if not data:
                    logging.warning(f"No data found for {db_table} between {start_date} and {end_date}")
                    files.append((display_name, None))
                    errors.append(f"No data found for {display_name} between {start_date} and {end_date}")
                    continue

                # Load template
                try:
                    wb = openpyxl.load_workbook(template_path)
                    ws = wb.active
                    logging.debug(f"Loaded template {template_path}")
                except Exception as e:
                    logging.error(f"Failed to load template {template_path}: {str(e)}")
                    files.append((display_name, None))
                    errors.append(f"Failed to load template for {display_name}: {str(e)}")
                    continue

                # Determine columns for start and end dates based on table
                if selected_table == 'EnrgyDta1':
                    start_text_cols = [12, 13]
                    start_date_cols = [13, 14]
                    end_text_cols = [15, 16]
                    end_date_cols = [16, 17]
                else:
                    start_text_cols = []
                    start_date_cols = [5]
                    end_text_cols = []
                    end_date_cols = [8]

                # Unmerge cells for text and date columns if merged
                for col in start_text_cols + start_date_cols + end_text_cols + end_date_cols:
                    cell_coord = ws.cell(row=3, column=col).coordinate
                    for merged_range in list(ws.merged_cells.ranges):
                        if cell_coord in merged_range:
                            try:
                                ws.unmerge_cells(str(merged_range))
                                logging.debug(f"Unmerged cells for {cell_coord}")
                            except Exception as e:
                                logging.error(f"Error unmerging cells for {cell_coord}: {str(e)}")
                                continue

                # Write text and dates in row 3
                if selected_table == 'EnrgyDta1':
                    for col in start_text_cols:
                        ws.cell(row=3, column=col).value = "Start Date"
                    for col in start_date_cols:
                        ws.cell(row=3, column=col).value = start_datetime.date()
                    for col in end_text_cols:
                        ws.cell(row=3, column=col).value = "End Date"
                    for col in end_date_cols:
                        ws.cell(row=3, column=col).value = end_datetime.date()
                else:
                    for col in start_date_cols:
                        ws.cell(row=3, column=col).value = start_datetime.date()
                    for col in end_date_cols:
                        ws.cell(row=3, column=col).value = end_datetime.date()

                # Fill data, checking for merged cells
                row = 5
                for record in data:
                    cell = ws.cell(row=row, column=1)
                    if cell.coordinate not in ws.merged_cells:
                        cell.value = record[0]
                    else:
                        for merged_range in ws.merged_cells.ranges:
                            if cell.coordinate in merged_range:
                                ws.cell(row=merged_range.min_row, column=merged_range.min_col).value = record[0]
                                break

                    for tag, col_index in tags:
                        tag_index = columns.index(tag)
                        cell = ws.cell(row=row, column=col_index)
                        if cell.coordinate not in ws.merged_cells:
                            cell.value = record[tag_index]
                        else:
                            for merged_range in ws.merged_cells.ranges:
                                if cell.coordinate in merged_range:
                                    ws.cell(row=merged_range.min_row, column=merged_range.min_col).value = record[tag_index]
                                    break
                    row += 1

                # Save file
                filename = f"{display_name.replace(' ', '_')}_{start_date}_to_{end_date}.xlsx"
                filepath = os.path.join(REPORTS_DIR, filename)
                try:
                    wb.save(filepath)
                    logging.debug(f"Saved report to {filepath}")
                    files.append((display_name, filename))
                except Exception as e:
                    logging.error(f"Failed to save report for {selected_table}: {str(e)}")
                    files.append((display_name, None))
                    errors.append(f"Failed to save report for {display_name}: {str(e)}")
                    continue
            else:
                logging.warning(f"Table {selected_table} not supported")
                files.append((selected_table, None))
                errors.append(f"Table {selected_table} not supported")

        conn.close()
        logging.debug("Database connection closed")
        return files, errors

    except Exception as e:
        logging.error(f"Error generating report: {str(e)}")
        if 'conn' in locals():
            conn.close()
            logging.debug("Database connection closed after error")
        return files, [str(e)]

# ---------- MAIN ROUTE ----------
@app.route('/', methods=['GET', 'POST'])
def index():
    if request.method == 'POST':
        # Collect all selected tables
        selected_tables = (
            request.form.getlist('tables') +
            request.form.getlist('scb_tables') +
            request.form.getlist('inverter_tables') +
            request.form.getlist('weather_tables')
        )
        start_date = request.form.get('start_date')
        end_date = request.form.get('end_date')

        # Log form data for debugging
        logging.debug(f"Received form data: tables={request.form.getlist('tables')}, "
                     f"scb_tables={request.form.getlist('scb_tables')}, "
                     f"inverter_tables={request.form.getlist('inverter_tables')}, "
                     f"weather_tables={request.form.getlist('weather_tables')}, "
                     f"start_date={start_date}, end_date={end_date}")
        logging.debug(f"Selected tables: {selected_tables}")

        if not selected_tables or not start_date or not end_date:
            logging.warning("Missing required form inputs")
            return jsonify({
                'status': 'error',
                'message': 'Please select at least one table and provide both start and end dates.',
                'files': []
            }), 400

        # Validate selected tables
        invalid_tables = [table for table in selected_tables if table not in table_mapping]
        if invalid_tables:
            logging.warning(f"Invalid tables selected: {invalid_tables}")
            return jsonify({
                'status': 'error',
                'message': f"Invalid tables selected: {', '.join(invalid_tables)}",
                'files': []
            }), 400

        # Generate reports
        files, errors = generate_reports(selected_tables, start_date, end_date)

        # Create zip file
        zip_buffer = io.BytesIO()
        with zipfile.ZipFile(zip_buffer, 'w', zipfile.ZIP_DEFLATED) as zip_file:
            for display_name, filename in files:
                if filename:
                    filepath = os.path.join(REPORTS_DIR, filename)
                    zip_file.write(filepath, filename)

        zip_buffer.seek(0)

        # Prepare response
        file_list = [display_name for display_name, filename in files if filename]
        if not file_list:
            logging.warning("No reports generated successfully")
            return jsonify({
                'status': 'error',
                'message': 'No reports generated successfully' + (f": {', '.join(errors)}" if errors else ''),
                'files': []
            }), 500

        logging.info(f"Generated zip file with {len(file_list)} reports")
        return send_file(
            zip_buffer,
            mimetype='application/zip',
            as_attachment=True,
            download_name=f"reports_{start_date}_to_{end_date}.zip"
        )

    return render_template('index.html')

# ---------- MAIN ----------
if __name__ == '__main__':
    app.run(host='0.0.0.0', port=5000, debug=True)