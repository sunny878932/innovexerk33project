import os
import logging
import time
from datetime import datetime, timedelta
from apscheduler.schedulers.background import BackgroundScheduler
from app import generate_reports, table_mapping, REPORTS_DIR  # Flask se import reuse karenge

# ---------- LOGGING ----------
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s')

# ---------- DAILY REPORT GENERATOR ----------
def generate_daily_reports():
    try:
        now = datetime.now()
        end_datetime = now.replace(hour=7, minute=0, second=0, microsecond=0)
        start_datetime = end_datetime - timedelta(days=1)
        start_date = start_datetime.strftime('%Y-%m-%d')
        end_date = end_datetime.strftime('%Y-%m-%d')

        logging.info(f"Starting daily report generation for {start_date} 07:00:00 to {end_date} 07:00:00")

        # All tables ko select karo
        selected_tables = list(table_mapping.keys())

        # Reports generate karo
        files, errors = generate_reports(selected_tables, start_date, end_date)

        if files:
            logging.info(f"Generated {len([f for d, f in files if f])} reports successfully")
        if errors:
            logging.error(f"Errors: {errors}")

    except Exception as e:
        logging.error(f"Error in daily report generation: {str(e)}")

# ---------- SCHEDULER ----------
if __name__ == '__main__':
    scheduler = BackgroundScheduler()
    # Roz subah 7 baje run hoga
    scheduler.add_job(generate_daily_reports, 'cron', hour=7, minute=0)
    scheduler.start()

    logging.info("Daily report scheduler started... Running every day at 7 AM.")

    try:
        while True:
            time.sleep(60)  # Scheduler ko alive rakhne ke liye
    except (KeyboardInterrupt, SystemExit):
        scheduler.shutdown()
        logging.info("Scheduler stopped.")
