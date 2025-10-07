import subprocess

# Run Yelp scraping pipeline
print("🔍 Running Yelp Excel Pipeline...")
subprocess.run(["python", "yelp_excel_pipeline.py"], check=True)

# Run Google Sheets uploader
print("📤 Uploading to Google Sheets...")
subprocess.run(["python", "gdrive_uploader.py"], check=True)

print("✅ All tasks finished.")
