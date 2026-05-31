import os
import shutil
import smtplib
from pathlib import Path
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
from email.mime.base import MIMEBase
from email import encoders
from loguru import logger
from colorama import init, Fore, Style
from dotenv import load_dotenv
import pandas as pd
from io import BytesIO

# Initialize colorama
init(autoreset=True)

# Load environment variables
load_dotenv()

# Configure logging
logger.add("file_organizer.log", rotation="1 week", retention="1 month", level="INFO")

# File categories
CATEGORIES = {
    'Images': ['.jpg', '.jpeg', '.png', '.gif', '.bmp', '.tiff', '.svg', '.webp'],
    'Documents': ['.pdf', '.doc', '.docx', '.txt', '.xls', '.xlsx', '.ppt', '.pptx', '.csv', '.md'],
    'Videos': ['.mp4', '.avi', '.mkv', '.mov', '.wmv', '.flv', '.webm'],
    'Audio': ['.mp3', '.wav', '.flac', '.aac', '.ogg', '.m4a'],
    'Archives': ['.zip', '.rar', '.7z', '.tar', '.gz', '.bz2'],
    'Code': ['.py', '.html', '.css', '.js', '.java', '.cpp', '.c', '.php', '.json', '.xml', '.yml'],
    'Executables': ['.exe', '.msi', '.dmg', '.sh', '.bat', '.app'],
    'Others': []
}

def get_category(extension):
    """Return category based on file extension."""
    for cat, extensions in CATEGORIES.items():
        if extension.lower() in extensions:
            return cat
    return 'Others'

def organize_directory(path: Path) -> dict:
    """Organize files and return a detailed report."""
    if not path.exists():
        logger.error(f"Directory {path} does not exist.")
        print(f"{Fore.RED}X Directory not found: {path}")
        return {"success": 0, "failed": 0, "files": []}

    logger.info(f"Starting organization of {path}")
    print(f"{Fore.CYAN}Organizing: {path}")

    stats = {"success": 0, "failed": 0, "files": []}

    # Collect only top-level files before any moves (avoids iterating mid-operation)
    category_dirs = set(CATEGORIES.keys())
    items = [
        item for item in path.iterdir()
        if item.is_file() and item.name not in category_dirs
    ]

    for item in items:
        # Skip if file was already moved or no longer exists at its original path
        if not item.exists():
            logger.warning(f"Skipping (no longer exists): {item.name}")
            stats["failed"] += 1
            continue

        ext = item.suffix.lower()
        category = get_category(ext)
        target_dir = path / category
        target_dir.mkdir(exist_ok=True)

        target_path = target_dir / item.name
        if target_path.exists():
            name, suffix = item.stem, item.suffix
            counter = 1
            while target_path.exists():
                target_path = target_dir / f"{name}_{counter}{suffix}"
                counter += 1
            logger.info(f"Renamed duplicate: {item.name} -> {target_path.name}")

        try:
            file_size = item.stat().st_size  # Capture size before move
            shutil.move(str(item), str(target_path))
            logger.info(f"Moved: {item.name} -> {category}/")
            print(f"{Fore.YELLOW}-> {item.name}")
            stats["success"] += 1
            stats["files"].append({
                "Filename": item.name,
                "Size (bytes)": file_size,
                "Category": category,
                "Moved To": str(target_path),
                "Status": "Success"
            })
        except Exception as e:
            logger.error(f"Failed to move {item.name}: {e}")
            stats["failed"] += 1
            stats["files"].append({
                "Filename": item.name,
                "Size (bytes)": item.stat().st_size if item.exists() else "N/A",
                "Category": category,
                "Moved To": str(target_path),
                "Status": f"Failed: {e}"
            })

    logger.info(f"Organization complete. Success: {stats['success']}, Failed: {stats['failed']}")
    return stats

def create_excel_report(stats: dict, path: str) -> bytes:
    """Create an Excel report from the stats and return it as bytes."""
    df = pd.DataFrame(stats["files"])
    if df.empty:
        df = pd.DataFrame(columns=["Filename", "Size (bytes)", "Category", "Moved To", "Status"])

    buffer = BytesIO()

    with pd.ExcelWriter(buffer, engine='openpyxl') as writer:
        df.to_excel(writer, sheet_name='Organized Files', index=False)

        summary_data = {
            "Metric": ["Directory", "Total Files Moved", "Files Failed", "Run Date"],
            "Value": [path, stats["success"], stats["failed"], pd.Timestamp.now().strftime("%Y-%m-%d %H:%M:%S")]
        }
        summary_df = pd.DataFrame(summary_data)
        summary_df.to_excel(writer, sheet_name='Summary', index=False)

    return buffer.getvalue()

def send_email_report(stats: dict, path: str):
    """Send an email with the report and Excel attachment."""
    sender = os.getenv('GMAIL_ADDRESS')
    password = os.getenv('GMAIL_APP_PASSWORD')
    recipient = os.getenv('REPORT_RECIPIENT', sender)

    if not sender or not password:
        logger.warning("Email credentials missing. Skipping report.")
        return

    msg = MIMEMultipart()
    msg['From'] = sender
    msg['To'] = recipient
    msg['Subject'] = f"File Organizer Report - {pd.Timestamp.now().strftime('%Y-%m-%d')}"

    body = f"""
    <html>
    <body>
        <h2>File Organization Report</h2>
        <p><strong>Directory:</strong> {path}</p>
        <p><strong>Successfully Moved:</strong> {stats['success']}</p>
        <p><strong>Failed:</strong> {stats['failed']}</p>
        <p><strong>Report Generated:</strong> {pd.Timestamp.now().strftime('%Y-%m-%d %H:%M:%S')}</p>
        <p>See the attached Excel file for a detailed list of all moved files.</p>
        <p><small>Generated by Python File Organizer</small></p>
    </body>
    </html>
    """
    msg.attach(MIMEText(body, 'html'))

    excel_data = create_excel_report(stats, path)
    part = MIMEBase('application', 'vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    part.set_payload(excel_data)
    encoders.encode_base64(part)
    part.add_header('Content-Disposition', 'attachment', filename='File_Organizer_Report.xlsx')
    msg.attach(part)

    try:
        server = smtplib.SMTP('smtp.gmail.com', 587)
        server.starttls()
        server.login(sender, password)
        server.send_message(msg)
        server.quit()
        logger.info("Email report with Excel attachment sent successfully.")
        print(f"{Fore.GREEN}Email report with Excel attachment sent to {recipient}")
    except Exception as e:
        logger.error(f"Failed to send email: {e}")
        print(f"{Fore.RED}Failed to send email: {e}")

def main():
    path_str = "/home/kelvin/Documents/MY BOOKS/Documents"
    path = Path(path_str).expanduser().resolve()

    stats = organize_directory(path)
    send_email_report(stats, str(path))

if __name__ == "__main__":
    main()