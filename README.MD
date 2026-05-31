# Python File Organizer
- A Python utility that automatically sorts files in a directory into categorized subfolders, generates a detailed Excel report, and emails it to a recipient — all in one run.

## Features
- Automatically organizes files into category subfolders (Images, Documents, Videos, Audio, Archives, Code, Executables, Others)
- Handles duplicate filenames by auto-renaming with a counter suffix
- Generates a two-sheet Excel report: a full file list and a run summary
- Emails the report as an attachment via Gmail SMTP
- Logs all activity (moves, errors, warnings) to file_organizer.log
- Color-coded terminal output via colorama
- Both successful and failed moves are captured in the report with a Status column

## Requirements
  Python 3.13

`loguru>=0.7.2`
`python-dotenv>=1.0.1`
`colorama>=0.4.6`
`schedule>=1.2.2`
`pathlib>=1.0`
`pandas>=2.2.0`
`openyxl>=3.1.0`

## Installation
```bash
# create project
mkdir file_organizer && cd file_organizer   

# Create virtual environment
python -m venv venv

# Activate venv
source venv/bin/activate

# Install dependencies/libraries
pip install -r requirements.txt

## Configuration
Create a .env file in the same directory as organizer.py:
envGMAIL_ADDRESS=your_email@gmail.com
GMAIL_APP_PASSWORD=your_app_password_here
REPORT_RECIPIENT=recipient@gmail.com   # Optional — defaults to GMAIL_ADDRESS
Important: GMAIL_APP_PASSWORD must be a Gmail App Password, not your regular Gmail password. You need 2-Step Verification enabled on your Google account to generate one.

# Export all python packages & their versions
pip install > dev-requirements.txt
```
# How to run the script
python file_organizer.py  

## logout
deactivate

  