#

# Hall Ticket Generation System Setup Guide

Follow these steps to set up and run the hall ticket generation system:

## 1. Directory Structure

Create the following directory structure:

```
hall-ticket-system/
├── server.js          // Express.js backend
├── app.py           // Streamlit frontend
├── package.json     // Node.js dependencies
├── excel_files/     // Contains student data
│   └── Original.xlsx
├── assets/          // School logo and images
│   └── pragathi_school_logo.jpg
├── output/          // Generated hall tickets (PDFs)
├── photos/          // Temporary storage for processed photos
└── uploads/         // For any uploaded files
```

## 2. Install Dependencies

### For Backend (Node.js):

Create a `package.json` file with the following content:

```json
{
  "name": "using-express-hallticket",
  "version": "1.0.0",
  "main": "server.js",
  "scripts": {
    "test": "echo \"Error: no test specified\" && exit 1",
    "start": "node server.js"
  },
  "keywords": [],
  "author": "",
  "license": "ISC",
  "type": "commonjs",
  "description": "",
  "dependencies": {
    "axios": "^1.6.0",
    "cors": "^2.8.5",
    "csv-parser": "^3.2.0",
    "express": "^5.1.0",
    "multer": "^1.4.5-lts.2",
    "pdfkit": "^0.17.0",
    "sharp": "^0.34.1",
    "xlsx": "^0.18.5"
  }
}
```

Install dependencies:

```bash
npm install
```

### For Frontend (Python):

```bash
pip install streamlit requests
```

## 3. Excel File Format

Your Excel file should be placed in the `excel_files` directory with the name `Original.xlsx`.

Make sure your Excel file has columns with these headers (the code supports multiple variations):

- Student name columns: "NAME OF THE STUDENT" or "STUDENT NAME"
- Aadhaar columns: "AADHAAR NUMBER", "AADHAAR", "STUDENT AADHAR CARD NUMBER", "AADHAR", "AADHAR NUMBER"
- Photo columns: "STUDENT PHOTO", "PHOTO", "PHOTO URL", "PHOTOGRAPH"
- Other columns for hall ticket generation (system will use available fields)

## 4. Running the System

### Start the Backend:

```bash
node server.js
```

You should see: `✅ Server running at http://localhost:3000`

### Start the Frontend:

```bash
python -m streamlit run app.py
```

The Streamlit app will open in your browser, typically at http://localhost:8501

## 5. Testing

1. Enter an Aadhaar number in the Streamlit interface
2. Click "Verify & Get Hall Ticket"
3. If successful, you'll see student info and a download button
4. Click the download button to get the PDF

## 6. Troubleshooting

### If Aadhaar Numbers Aren't Found:

1. Check your Excel file to confirm the format of Aadhaar numbers
2. Open the Excel file and verify column names
3. Enable debug logs in the Streamlit frontend by uncommenting the debug lines

### If PDF Generation Fails:

1. Make sure all required directories exist
2. Check permissions for writing to the output directory
3. Verify that the express server is running correctly

### If Photos Don't Appear:

1. Verify the photo URLs in your Excel file
2. Make sure the URLs are valid Google Drive links
3. Check the network connectivity to Google Drive

### If the Server Won't Start:

1. Check for port conflicts - make sure port 3000 is available
2. Verify all dependencies are installed properly
3. Check that the Excel file exists and is properly formatted

## 7. Important Notes

- The system normalizes Aadhaar numbers by removing spaces, commas, and non-digit characters
- The system supports multiple column name variations to match different Excel formats
- Hall tickets include student name, exam details, and photo if available
- For Google Drive photos, make sure the links are shareable/accessible