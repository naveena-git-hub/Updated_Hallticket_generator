const express = require('express');
const fs = require('fs');
const path = require('path');
const axios = require('axios');
const sharp = require('sharp');
const PDFDocument = require('pdfkit');
const csv = require('csv-parser');
const xlsx = require('xlsx');
const app = express();
const PORT = 3000;

// Add body parser middleware for JSON requests and form data
app.use(express.json());
app.use(express.urlencoded({ extended: true }));

// Setup default and environment variable for Excel directory
const DEFAULT_EXCEL_DIR = path.join(__dirname, 'excel_files');
let excelDir = process.env.EXCEL_DIR || DEFAULT_EXCEL_DIR;

// Keep the CSV directory for converted files
const csvDir = path.join(__dirname, 'csv_files');

// Create folders if they don't exist
const uploadsDir = path.join(__dirname, 'uploads');
const outputDir = path.join(__dirname, 'output');
const photosDir = path.join(__dirname, 'photos');
const assetsDir = path.join(__dirname, 'assets');

// Create directories if they don't exist
[uploadsDir, outputDir, photosDir, csvDir, excelDir, assetsDir].forEach(dir => {
  if (!fs.existsSync(dir)) fs.mkdirSync(dir, { recursive: true });
});

// Serve static files from output directory for PDFs
app.use('/output', express.static(outputDir));
// Serve static files from assets directory
app.use('/assets', express.static(assetsDir));
// Serve static files from public directory for frontend assets
app.use(express.static(path.join(__dirname, 'public')));

// Helper function to convert Excel files to CSV with better error handling
function convertExcelToCSV() {
  console.log('Converting Excel files to CSV...');
  
  // Clear existing CSV files
  if (fs.existsSync(csvDir)) {
    fs.readdirSync(csvDir).forEach(file => {
      if (file.endsWith('.csv')) {
        fs.unlinkSync(path.join(csvDir, file));
      }
    });
  }
  
  // Get all Excel files
  const excelFiles = fs.readdirSync(excelDir)
    .filter(file => file.endsWith('.xlsx') || file.endsWith('.xls'));
  
  if (excelFiles.length === 0) {
    console.log('No Excel files found in directory:', excelDir);
    return false;
  }
  
  console.log(`Found ${excelFiles.length} Excel files to convert`);
  
  // Convert each Excel file to CSV
  let successCount = 0;
  
  excelFiles.forEach(excelFile => {
    try {
      const excelPath = path.join(excelDir, excelFile);
      const csvFileName = excelFile.replace(/\.xlsx$|\.xls$/, '.csv');
      const csvPath = path.join(csvDir, csvFileName);
      
      console.log(`Converting ${excelFile} to ${csvFileName}...`);
      
      // Read Excel file with more options to handle diverse formats
      const workbook = xlsx.readFile(excelPath, {
        cellDates: true,
        cellNF: false,
        cellText: false
      });
      
      const sheetName = workbook.SheetNames[2]; // Get Sheet 3 (index 2)
      const worksheet = workbook.Sheets[sheetName];
      
      // Get header row to log column names for debugging
      const headerRange = xlsx.utils.decode_range(worksheet['!ref']);
      const headers = [];
      
      for (let C = headerRange.s.c; C <= headerRange.e.c; ++C) {
        const cell = worksheet[xlsx.utils.encode_cell({r: headerRange.s.r, c: C})];
        headers.push(cell ? cell.v : '');
      }
      
      console.log(`Sheet columns: ${headers.join(', ')}`);
      
      // Convert to CSV
      const csvContent = xlsx.utils.sheet_to_csv(worksheet);
      
      // Write CSV file
      fs.writeFileSync(csvPath, csvContent);
      
      console.log(`Converted ${excelFile} to CSV successfully.`);
      successCount++;
    } catch (err) {
      console.error(`Error converting ${excelFile} to CSV:`, err.message);
    }
  });
  
  console.log(`Converted ${successCount} of ${excelFiles.length} Excel files successfully`);
  return successCount > 0;
}

// Helper function to normalize a mobile number (remove spaces, commas, etc.)
function normalizeMobileNumber(mobileStr) {
  if (!mobileStr) return '';
  // Remove all non-digit characters
  const normalized = mobileStr.toString().replace(/[^0-9]/g, '');
  
  // If it's an Indian number with 10 digits but starts with a 0, remove the 0
  if (normalized.length === 11 && normalized.startsWith('0')) {
    return normalized.substring(1);
  }
  
  // If it's an Indian number with country code (e.g., +91), take the last 10 digits
  if (normalized.length > 10) {
    return normalized.slice(-10);
  }
  
  return normalized;
}

// Helper function to validate mobile number with more flexibility
function isValidMobile(mobile) {
  if (!mobile) return false;
  
  const normalized = normalizeMobileNumber(mobile);
  // Accept both 10-digit numbers and numbers with country code
  return normalized.length >= 10;
}

// Helper function to normalize a student name for comparison
// This handles various capitalization, spacing, and initial formats
function normalizeStudentName(name) {
  if (!name) return '';
  
  // Convert to lowercase, trim whitespace, and replace multiple spaces with a single space
  let normalized = name.toLowerCase().trim().replace(/\s+/g, ' ');
  
  // Replace dots in initials, standardize spaces around dots
  normalized = normalized.replace(/\.\s*/g, '.').replace(/\s*\./g, '.');
  
  // Remove all dots
  normalized = normalized.replace(/\./g, '');
  
  // Remove all commas
  normalized = normalized.replace(/,/g, '');
  
  return normalized;
}

// Function to check if two student names match, considering variations
function studentNamesMatch(name1, name2) {
  const norm1 = normalizeStudentName(name1);
  const norm2 = normalizeStudentName(name2);
  
  // Check for exact match after normalization
  if (norm1 === norm2) return true;
  
  // Check for initial variations
  // Example: "John S" should match "John Smith" or "J Smith" should match "John Smith"
  const parts1 = norm1.split(' ');
  const parts2 = norm2.split(' ');
  
  // If one has more name parts than the other
  if (parts1.length !== parts2.length) {
    // Check if first parts match and the rest match as initials
    if (parts1[0] === parts2[0]) {
      // First names match, check if remaining parts could be initials
      let shortNameParts, longNameParts;
      
      if (parts1.length < parts2.length) {
        shortNameParts = parts1;
        longNameParts = parts2;
      } else {
        shortNameParts = parts2;
        longNameParts = parts1;
      }
      
      // Skip the first name (already checked)
      for (let i = 1; i < shortNameParts.length; i++) {
        const shortPart = shortNameParts[i];
        const longPart = longNameParts[i];
        
        // If it's an initial (1 character)
        if (shortPart.length === 1) {
          if (longPart[0] !== shortPart[0]) return false;
        } 
        // If it's a full word, it should match
        else if (shortPart !== longPart) {
          return false;
        }
      }
      
      // For any remaining parts in the longer name
      for (let i = shortNameParts.length; i < longNameParts.length; i++) {
        // Continue matching with the last part of the shorter name
        // This handles cases like "John S" matching "John Smith Kumar"
        const lastShortPart = shortNameParts[shortNameParts.length - 1];
        const longPart = longNameParts[i];
        
        if (lastShortPart.length === 1) {
          if (longPart[0] !== lastShortPart[0]) return false;
        }
      }
      
      return true;
    }
    
    // Check for cases where first name might be an initial
    // "J Smith" should match "John Smith"
    if (parts1[0].length === 1 && parts2[0].startsWith(parts1[0])) {
      return parts1.slice(1).join(' ') === parts2.slice(1).join(' ');
    }
    
    if (parts2[0].length === 1 && parts1[0].startsWith(parts2[0])) {
      return parts2.slice(1).join(' ') === parts1.slice(1).join(' ');
    }
  } else {
    // Same number of parts, check for initial matches
    for (let i = 0; i < parts1.length; i++) {
      const part1 = parts1[i];
      const part2 = parts2[i];
      
      // If both are full words, they should match
      if (part1.length > 1 && part2.length > 1 && part1 !== part2) {
        return false;
      }
      
      // If one is an initial, it should match the first letter of the other
      if (part1.length === 1 && part2.length > 1 && part1 !== part2[0]) {
        return false;
      }
      
      if (part2.length === 1 && part1.length > 1 && part2 !== part1[0]) {
        return false;
      }
    }
    
    return true;
  }
  
  return false;
}

// Enhanced helper function to extract Google Drive file ID from URL
function extractGoogleDriveFileId(url) {
  if (!url) return null;
  
  // Handle common Google Drive URL patterns
  
  // Pattern 1: https://drive.google.com/file/d/{fileId}/view
  let match = url.match(/\/file\/d\/([a-zA-Z0-9_-]{25,})/);
  if (match) return match[1];
  
  // Pattern 2: https://drive.google.com/open?id={fileId}
  match = url.match(/[?&]id=([a-zA-Z0-9_-]{25,})/);
  if (match) return match[1];
  
  // Pattern 3: https://docs.google.com/forms/d/e/.../viewform...
  match = url.match(/forms\/d\/e\/([a-zA-Z0-9_-]+)/);
  if (match) return match[1];
  
  // Pattern 4: Direct file ID in the URL
  match = url.match(/([a-zA-Z0-9_-]{25,})/);
  if (match) return match[1];
  
  return null;
}

// Enhanced helper function to download and process Google Drive image
async function downloadGoogleDriveImage(url, studentName, index) {
  try {
    if (!url) {
      console.log('No photo URL provided');
      return null;
    }
    
    console.log(`Processing photo URL for ${studentName}: ${url}`);
    
    const fileId = extractGoogleDriveFileId(url);
    if (!fileId) {
      console.log(`Could not extract Google Drive file ID from URL: ${url}`);
      return null;
    }
    
    console.log(`Extracted file ID: ${fileId}`);
    
    // Try multiple URLs in sequence to handle different Drive configurations
    const downloadUrls = [
      // Method 1: Try without confirm parameter
      `https://drive.google.com/uc?id=${fileId}&export=download`,
      
      // Method 2: Google Drive export=view
      `https://drive.google.com/uc?id=${fileId}&export=view`,
      
      // Method 3: Direct lh3.googleusercontent.com link
      `https://lh3.googleusercontent.com/d/${fileId}=w500`,
      
      // Method 4: lh3 without size
      `https://lh3.googleusercontent.com/d/${fileId}`,
      
      // Method 5: Thumbnail approach
      `https://drive.google.com/thumbnail?id=${fileId}&sz=w500`,
      
      // Method 6: Try direct URL if it has image extension
      url.match(/\.(jpg|jpeg|png|gif)$/i) ? url : null
    ].filter(Boolean); // Remove null entries
    
    let imageData = null;
    let validImageReceived = false;
    
    // Try each URL pattern until one works
    for (const downloadUrl of downloadUrls) {
      try {
        console.log(`Trying URL: ${downloadUrl}`);
        
        // Download the image with browser-like headers
        const response = await axios({
          method: 'get',
          url: downloadUrl,
          responseType: 'arraybuffer',
          timeout: 20000, // 20 second timeout
          headers: {
            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/96.0.4664.110 Safari/537.36',
            'Accept': 'image/avif,image/webp,image/apng,image/svg+xml,image/*,*/*;q=0.8',
            'Accept-Language': 'en-US,en;q=0.9',
            'Referer': 'https://drive.google.com/',
            'Cookie': ''  // Google sometimes checks for cookies
          },
          maxRedirects: 5, // Allow redirects
          validateStatus: function (status) {
            return status >= 200 && status < 400; // Accept 2xx and 3xx status codes
          }
        });
        
        // Check content type to ensure we got an image
        const contentType = response.headers['content-type'];
        if (contentType && contentType.startsWith('image/')) {
          imageData = response.data;
          validImageReceived = true;
          console.log(`Successfully downloaded image with content type: ${contentType}`);
          break; // We got a valid image, no need to try other URLs
        } else {
          console.log(`Received non-image content type: ${contentType || 'unknown'}`);
        }
      } catch (urlError) {
        console.log(`Error with URL ${downloadUrl}: ${urlError.message}`);
        // Continue to next URL
      }
    }
    
    if (!validImageReceived || !imageData) {
      console.log(`Failed to download valid image after trying all URL patterns`);
      return null;
    }
    
    // Create a filename
    const sanitizedName = studentName.replace(/[^a-zA-Z0-9]/g, '_');
    const outputPath = path.join(photosDir, `${sanitizedName}_${index}.jpg`);
    
    // Process and save the image
    await sharp(imageData)
      .resize({
        width: 300,
        height: 400,
        fit: 'inside',
        withoutEnlargement: true
      })
      .jpeg({ quality: 85 })
      .toFile(outputPath);
    
    console.log(`Successfully processed and saved image: ${outputPath}`);
    return outputPath;
  } catch (error) {
    console.error(`Error in overall image download/processing: ${error.message}`);
    return null;
  }
}

// Clean up photos directory before starting
function cleanupPhotosDirectory() {
  if (fs.existsSync(photosDir)) {
    fs.readdirSync(photosDir).forEach(file => {
      fs.unlinkSync(path.join(photosDir, file));
    });
  }
}

// UPDATED: Helper function to generate PDF for a single student with more space for exam center
async function generateSingleStudentPDF(student, pdfFilePath, hallTicketId) {
  return new Promise(async (resolve, reject) => {
    try {
      // UPDATED: Create the PDF with larger dimensions to accommodate longer exam center text
      const doc = new PDFDocument({ 
        margin: 10,
        size: [595, 550], // Increased height from 500 to 550
        compress: true,
        autoFirstPage: false
      });
      
      const logoPath = path.join(assetsDir, 'pragathi_school_logo.jpg');
      
      // Create write stream for saving PDF
      const pdfStream = fs.createWriteStream(pdfFilePath);
      doc.pipe(pdfStream);
      
      // Add a new page
      doc.addPage();
      
      // Define page dimensions
      const pageWidth = 575;
      const pageHeight = 530; // Increased height from 480 to 530
      
      // Draw outer border
      doc.lineWidth(1.5).rect(10, 10, pageWidth, pageHeight).stroke();
      doc.lineWidth(1);
      
      // Top header section with border
      doc.rect(10, 10, pageWidth, 60).stroke();
      
      // Add logo (handle case if logo doesn't exist)
      if (fs.existsSync(logoPath)) {
        doc.image(logoPath, 25, 15, { width: 50, height: 50 });
      } else {
        doc.circle(50, 35, 25).stroke();
        doc.fontSize(12).text("LOGO", 38, 31);
      }
      
      // Title formatting
      doc.fontSize(22).font('Helvetica-Bold').text('PRAGATHI VIDYA NIKETAN', 0, 22, { align: 'center' });
      doc.fontSize(14).font('Helvetica').text('Statewide Talent Test - Hall Ticket', 0, 50, { align: 'center' });
      
      // Draw main content area borders
      const dataTableY = 70;
      const dataTableHeight = 380; // Increased height from 330 to 380
      const photoColumnWidth = 210;
      const dataColumnWidth = pageWidth - photoColumnWidth;
      
      // Draw data table left section
      doc.rect(10, dataTableY, dataColumnWidth, dataTableHeight).stroke();
      
      // Draw photo section
      doc.rect(10 + dataColumnWidth, dataTableY, photoColumnWidth, dataTableHeight).stroke();
      
      // Define row heights - make exam center row taller
      const standardRowHeight = 33;
      const examCenterRowHeight = 55; // Increased height for exam center row
      let currentY = dataTableY;
      
      // Get student name with fallbacks for different column names
      const possibleNameColumns = [
        "1. NAME OF THE STUDENT",
        "NAME OF THE STUDENT", 
        "STUDENT NAME", 
        "NAME", 
        "CANDIDATE NAME", 
        "FULL NAME"
      ];
      
      let studentName = "Student";
      for (const nameCol of possibleNameColumns) {
        if (student[nameCol]) {
          studentName = student[nameCol];
          break;
        }
      }
      
      // Get mobile numbers with fallbacks for different column names
      const possibleMobileColumns = [
        "16. MOBILE NUMBER",
        "MOBILE NUMBER", 
        "CONTACT NUMBER", 
        "PHONE NUMBER", 
        "MOBILE", 
        "PHONE",
        "CONTACT"
      ];
      
      let primaryMobile = "";
      for (const mobileCol of possibleMobileColumns) {
        if (student[mobileCol]) {
          primaryMobile = student[mobileCol];
          break;
        }
      }
      
      // Get gender with fallbacks
      const possibleGenderColumns = ["2. GENDER", "GENDER", "SEX"];
      let gender = "";
      for (const genderCol of possibleGenderColumns) {
        if (student[genderCol]) {
          gender = student[genderCol];
          break;
        }
      }
      
      // Get class with fallbacks
      const possibleClassColumns = [
        "5. CLASS FOR ADMISSION",
        "CLASS FOR ADMISSION", 
        "CLASS", 
        "STANDARD", 
        "GRADE"
      ];
      let classValue = "";
      for (const classCol of possibleClassColumns) {
        if (student[classCol]) {
          classValue = student[classCol];
          break;
        }
      }
      
      // Get medium with fallbacks
      const possibleMediumColumns = [
        "7. MEDIUM OF ENTRANCE",
        "MEDIUM OF ENTRANCE", 
        "MEDIUM", 
        "LANGUAGE MEDIUM", 
        "TEACHING MEDIUM"
      ];
      let medium = "English";
      for (const mediumCol of possibleMediumColumns) {
        if (student[mediumCol]) {
          medium = student[mediumCol];
          break;
        }
      }
      
      // Get district with fallbacks
      const possibleDistrictColumns = [
        "10. DISTRICT",
        "DISTRICT", 
        "DIST", 
        "LOCATION"
      ];
      let district = "";
      for (const districtCol of possibleDistrictColumns) {
        if (student[districtCol]) {
          district = student[districtCol];
          break;
        }
      }
      
      // Get father's name with fallbacks
      const possibleFatherColumns = [
        "11. FATHER NAME",
        "FATHER NAME", 
        "FATHER'S NAME", 
        "FATHER"
      ];
      let fatherName = "";
      for (const fatherCol of possibleFatherColumns) {
        if (student[fatherCol]) {
          fatherName = student[fatherCol];
          break;
        }
      }
      
      // Get exam center with fallbacks
      const possibleCenterColumns = [
        "18. NEAREST EXAM CENTRE (DISTRICT HEAD QUARTES)",
        "NEAREST EXAM CENTRE (district head quarters)", 
        "EXAM CENTER",
        "EXAM CENTRE",
        "CENTER",
        "CENTRE",
        "TEST CENTER",
        "TEST CENTRE"
      ];
      let examCenter = "Main Center";
      for (const centerCol of possibleCenterColumns) {
        if (student[centerCol]) {
          examCenter = student[centerCol];
          break;
        }
      }
      
      // Define fields for the table with special handling for exam center
      const fields = [
        { label: "Application ID", value: hallTicketId, height: standardRowHeight },
        { label: "Name", value: studentName, height: standardRowHeight },
        { label: "Gender", value: gender, height: standardRowHeight },
        { label: "Class for Admission", value: classValue, height: standardRowHeight },
        { label: "Medium of Test", value: medium, height: standardRowHeight },
        { label: "District", value: district, height: standardRowHeight },
        { label: "Father's Name", value: fatherName, height: standardRowHeight },
        { label: "Exam Center", value: examCenter, height: examCenterRowHeight }, // Give exam center more height
        { label: "Exam Date & Time", value: "22nd March 2026, 10:00 AM - 12:00 PM", height: standardRowHeight },
        { label: "Reporting Time", value: "9:30 AM", height: standardRowHeight }
      ];
      
      // Draw rows for each field with dynamic heights
      let yOffset = dataTableY;
      fields.forEach((field, i) => {
        // Draw row border with the height specific to this field
        doc.rect(10, yOffset, dataColumnWidth, field.height).stroke();
        
        // Draw separator line between label and value
        doc.moveTo(160, yOffset).lineTo(160, yOffset + field.height).stroke();
        
        // Add label
        doc.font('Helvetica-Bold').fontSize(11)
          .text(field.label, 15, yOffset + 11);
        
        // Add value with text wrapping for exam center
        if (field.label === "Exam Center") {
          // Use text wrapping options for the exam center field
          doc.font('Helvetica').fontSize(11)
            .text(field.value || "", 165, yOffset + 11, {
              width: dataColumnWidth - 175,
              height: field.height - 15,
              lineBreak: true
            });
        } else {
          // Normal text for other fields
          doc.font('Helvetica').fontSize(11)
            .text(field.value || "", 165, yOffset + 11);
        }
        
        // Update yOffset for next row
        yOffset += field.height;
      });
      
      // Enhanced photo handling with improved dimensions
      let photoPath = null;
      // Check multiple possible photo column names and handle different URL structures
      const photoColumns = [
        "3. STUDENT PHOTO",
        "STUDENT PHOTO", 
        "PHOTO", 
        "PHOTO URL", 
        "PHOTOGRAPH",
        "STUDENT PHOTOGRAPH",
        "STUDENT_PHOTO",
        "IMAGE",
        "STUDENT IMAGE",
        "PICTURE",
        "STUDENT PICTURE",
        "PROFILE PHOTO",
        "PHOTOGRAPH URL",
        "IMAGE URL"
      ];
      
      // Debug student data
      console.log(`Processing student: ${studentName}`);
      console.log(`Available photo columns:`, photoColumns.filter(col => student[col]));
      
      // Try each possible column
      for (const column of photoColumns) {
        if (student[column]) {
          console.log(`Found photo in column "${column}": ${student[column]}`);
          
          // Check if it's a URL
          if (typeof student[column] === 'string' && 
              (student[column].includes('drive.google.com') || 
               student[column].includes('docs.google.com') ||
               student[column].includes('http') ||
               student[column].match(/[a-zA-Z0-9_-]{25,}/))) {
            
            photoPath = await downloadGoogleDriveImage(student[column], studentName, 0);
            if (photoPath) {
              console.log(`Successfully processed photo from ${column}`);
              break;
            }
          }
        }
      }
      
      // Add Student Photo section with improved dimensions
      const photoBoxY = dataTableY + 20;
      const photoBoxX = 15 + dataColumnWidth;
      const photoBoxWidth = photoColumnWidth - 30;
      const photoBoxHeight = 260;
      
      // Draw photo box with dashed border
      doc.rect(photoBoxX, photoBoxY, photoBoxWidth, photoBoxHeight).dash(3, { space: 2 }).stroke();
      doc.undash();
      
      // Add student photo if available
      if (photoPath && fs.existsSync(photoPath)) {
        try {
          const padding = 10;
          const imageX = photoBoxX + padding;
          const imageY = photoBoxY + padding;
          const imageWidth = photoBoxWidth - (padding * 2);
          const imageHeight = photoBoxHeight - (padding * 2);
          
          doc.image(photoPath, imageX, imageY, {
            fit: [imageWidth, imageHeight],
            align: 'center',
            valign: 'center'
          });
          
          console.log(`Added photo to PDF: ${photoPath}`);
          
          // Delete the image file after adding to PDF
          fs.unlinkSync(photoPath);
          
        } catch (err) {
          console.error(`Error adding image to PDF:`, err.message);
          doc.font('Helvetica').fontSize(14)
            .text("Student Photo", photoBoxX, photoBoxY + (photoBoxHeight / 2 - 7), { 
              width: photoBoxWidth, 
              align: 'center' 
            });
        }
      } else {
        console.log(`No valid photo found for student, using placeholder text`);
        doc.font('Helvetica').fontSize(14)
          .text("Student Photo", photoBoxX, photoBoxY + (photoBoxHeight / 2 - 7), { 
            width: photoBoxWidth, 
            align: 'center' 
          });
      }
      
      // Add signature box - adjusted position to match new layout
      const signatureY = dataTableY + 340;
      doc.rect(10 + dataColumnWidth, signatureY, photoColumnWidth, 70).stroke();
      
      // Add signature line
      doc.moveTo(20 + dataColumnWidth, signatureY + 40)
        .lineTo(dataColumnWidth + photoColumnWidth - 10, signatureY + 40)
        .stroke();
      
      // Add signature text
      doc.fontSize(11).text("Exam Center Coordinator", 
        10 + dataColumnWidth, signatureY + 45, 
        { width: photoColumnWidth, align: 'center' });
      
      // Instructions section - adjusted position to match new layout
      const instructionsY = dataTableY + dataTableHeight;
      const instructionsHeight = 70;
      
      // Draw instructions box
      doc.rect(10, instructionsY, pageWidth, instructionsHeight).stroke();
      
      // Add Instructions header
      doc.font('Helvetica-Bold').fontSize(11)
        .text("Instructions:", 15, instructionsY + 10);
      
      // Add instruction points
      doc.font('Helvetica').fontSize(10);
      doc.text("1. Please bring this hall ticket, a valid ID, and one passport size photo.", 
        15, instructionsY + 25);
      doc.text("2. Reach the exam center at least 30 minutes before the reporting time.", 
        15, instructionsY + 40);
      doc.text("3. Mobile phones and calculators are not allowed inside the exam hall.", 
        15, instructionsY + 55);
      
      // Finish PDF
      doc.end();
      
      pdfStream.on('finish', () => {
        console.log(`PDF generated successfully: ${pdfFilePath}`);
        resolve(pdfFilePath);
      });
      
      pdfStream.on('error', (err) => {
        console.error('Error writing PDF:', err);
        reject(err);
      });
    } catch (err) {
      console.error("Error generating PDF:", err);
      reject(err);
    }
  });
}

// Helper function to read and parse CSV file
function readCSVFile(filePath) {
  return new Promise((resolve, reject) => {
    const results = [];
    
    fs.createReadStream(filePath)
      .pipe(csv())
      .on('data', (data) => results.push(data))
      .on('end', () => {
        resolve(results);
      })
      .on('error', (error) => {
        reject(error);
      });
  });
}

// Add configuration endpoint to change the Excel directory path
app.post('/api/config/excel-dir', (req, res) => {
  const { excelPath } = req.body;
  
  if (!excelPath) {
    return res.status(400).json({ error: 'Excel directory path is required' });
  }
  
  // Validate if the path exists and is a directory
  if (!fs.existsSync(excelPath)) {
    return res.status(400).json({ error: 'The specified path does not exist' });
  }
  
  if (!fs.statSync(excelPath).isDirectory()) {
    return res.status(400).json({ error: 'The specified path is not a directory' });
  }
  
  
  // Update the Excel directory path
  excelDir = excelPath;
  console.log(`Excel directory updated to: ${excelDir}`);
  
  // Convert Excel files to CSV
  convertExcelToCSV();
  
  return res.status(200).json({ 
    success: true, 
    message: 'Excel directory updated and files converted to CSV successfully',
    path: excelDir
  });
});

// Add a GET endpoint to retrieve current Excel directory
app.get('/api/config/excel-dir', (req, res) => {
  return res.status(200).json({ 
    excelDir: excelDir,
    default: DEFAULT_EXCEL_DIR,
    isDefault: excelDir === DEFAULT_EXCEL_DIR
  });
});

// Improved student verification endpoint with more flexible name matching
app.post('/api/verify-student', async (req, res) => {
  const { studentName, mobileNumber } = req.body;

  if (!studentName || !studentName.trim()) {
    return res.status(400).json({ error: 'Student name is required' });
  }
  
  if (!mobileNumber || !isValidMobile(mobileNumber)) {
    return res.status(400).json({ error: 'Valid mobile number is required' });
  }
  
  const normalizedMobile = normalizeMobileNumber(mobileNumber);
  const normalizedName = normalizeStudentName(studentName);
  
  console.log(`Searching for student: "${studentName}" (normalized: "${normalizedName}") with mobile: ${mobileNumber} (normalized: ${normalizedMobile})`);
  
  try {
    // Check if any Excel files exist and convert them to CSV if needed
    if (fs.existsSync(excelDir)) {
      const excelFiles = fs.readdirSync(excelDir)
        .filter(file => file.endsWith('.xlsx') || file.endsWith('.xls'));
      
      if (excelFiles.length > 0) {
        console.log(`Found ${excelFiles.length} Excel files. Converting to CSV...`);
        convertExcelToCSV();
      }
    }
    
    // Check if CSV directory exists
    if (!fs.existsSync(csvDir)) {
      console.error(`CSV directory not found: ${csvDir}`);
      return res.status(500).json({ error: 'Student database directory not found' });
    }
    
    // Get all CSV files in the directory
    const csvFiles = fs.readdirSync(csvDir)
      .filter(file => file.endsWith('.csv'));
    
    if (csvFiles.length === 0) {
      console.error(`No CSV files found in directory: ${csvDir}`);
      return res.status(500).json({ error: 'No student database files found' });
    }
    
    let foundStudent = null;
    let studentRowNumber = 0; // Track the actual row number
    let fileIndex = 0; // Track which file the student was found in
    let possibleMatches = []; // Keep track of partial matches for fallback
    
    // Loop through each CSV file until we find the student
    for (const csvFile of csvFiles) {
      const csvPath = path.join(csvDir, csvFile);
      fileIndex++;
      
      console.log(`Searching in CSV file: ${csvFile}`);
      
      // Read the CSV file
      const jsonData = await readCSVFile(csvPath);
      let rowCounter = 0; // Initialize row counter for this file
      
      // Map column headers to identify relevant columns
      let nameColumns = [];
      let mobileColumns = [];
      let altMobileColumns = [];
      
      // First row should contain headers
      if (jsonData.length > 0) {
        const firstRow = jsonData[0];
        
        // Identify name columns
        Object.keys(firstRow).forEach(key => {
          const normalizedKey = key.toUpperCase();
          if (normalizedKey.includes('NAME') || normalizedKey.includes('STUDENT')) {
            nameColumns.push(key);
          }
          if (normalizedKey.includes('MOBILE') || normalizedKey.includes('PHONE') || normalizedKey.includes('CONTACT')) {
            if (normalizedKey.includes('ALT') || normalizedKey.includes('ALTERNATE') || normalizedKey.includes('SECONDARY')) {
              altMobileColumns.push(key);
            } else {
              mobileColumns.push(key);
            }
          }
        });
        
        console.log(`Identified name columns: ${nameColumns.join(', ')}`);
        console.log(`Identified primary mobile columns: ${mobileColumns.join(', ')}`);
        console.log(`Identified alternate mobile columns: ${altMobileColumns.join(', ')}`);
      }
      
      // Find student by name and mobile number with improved matching
      for (const row of jsonData) {
        rowCounter++; // Increment for each row
        
        let nameMatch = false;
        let mobileMatch = false;
        let nameValue = "";
        
        // Check name matches using our flexible comparison
        for (const nameCol of nameColumns) {
          if (row[nameCol] && studentNamesMatch(row[nameCol], studentName)) {
            nameMatch = true;
            nameValue = row[nameCol];
            console.log(`Found name match: "${row[nameCol]}" matches "${studentName}"`);
            break;
          }
        }
        
        // If name doesn't match, continue to next row
        if (!nameMatch) continue;
        
        // Check primary mobile columns
        for (const mobileCol of mobileColumns) {
          if (row[mobileCol] && normalizeMobileNumber(row[mobileCol]) === normalizedMobile) {
            mobileMatch = true;
            console.log(`Found mobile match: ${row[mobileCol]} matches ${mobileNumber}`);
            break;
          }
        }
        
        // If no primary mobile match, check alternate mobile columns
        if (!mobileMatch) {
          for (const altMobileCol of altMobileColumns) {
            if (row[altMobileCol] && normalizeMobileNumber(row[altMobileCol]) === normalizedMobile) {
              mobileMatch = true;
              console.log(`Found alternate mobile match: ${row[altMobileCol]} matches ${mobileNumber}`);
              break;
            }
          }
        }
        
        // Store possible name matches for fallback if we don't find an exact match
        if (nameMatch && !mobileMatch) {
          possibleMatches.push({
            row,
            rowNumber: rowCounter,
            fileIndex,
            confidence: 'name-only'
          });
          console.log(`Added to possible matches: ${nameValue} (name match only)`);
        }
        
        // If both name and mobile match, we found our student
        if (nameMatch && mobileMatch) {
          foundStudent = row;
          studentRowNumber = rowCounter + ((fileIndex - 1) * 10000); // Use file index in the id to ensure uniqueness
          console.log(`Found exact match for ${nameValue} with mobile ${mobileNumber}`);
          break;
        }
      }
      
      if (foundStudent) break;
    }
    
    // If no exact match was found, but we have name matches, use the first one
    if (!foundStudent && possibleMatches.length > 0) {
      console.log(`No exact match found. Falling back to name-only match.`);
      const bestMatch = possibleMatches[0];
      foundStudent = bestMatch.row;
      studentRowNumber = bestMatch.rowNumber + ((bestMatch.fileIndex - 1) * 10000);
    }
    
    if (!foundStudent) {
      return res.status(404).json({ error: 'No student found with this name and mobile number in any database' });
    }
    
    // Generate a unique hall ticket ID based on row number
    const hallTicketId = `PVN-${new Date().getFullYear()}-${String(studentRowNumber).padStart(5, '0')}`;
    
    // Get student name from found record (for output consistency)
    const possibleNameColumns = [
      "NAME OF THE STUDENT", 
      "STUDENT NAME", 
      "NAME", 
      "CANDIDATE NAME", 
      "FULL NAME"
    ];
    
    let outputStudentName = studentName; // Default to input name
    for (const nameCol of possibleNameColumns) {
      if (foundStudent[nameCol]) {
        outputStudentName = foundStudent[nameCol];
        break;
      }
    }
    
    // Get exam center with fallbacks
    const possibleCenterColumns = [
      "NEAREST EXAM CENTRE (district head quarters)", 
      "EXAM CENTER",
      "EXAM CENTRE",
      "CENTER",
      "CENTRE",
      "TEST CENTER",
      "TEST CENTRE"
    ];
    
    let examCenter = "Main Center";
    for (const centerCol of possibleCenterColumns) {
      if (foundStudent[centerCol]) {
        examCenter = foundStudent[centerCol];
        break;
      }
    }
    
    // Generate a hall ticket PDF for this specific student
    const sanitizedName = outputStudentName.replace(/[^a-zA-Z0-9]/g, '_');
    const pdfFileName = `hallticket_${sanitizedName}_${Date.now()}.pdf`;
    const pdfFilePath = path.join(outputDir, pdfFileName);
    
    // Generate PDF for single student
    await generateSingleStudentPDF(foundStudent, pdfFilePath, hallTicketId);
    
    // For API requests, return JSON
    if (req.headers['content-type'] === 'application/json') {
      return res.status(200).json({
        studentName: outputStudentName,
        hallTicketId: hallTicketId,
        pdfPath: `/output/${pdfFileName}`, // Path that can be used by frontend
        examCenter: examCenter
      });
    } else {
      // For form submissions, redirect to success page with data
      return res.redirect(`/success?name=${encodeURIComponent(outputStudentName)}&ticket=${encodeURIComponent(hallTicketId)}&pdf=${encodeURIComponent(`/output/${pdfFileName}`)}&center=${encodeURIComponent(examCenter)}`);
    }
    
  } catch (err) {
    console.error("Error during student verification:", err);
    if (req.headers['content-type'] === 'application/json') {
      return res.status(500).json({ error: "Something went wrong while processing your request." });
    } else {
      return res.redirect(`/error?message=${encodeURIComponent("Something went wrong while processing your request.")}`);
    }
  }
});

// Enhanced batch generation route for all student hall tickets
app.get('/admin/generate-all', async (req, res) => {
  res.send("PDF generation started. Check server logs for progress.");
  
  try {
    // Convert Excel files to CSV first
    convertExcelToCSV();
    
    // Get all CSV files
    const csvFiles = fs.readdirSync(csvDir)
      .filter(file => file.endsWith('.csv'));
    
    if (csvFiles.length === 0) {
      console.error(`No CSV files found for batch generation`);
      return;
    }
    
    console.log(`Starting batch generation for ${csvFiles.length} CSV files`);
    let totalStudents = 0;
    let successCount = 0;
    let failCount = 0;
    
    // Process each CSV file
    for (const [fileIndex, csvFile] of csvFiles.entries()) {
      const csvPath = path.join(csvDir, csvFile);
      console.log(`Processing file ${fileIndex + 1}/${csvFiles.length}: ${csvFile}`);
      
      // Read the CSV file
      const jsonData = await readCSVFile(csvPath);
      totalStudents += jsonData.length;
      
      // Create a subfolder for this batch
      const batchName = csvFile.replace('.csv', '');
      const batchDir = path.join(outputDir, `batch_${batchName}`);
      if (!fs.existsSync(batchDir)) {
        fs.mkdirSync(batchDir, { recursive: true });
      }
      
      // Process each student
      for (const [rowIndex, student] of jsonData.entries()) {
        try {
          // Skip header row if present
          if (rowIndex === 0 && Object.values(student).some(val => 
            val && typeof val === 'string' && 
            (val.toUpperCase().includes('NAME') || val.toUpperCase().includes('MOBILE'))
          )) {
            console.log('Skipping header row');
            continue;
          }
          
          // Get student name with fallbacks
          const possibleNameColumns = [
            "NAME OF THE STUDENT", 
            "STUDENT NAME", 
            "NAME", 
            "CANDIDATE NAME", 
            "FULL NAME"
          ];
          
          let studentName = `Student_${fileIndex}_${rowIndex}`;
          for (const nameCol of possibleNameColumns) {
            if (student[nameCol]) {
              studentName = student[nameCol];
              break;
            }
          }
          
          console.log(`Processing student ${rowIndex + 1}/${jsonData.length}: ${studentName}`);
          
          // Generate a unique hall ticket ID
          const studentRowNumber = rowIndex + 1 + (fileIndex * 10000);
          const hallTicketId = `PVN-${new Date().getFullYear()}-${String(studentRowNumber).padStart(5, '0')}`;
          
          // Create PDF file path
          const sanitizedName = studentName.replace(/[^a-zA-Z0-9]/g, '_');
          const pdfFileName = `hallticket_${sanitizedName}.pdf`;
          const pdfFilePath = path.join(batchDir, pdfFileName);
          
          // Generate PDF for this student
          await generateSingleStudentPDF(student, pdfFilePath, hallTicketId);
          
          successCount++;
          console.log(`Generated hall ticket for ${studentName}`);
        } catch (studentErr) {
          failCount++;
          console.error(`Failed to generate hall ticket for student at row ${rowIndex + 1}:`, studentErr.message);
        }
      }
    }
    
    console.log(`Batch generation complete: ${successCount} successful, ${failCount} failed out of ${totalStudents} total students`);
  } catch (err) {
    console.error("Error during batch generation:", err);
  }
});

// Route to manually convert Excel files to CSV
app.get('/admin/convert-excel', (req, res) => {
  try {
    const success = convertExcelToCSV();
    if (success) {
      res.send("Excel files conversion completed. Check server logs for details.");
    } else {
      res.send("No Excel files found to convert.");
    }
  } catch (err) {
    console.error("Error converting Excel files:", err);
    res.status(500).send("Error converting Excel files: " + err.message);
  }
});

// Add a diagnostic endpoint to test image downloading
app.get('/admin/test-image-download', async (req, res) => {
  const { url } = req.query;
  
  if (!url) {
    return res.status(400).json({ error: 'URL parameter is required' });
  }
  
  try {
    const result = await downloadGoogleDriveImage(url, 'test_student', Date.now());
    
    if (result) {
      return res.status(200).json({ 
        success: true, 
        message: 'Image downloaded successfully',
        path: result
      });
    } else {
      return res.status(400).json({ 
        success: false, 
        message: 'Image download failed, check server logs for details'
      });
    }
  } catch (err) {
    return res.status(500).json({ 
      error: 'Error processing image download',
      message: err.message
    });
  }
});

// Add a diagnostic endpoint to test name matching
app.get('/admin/test-name-match', (req, res) => {
  const { name1, name2 } = req.query;
  
  if (!name1 || !name2) {
    return res.status(400).json({ error: 'Both name1 and name2 parameters are required' });
  }
  
  const normalized1 = normalizeStudentName(name1);
  const normalized2 = normalizeStudentName(name2);
  const match = studentNamesMatch(name1, name2);
  
  return res.status(200).json({
    name1,
    name2,
    normalized1,
    normalized2,
    match
  });
});

// Add a diagnostic route to list all students in the database
app.get('/admin/list-students', async (req, res) => {
  try {
    // Convert Excel files first
    convertExcelToCSV();
    
    // Check if CSV directory exists
    if (!fs.existsSync(csvDir)) {
      return res.status(500).json({ error: 'Student database directory not found' });
    }
    
    // Get all CSV files
    const csvFiles = fs.readdirSync(csvDir).filter(file => file.endsWith('.csv'));
    
    if (csvFiles.length === 0) {
      return res.status(404).json({ error: 'No student database files found' });
    }
    
    const students = [];
    let totalCount = 0;
    
    // Process each CSV file
    for (const csvFile of csvFiles) {
      const csvPath = path.join(csvDir, csvFile);
      const jsonData = await readCSVFile(csvPath);
      
      // Skip if empty
      if (jsonData.length === 0) continue;
      
      // Skip header row and continue processing
      const rows = jsonData.length > 1 ? jsonData.slice(1) : jsonData;
      totalCount += rows.length;
      
      // Add first 100 students for preview (to avoid overloading response)
      if (students.length < 100) {
        for (const row of rows) {
          if (students.length >= 100) break;
          
          // Find name
          let name = null;
          const nameColumns = ["NAME OF THE STUDENT", "STUDENT NAME", "NAME", "CANDIDATE NAME"];
          for (const col of nameColumns) {
            if (row[col]) {
              name = row[col];
              break;
            }
          }
          
          // Find mobile
          let mobile = null;
          const mobileColumns = ["MOBILE NUMBER", "CONTACT NUMBER", "PHONE NUMBER"];
          for (const col of mobileColumns) {
            if (row[col]) {
              mobile = row[col];
              break;
            }
          }
          
          if (name) {
            students.push({
              name,
              mobile: mobile || "N/A",
              file: csvFile
            });
          }
        }
      }
    }
    
    return res.status(200).json({
      totalStudents: totalCount,
      filesProcessed: csvFiles.length,
      previewCount: students.length,
      students
    });
  } catch (err) {
    console.error("Error listing students:", err);
    return res.status(500).json({ error: "Error listing students", message: err.message });
  }
});

// Add a simple test endpoint to check system health
app.get('/health', (req, res) => {
  try {
    // Check if directories exist
    const dirs = [excelDir, csvDir, outputDir, photosDir];
    const dirStatus = {};
    
    dirs.forEach(dir => {
      dirStatus[dir] = fs.existsSync(dir);
    });
    
    // Count Excel and CSV files
    const excelFiles = fs.existsSync(excelDir) ? 
      fs.readdirSync(excelDir).filter(file => file.endsWith('.xlsx') || file.endsWith('.xls')).length : 0;
    
    const csvFiles = fs.existsSync(csvDir) ?
      fs.readdirSync(csvDir).filter(file => file.endsWith('.csv')).length : 0;
    
    return res.status(200).json({
      status: 'ok',
      timestamp: new Date().toISOString(),
      directories: dirStatus,
      fileCount: {
        excel: excelFiles,
        csv: csvFiles
      }
    });
  } catch (err) {
    return res.status(500).json({
      status: 'error',
      error: err.message
    });
  }
});

// Serve the HTML form for the hall ticket portal
app.get('/', (req, res) => {
  res.sendFile(path.join(__dirname, 'public', 'index.html'));
});

// Admin page to configure Excel directory path
app.get('/admin/config', (req, res) => {
  res.sendFile(path.join(__dirname, 'public', 'admin_config.html'));
});

// Success page
app.get('/success', (req, res) => {
  res.sendFile(path.join(__dirname, 'public', 'success.html'));
});

// Error page
app.get('/error', (req, res) => {
  res.sendFile(path.join(__dirname, 'public', 'error.html'));
});

// View all generated hall tickets
app.get('/admin/view-tickets', (req, res) => {
  try {
    let html = `
      <!DOCTYPE html>
      <html lang="en">
      <head>
        <meta charset="UTF-8">
        <meta name="viewport" content="width=device-width, initial-scale=1.0">
        <title>View All Hall Tickets</title>
        <link href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.0-alpha1/dist/css/bootstrap.min.css" rel="stylesheet">
        <style>
          body { background-color: #f8f9fa; padding: 20px; }
          .container { max-width: 1000px; margin: 0 auto; }
          .ticket-card { margin: 10px 0; }
          .ticket-row { 
            display: flex; 
            align-items: center; 
            justify-content: space-between;
            padding: 12px;
            border: 1px solid #ddd;
            border-radius: 5px;
            background: white;
            margin: 8px 0;
          }
          .ticket-info { 
            flex-grow: 1;
            display: flex;
            gap: 20px;
          }
          .tick-name { font-weight: bold; color: #333; }
          .tick-date { color: #666; font-size: 0.9em; }
          .download-btn { margin-left: 10px; }
        </style>
      </head>
      <body>
        <div class="container">
          <div class="mb-4">
            <h1>📋 All Generated Hall Tickets</h1>
            <p class="text-muted">Admin Dashboard - View and Download Hall Tickets</p>
          </div>
    `;
    
    if (!fs.existsSync(outputDir)) {
      html += '<div class="alert alert-info">No hall tickets generated yet</div>';
      html += '</div></body></html>';
      res.send(html);
      return;
    }
    
    const files = fs.readdirSync(outputDir)
      .filter(f => f.endsWith('.pdf'))
      .sort((a, b) => {
        const timeA = fs.statSync(path.join(outputDir, a)).mtime;
        const timeB = fs.statSync(path.join(outputDir, b)).mtime;
        return timeB - timeA; // Newest first
      });
    
    if (files.length === 0) {
      html += '<div class="alert alert-info">No hall tickets generated yet</div>';
    } else {
      html += `<div class="alert alert-success">Total Tickets: <strong>${files.length}</strong></div>`;
      html += '<div class="list-group">';
      
      files.forEach((file, index) => {
        const filePath = path.join(outputDir, file);
        const stats = fs.statSync(filePath);
        const fileSize = (stats.size / 1024).toFixed(2);
        const modDate = stats.mtime.toLocaleString();
        const fileNameWithoutExt = file.replace('.pdf', '');
        
        html += `
          <div class="ticket-row">
            <div class="ticket-info">
              <div>
                <div class="tick-name">📄 ${fileNameWithoutExt}</div>
                <div class="tick-date">Modified: ${modDate} | Size: ${fileSize} KB</div>
              </div>
            </div>
            <div>
              <a href="/output/${file}" class="btn btn-sm btn-primary download-btn" download>
                Download
              </a>
              <a href="/output/${file}" class="btn btn-sm btn-secondary" target="_blank">
                View
              </a>
            </div>
          </div>
        `;
      });
      
      html += '</div>';
    }
    
    html += `
      <hr>
      <a href="/admin" class="btn btn-secondary mt-3">Back to Admin</a>
    </body>
    </html>
    `;
    
    res.send(html);
  } catch (error) {
    res.status(500).send('Error retrieving hall tickets: ' + error.message);
  }
});

// Admin dashboard
app.get('/admin', (req, res) => {
  res.sendFile(path.join(__dirname, 'public', 'admin.html'));
});

// Clean up photos directory at startup
cleanupPhotosDirectory();

// Convert any Excel files at startup
convertExcelToCSV();

app.listen(PORT,'0.0.0.0', () => {
  console.log(`✅ Server running at http://localhost:${PORT}`);
  console.log(`Current Excel Directory: ${excelDir}`);
  console.log(`Open http://localhost:${PORT} in your browser to access the Hall Ticket Portal`);
  console.log(`Open http://localhost:${PORT}/admin/config to configure the Excel directory path`);
  console.log(`Open http://localhost:${PORT}/admin to access administrative functions`);
});