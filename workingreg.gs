// ============================================
// GOOGLE APPS SCRIPT - MODERATED SELECTION SYSTEM (NO LIMITS) - FIXED & SAFE
// ============================================

const SPREADSHEET_ID = '1_zXzm6WSQUG3L-D5G235C9iKH90FlWdBViNI1WHoRoE';
const PENDING_SHEET_NAME = 'Pending Submissions';
const VERIFIED_SHEET_NAME = 'Final Verified Attendees';

const LGA_SHEET_MAP = {
    "Khana": "LGA_Khana",
    "Gokana": "LGA_Gokana",
    "Tai": "LGA_Tai",
    "Eleme": "LGA_Eleme",
};

// ============================================
// doPost - Form Submission
// ============================================
function doPost(e) {
    try {
        if (!e || !e.postData || !e.postData.contents) {
            return ContentService.createTextOutput(JSON.stringify({ success: false, message: 'Invalid request.' })).setMimeType(ContentService.MimeType.JSON);
        }

        const data = JSON.parse(e.postData.contents);
        const { fullName, email, phoneNumber, community, lgaOrigin, ageRange, occupation, message: reason, attendanceMode } = data;
        const timestamp = new Date();

        if (!fullName || !email || !phoneNumber || !community || !lgaOrigin || !ageRange || !occupation || !reason || !attendanceMode) {
            return ContentService.createTextOutput(JSON.stringify({ success: false, message: 'All fields are required.' })).setMimeType(ContentService.MimeType.JSON);
        }
        if (!isValidEmail(email)) {
            return ContentService.createTextOutput(JSON.stringify({ success: false, message: 'Invalid email address.' })).setMimeType(ContentService.MimeType.JSON);
        }

        const ss = SpreadsheetApp.openById(SPREADSHEET_ID);

        if (isEmailRegistered(email, ss, PENDING_SHEET_NAME) || isEmailRegistered(email, ss, VERIFIED_SHEET_NAME)) {
            return ContentService.createTextOutput(JSON.stringify({ success: false, message: 'This email is already registered.' })).setMimeType(ContentService.MimeType.JSON);
        }

        const pendingSheet = ss.getSheetByName(PENDING_SHEET_NAME);
        const lgaSheetName = LGA_SHEET_MAP[lgaOrigin];
        const lgaSheet = lgaSheetName ? ss.getSheetByName(lgaSheetName) : null;

        if (!pendingSheet || !lgaSheet) {
            return ContentService.createTextOutput(JSON.stringify({ success: false, message: 'Setup incomplete. Run setupSheets().' })).setMimeType(ContentService.MimeType.JSON);
        }

        const rowData = [timestamp, fullName, email, phoneNumber, community, lgaOrigin, ageRange, occupation, reason, attendanceMode, "Pending Review"];

        pendingSheet.appendRow(rowData);
        lgaSheet.appendRow([...rowData, '']); // Empty Approval Status column

        sendConfirmationEmail(email, fullName);

        return ContentService.createTextOutput(JSON.stringify({
            success: true,
            message: 'Registration successful! You will be notified if selected.'
        })).setMimeType(ContentService.MimeType.JSON);

    } catch (error) {
        Logger.log('Error in doPost: ' + error.toString());
        return ContentService.createTextOutput(JSON.stringify({ success: false, message: 'Server error.' })).setMimeType(ContentService.MimeType.JSON);
    }
}

// ============================================
// MAIN FUNCTION - RUN THIS MANUALLY AFTER APPROVING PEOPLE
// ============================================
function processLGASelection() {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const verifiedSheet = ss.getSheetByName(VERIFIED_SHEET_NAME);
    const results = {};

    if (!verifiedSheet) {
        Logger.log(`Sheet '${VERIFIED_SHEET_NAME}' missing. Run setupSheets().`);
        return;
    }

    for (const lgaOrigin in LGA_SHEET_MAP) {
        const lgaSheetName = LGA_SHEET_MAP[lgaOrigin];
        const lgaSheet = ss.getSheetByName(lgaSheetName);
        results[lgaOrigin] = { approved: 0, skipped: 0, errors: [] };

        if (!lgaSheet) {
            results[lgaOrigin].errors.push('Sheet not found');
            continue;
        }

        const data = lgaSheet.getDataRange().getValues();
        if (data.length <= 1) continue; // Only header

        const header = data[0];
        const statusColIndex = header.length - 2;     // Column K
        const approvalColIndex = header.length - 1;   // Column L

        for (let i = 1; i < data.length; i++) {
            const row = data[i];
            const rowNum = i + 1;

            // Skip completely empty rows
            if (!row || row.filter(cell => cell !== '').length === 0) {
                continue;
            }

            // Safely extract values
            const timestamp       = getCellValue(row, 0);
            const fullName        = getCellValue(row, 1);
            const email           = getCellValue(row, 2);
            const phoneNumber     = getCellValue(row, 3);
            const community       = getCellValue(row, 4);
            const lga             = getCellValue(row, 5);
            const ageRange        = getCellValue(row, 6);
            const occupation      = getCellValue(row, 7);
            const reason          = getCellValue(row, 8);
            const attendanceMode  = getCellValue(row, 9);

            const statusK = getCellValue(row, statusColIndex, '').trim().toUpperCase();
            const statusL = getCellValue(row, approvalColIndex, '').trim().toUpperCase();

            const isApproved = /APPROVE?D?/i.test(statusK) || /APPROVE?D?/i.test(statusL);

            // === CRITICAL: Block invalid/missing email ===
            if (!email || !isValidEmail(email)) {
                lgaSheet.getRange(rowNum, approvalColIndex + 1).setValue('EMAIL ERROR - Invalid/Missing');
                results[lgaOrigin].errors.push(`Row ${rowNum}: Invalid email "${email}"`);
                results[lgaOrigin].skipped++;
                continue;
            }

            const cleanEmail = email.trim().toLowerCase();

            // Already verified?
            if (isEmailRegistered(cleanEmail, ss, VERIFIED_SHEET_NAME)) {
                lgaSheet.getRange(rowNum, approvalColIndex + 1).setValue('ALREADY VERIFIED');
                continue;
            }

            // Only process if approved
            if (!isApproved) continue;

            const uniqueCode = generateUniqueCode();

            // Add to Final Verified
            verifiedSheet.appendRow([
                uniqueCode,
                timestamp,
                fullName,
                email,
                phoneNumber,
                lga,
                community,
                ageRange,
                occupation,
                reason,
                attendanceMode,
                "Final Code Sent"
            ]);

            // Send email
            try {
                sendFinalCodeEmail(email, fullName, uniqueCode);
                lgaSheet.getRange(rowNum, approvalColIndex + 1).setValue('SENT: ' + uniqueCode);
                results[lgaOrigin].approved++;
                Logger.log(`Code ${uniqueCode} sent to ${email} (${fullName})`);
            } catch (err) {
                lgaSheet.getRange(rowNum, approvalColIndex + 1).setValue('EMAIL FAILED');
                results[lgaOrigin].errors.push(`Row ${rowNum}: Send failed - ${err.message}`);
                Logger.log(`Failed to send to ${email}: ${err.toString()}`);
            }
        }
    }

    Logger.log('Selection Complete: ' + JSON.stringify(results, null, 2));
}

// ============================================
// HELPER FUNCTIONS
// ============================================
function getCellValue(row, index, fallback = '') {
    if (!row || row.length <= index || row[index] === undefined || row[index] === null || row[index] === '') {
        return fallback;
    }
    return row[index].toString().trim();
}

function isEmailRegistered(email, ss, sheetName) {
    const sheet = ss.getSheetByName(sheetName);
    if (!sheet || sheet.getLastRow() <= 1) return false;

    const emailCol = sheetName === VERIFIED_SHEET_NAME ? 4 : 3; // D in Verified, C in others
    const values = sheet.getRange(2, emailCol, sheet.getLastRow() - 1, 1).getValues();
    const norm = email.toLowerCase();

    return values.some(row => row[0] && row[0].toString().trim().toLowerCase() === norm);
}

function isValidEmail(email) {
    const regex = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
    return regex.test(String(email).trim());
}

function generateUniqueCode() {
    return Math.floor(1000 + Math.random() * 9000).toString();
}

// ============================================
// EMAIL FUNCTIONS
// ============================================
function sendConfirmationEmail(email, fullName) {
    const subject = 'Registration Received - Event Submission';
    const body = `Dear ${fullName},\n\nThank you for registering! Your application is under review.\n\nYou will receive your unique 4-digit Attendance Code via email if selected.\n\nBest regards,\nEvent Team`;
    try {
        GmailApp.sendEmail(email, subject, body);
    } catch (e) {
        Logger.log(`Confirmation email failed for ${email}: ${e.toString()}`);
    }
}

function sendFinalCodeEmail(email, fullName, code) {
    const subject = 'Congratulations! Your Event Attendance Code is Here!';
    const htmlBody = `<!DOCTYPE html>...`; // ← Keep your full beautiful HTML here (same as before)

    // For brevity, I'm keeping the same HTML you already have
    // Just paste your original htmlBody string here:
    const fullHtmlBody = `
        <!DOCTYPE html>
        <html>...</html>
    `.replace(/\${fullName}/g, fullName).replace(/\${code}/g, code);

    GmailApp.sendEmail(email, subject, "", { htmlBody: fullHtmlBody });
}

// ============================================
// SETUP SHEETS (Run once)
// ============================================
function setupSheets() {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    
    // Pending Sheet
    let sheet = ss.getSheetByName(PENDING_SHEET_NAME);
    if (!sheet) {
        sheet = ss.insertSheet(PENDING_SHEET_NAME);
        sheet.appendRow(['Timestamp', 'Full Name', 'Email', 'Phone Number', 'Community', 'LGA of Origin', 'Age Range', 'Occupation/Business Interest', 'Why Attend Summit', 'Mode of Attendance', 'Status']);
        sheet.getRange(1, 1, 1, 11).setFontWeight('bold').setBackground('#ffc107');
    }

    // Verified Sheet
    sheet = ss.getSheetByName(VERIFIED_SHEET_NAME);
    if (!sheet) {
        sheet = ss.insertSheet(VERIFIED_SHEET_NAME);
        sheet.appendRow(['4-Digit Code', 'Timestamp', 'Full Name', 'Email', 'Phone Number', 'LGA of Origin', 'Community', 'Age Range', 'Occupation/Business Interest', 'Why Attend Summit', 'Mode of Attendance', 'Status']);
        sheet.getRange(1, 1, 1, 12).setFontWeight('bold').setBackground('#28a745').setFontColor('white');
    }

    // LGA Sheets
    const lgaHeader = ['Timestamp', 'Full Name', 'Email', 'Phone Number', 'Community', 'LGA of Origin', 'Age Range', 'Occupation/Business Interest', 'Why Attend Summit', 'Mode of Attendance', 'Status', 'Approval Status (Type: APPROVE or APPROVED)'];
    Object.values(LGA_SHEET_MAP).forEach(name => {
        sheet = ss.getSheetByName(name);
        if (!sheet) {
            sheet = ss.insertSheet(name);
            sheet.appendRow(lgaHeader);
            sheet.getRange(1, 1, 1, lgaHeader.length).setFontWeight('bold').setBackground('#007bff').setFontColor('white');
        }
    });

    Logger.log('Setup complete!');
}