/**
 * KIRA-KIRA MEMORIES BACKEND (Google Apps Script)
 * 
 * INSTRUCTIONS:
 * 1. Go to https://script.google.com/home/start
 * 2. Create a New Project.
 * 3. Copy-paste this entire code into 'Code.gs'.
 * 4. Run the 'setup()' function once to create the Sheet and Folder automatically.
 *    - View > Execution Transcript to see the IDs if needed, but they will be auto-saved to Script Properties.
 * 5. Deploy > New Deployment > Type: Web App.
 *    - Description: "Order API v1"
 *    - Execute as: "Me"
 *    - Who has access: "Anyone" (IMPORTANT!)
 * 6. Copy the "Web App URL" and paste it into your index.html (replace 'YOUR_GAS_URL_HERE').
 */

// --- CONFIGURATION ---
// You can manually set these, OR run setup() to generate them automatically.
var SPREADSHEET_ID = '1Y_vcNkp3OuBYzIXfaXAjuL54ZVijEWsDTQ0y1LYxhyo'; // Hardcoded from User URL
var DRIVE_FOLDER_ID = '1vYXKjhceWRAqlKnvxFgmt2HwmK8FIi4B'; // Hardcoded from User URL

function setup() {
    // 1. Create Spreadsheet (SKIP THIS IF YOU ALREADY HAVE IDs ABOVE)
    var ss = SpreadsheetApp.create("Kira-Kira Memories Database");
    var sheet = ss.getSheets()[0];
    sheet.setName("Orders");

    // Create Headers
    var headers = [
        "Timestamp",
        "Nama CPW & CPP",
        "WhatsApp",
        "Instagram",
        "Tanggal Event",
        "Jam Acara",
        "Jumlah Undangan",
        "Alamat",
        "Peta (Lat, Long)",
        "Maps URL",
        "Paket",
        "Jenis Foto",
        "Konsep",
        "Link Template Ref",
        "Link Bukti DP"
    ];
    sheet.appendRow(headers);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight("bold").setBackground("#d9e2ec");
    sheet.setFrozenRows(1);

    // 2. Create Drive Folder for Uploads
    var folder = DriveApp.createFolder("Kira-Kira Memories Uploads");
    folder.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

    // 3. Save IDs to Script Properties so the script remembers them
    PropertiesService.getScriptProperties().setProperties({
        'SPREADSHEET_ID': ss.getId(),
        'DRIVE_FOLDER_ID': folder.getId()
    });

    Logger.log("SETUP COMPLETE!");
    Logger.log("Spreadsheet ID: " + ss.getId());
    Logger.log("Folder ID: " + folder.getId());
    Logger.log("Spreadsheet URL: " + ss.getUrl());
}

function doPost(e) {
    var lock = LockService.getScriptLock();
    lock.tryLock(10000);

    try {
        console.log("---------------- START REQUEST ----------------");

        // Load IDs
        var props = PropertiesService.getScriptProperties().getProperties();
        var sheetId = SPREADSHEET_ID || props.SPREADSHEET_ID;
        var folderId = DRIVE_FOLDER_ID || props.DRIVE_FOLDER_ID;

        console.log("Sheet ID used: " + sheetId);
        console.log("Folder ID used: " + folderId);

        if (!sheetId || !folderId) {
            throw new Error("ID Spreadsheet atau Folder kosong. Pastikan sudah Run 'setup()'!");
        }

        var data = JSON.parse(e.postData.contents);
        console.log("Data Received for: " + data.nama);

        var folder = DriveApp.getFolderById(folderId);

        // Helper for File Naming
        function createFileName(date, name, type, originalName) {
            var extension = originalName.substring(originalName.lastIndexOf('.'));
            return date + " - " + name + " - " + type + extension;
        }

        // Handle Template Upload
        var templateLink = "-";
        if (data.file_template && data.file_template.data) {
            try {
                var blob = Utilities.newBlob(
                    Utilities.base64Decode(data.file_template.data),
                    data.file_template.type,
                    createFileName(data.tanggal, data.nama, "Template Reference", data.file_template.name)
                );
                var file = folder.createFile(blob);
                templateLink = file.getUrl();
                console.log("Template Uploaded: " + templateLink);
            } catch (err) {
                console.error("Error Uploading Template: " + err);
                templateLink = "Error: " + err.toString();
            }
        }

        // Handle Proof Upload
        var proofLink = "-";
        if (data.file_proof && data.file_proof.data) {
            try {
                var blob = Utilities.newBlob(
                    Utilities.base64Decode(data.file_proof.data),
                    data.file_proof.type,
                    createFileName(data.tanggal, data.nama, "Bukti Pembayaran", data.file_proof.name)
                );
                var file = folder.createFile(blob);
                proofLink = file.getUrl();
                console.log("Proof Uploaded: " + proofLink);
            } catch (err) {
                console.error("Error Uploading Proof: " + err);
                proofLink = "Error: " + err.toString();
            }
        }

        // Save to Sheet
        console.log("Attempting to open Spreadsheet...");
        try {
            var ss = SpreadsheetApp.openById(sheetId);
            var sheet = ss.getSheetByName("Orders");
            if (!sheet) {
                console.log("Sheet 'Orders' not found, using the first sheet available.");
                sheet = ss.getSheets()[0];
            }

            var rowData = [
                new Date(), // Timestamp Server
                data.nama,
                "'" + data.whatsapp,
                data.instagram,
                data.tanggal,
                data.jam,
                data.jumlah_undangan,
                data.alamat,
                (data.lokasi_peta ? (data.lokasi_peta.lat + ", " + data.lokasi_peta.long) : "-"),
                (data.lokasi_peta ? data.lokasi_peta.maps_url : "-"),
                data.paket,
                data.jenis_foto,
                data.konsep,
                templateLink,
                proofLink
            ];

            sheet.appendRow(rowData);
            console.log("Row appended successfully.");

        } catch (sheetErr) {
            throw new Error("Error Writing to Sheet: " + sheetErr.toString());
        }

        return ContentService.createTextOutput(JSON.stringify({
            status: "success",
            message: "Order recorded",
            row: sheet.getLastRow()
        })).setMimeType(ContentService.MimeType.JSON);

    } catch (error) {
        console.error("FATAL ERROR: " + error);
        return ContentService.createTextOutput(JSON.stringify({
            status: "error",
            message: error.toString()
        })).setMimeType(ContentService.MimeType.JSON);

    } finally {
        lock.releaseLock();
        console.log("---------------- END REQUEST ----------------");
    }
}
