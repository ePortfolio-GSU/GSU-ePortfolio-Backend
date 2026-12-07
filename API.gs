/************************************************
 * GSU AEGIS
 * SECURE API ENGINE
 * GitHub <-> Google Apps Script
 ************************************************/

function doPost(e) {
    try {
        if (
            !e ||
            !e.postData ||
            typeof e.postData.contents !== "string" ||
            !e.postData.contents.trim()
        ) {
            return ContentService
                .createTextOutput(JSON.stringify({
                    success: false,
                    message: "Invalid request. Please try again."
                }))
                .setMimeType(ContentService.MimeType.JSON);
        }

        const request = JSON.parse(e.postData.contents);

        if (
            !request ||
            typeof request !== "object" ||
            Array.isArray(request)
        ) {
            return ContentService
                .createTextOutput(JSON.stringify({
                    success: false,
                    message: "Invalid request. Please try again."
                }))
                .setMimeType(ContentService.MimeType.JSON);
        }

        const result = bridge(request);

        return ContentService
            .createTextOutput(JSON.stringify(result))
            .setMimeType(ContentService.MimeType.JSON);

    } catch (error) {
        // Detailed exceptions remain in server-side execution logs.
        console.error("API request processing failure:", error);

        return ContentService
            .createTextOutput(JSON.stringify({
                success: false,
                message: "The request could not be completed. Please verify your details and try again."
            }))
            .setMimeType(ContentService.MimeType.JSON);
    }
}


function doGet() {
    return ContentService
        .createTextOutput(JSON.stringify({
            system: "GSU Embakasi Academy ePortfolio API",
            version: "3.0",
            status: "ONLINE"
        }))
        .setMimeType(ContentService.MimeType.JSON);
}