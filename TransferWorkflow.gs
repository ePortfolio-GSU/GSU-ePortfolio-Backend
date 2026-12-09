/*******************************************************
 * GSU AEGIS — LEARNER TRANSFER WORKFLOW
 * Stream transfer schema, allocation verification
 * and immutable workflow history.
 *******************************************************/

const TRANSFER_WORKFLOW_CONFIG_ = {
    REQUESTS: "LearnerTransferWorkflow",
    HISTORY: "LearnerTransferHistory"
};

const TRANSFER_REQUEST_HEADERS_ = [
    "TransferID",
    "Username",
    "FullName",
    "FromClass",
    "ToClass",
    "Reason",
    "Status",
    "RequestedBy",
    "RequestedByRole",
    "RequestedAt",
    "ClassManagerUsername",
    "ForwardedBy",
    "ForwardedByRole",
    "ForwardedAt",
    "DecisionBy",
    "DecisionRole",
    "DecisionAt",
    "DecisionNote",
    "ParentUsername",
    "LastUpdatedAt",
    "ForwardedToRole",
    "Grade",
    "FromStream",
    "ToStream",
    "ReceivingManagerUsername",
    "ReceivingManagerDecision",
    "ReceivingManagerNote",
    "ReceivingManagerDecisionAt",
    "FormerManagerUsername",
    "FormerManagerDecision",
    "FormerManagerNote",
    "FormerManagerDecisionAt",
    "CompletedAt"
];

const TRANSFER_HISTORY_HEADERS_ = [
    "EventID",
    "TransferID",
    "Username",
    "EventType",
    "PreviousStatus",
    "NewStatus",
    "Note",
    "ActorUsername",
    "ActorRole",
    "EventAt"
];


/**
 * Creates or validates a workflow sheet.
 * New columns are appended only; existing records
 * and existing column positions are preserved.
 */
function getTransferWorkflowSheet_(name, headers) {

    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    let sheet = ss.getSheetByName(name);

    if (!sheet) {
        sheet = ss.insertSheet(name);

        sheet.getRange(1, 1, 1, headers.length)
            .setValues([headers]);

        sheet.setFrozenRows(1);
        return sheet;
    }

    const existingColumnCount = Math.max(
        sheet.getLastColumn(),
        1
    );

    const existingHeaders = sheet.getRange(
        1,
        1,
        1,
        existingColumnCount
    ).getDisplayValues()[0].map(value =>
        String(value || "").trim()
    );

    for (let i = 0; i < Math.min(existingHeaders.length, headers.length); i++) {
        if (
            existingHeaders[i] &&
            existingHeaders[i] !== headers[i]
        ) {
            throw new Error(
                "Transfer workflow schema conflict in " +
                name + " at column " + (i + 1) +
                ". Expected " + headers[i] +
                " but found " + existingHeaders[i] + "."
            );
        }
    }

    const missingHeaders = [];

    for (let i = 0; i < headers.length; i++) {
        if (existingHeaders[i] === headers[i]) {
            continue;
        }

        if (existingHeaders[i]) {
            throw new Error(
                "Transfer workflow schema conflict in " +
                name + ". Existing column order cannot be changed."
            );
        }

        if (i < existingHeaders.length) {
            const columnData = sheet.getRange(
                2,
                i + 1,
                Math.max(sheet.getMaxRows() - 1, 1),
                1
            ).getDisplayValues();

            if (columnData.some(cell =>
                String(cell[0] || "").trim() !== ""
            )) {
                throw new Error(
                    "Cannot safely add " + headers[i] +
                    " because its destination column contains data."
                );
            }
        }

        missingHeaders.push({
            index: i,
            header: headers[i]
        });
    }

    if (missingHeaders.length) {

        const requiredColumns = headers.length;

        if (sheet.getMaxColumns() < requiredColumns) {
            sheet.insertColumnsAfter(
                sheet.getMaxColumns(),
                requiredColumns - sheet.getMaxColumns()
            );
        }

        missingHeaders.forEach(item => {
            sheet.getRange(1, item.index + 1)
                .setValue(item.header);
        });
    }

    sheet.setFrozenRows(1);
    return sheet;
}


/**
 * Transfer request records.
 */
function getTransferWorkflowRequestsSheet_() {
    return getTransferWorkflowSheet_(
        TRANSFER_WORKFLOW_CONFIG_.REQUESTS,
        TRANSFER_REQUEST_HEADERS_
    );
}


/**
 * Permanent chronological transfer history.
 */
function getTransferWorkflowHistorySheet_() {
    return getTransferWorkflowSheet_(
        TRANSFER_WORKFLOW_CONFIG_.HISTORY,
        TRANSFER_HISTORY_HEADERS_
    );
}


/**
 * Resolves the active Class Manager for a learner's
 * currently registered grade, class and stream.
 */
function getTransferClassManager_(learnerUsername) {

    const normalizedUsername = String(
        learnerUsername || ""
    ).trim().toLowerCase();

    const learner = getAcademicLearnerRecords_().find(
        item =>
            String(item.username || "").trim().toLowerCase() ===
            normalizedUsername
    );

    if (!learner) {
        throw new Error(
            "The learner has no active academic enrolment."
        );
    }

    const assignments = getAcademicTeacherAssignments_();

    const manager = assignments.find(item =>
        String(item.type || "").trim().toUpperCase() ===
            "CLASS_TEACHER" &&
        String(item.teacherUsername || "").trim() !== "" &&
        academicKey_(
            item.grade,
            item.className,
            item.stream
        ) === academicKey_(
            learner.grade,
            learner.className,
            learner.stream
        ) &&
        (
            !item.academicYear ||
            String(item.academicYear).trim() ===
                String(learner.academicYear).trim()
        )
    );

    if (!manager) {
        throw new Error(
            "No active Class Manager is allocated to the learner's current stream."
        );
    }

    return {
        username: String(manager.teacherUsername).trim(),
        grade: String(manager.grade || "").trim(),
        className: String(manager.className || "").trim(),
        stream: String(manager.stream || "").trim(),
        academicYear: String(manager.academicYear || "").trim()
    };
}


/**
 * Resolves the active Class Manager for a destination
 * stream within the learner's existing grade.
 */
function getTransferDestinationManager_(
    grade,
    className,
    stream,
    academicYear
) {

    const assignments = getAcademicTeacherAssignments_();

    const manager = assignments.find(item =>
        String(item.type || "").trim().toUpperCase() ===
            "CLASS_TEACHER" &&
        String(item.teacherUsername || "").trim() !== "" &&
        academicKey_(
            item.grade,
            item.className,
            item.stream
        ) === academicKey_(
            grade,
            className,
            stream
        ) &&
        (
            !item.academicYear ||
            String(item.academicYear).trim() ===
                String(academicYear || "").trim()
        )
    );

    if (!manager) {
        throw new Error(
            "No active Class Manager is allocated to the destination stream."
        );
    }

    return {
        username: String(manager.teacherUsername).trim(),
        grade: String(manager.grade || "").trim(),
        className: String(manager.className || "").trim(),
        stream: String(manager.stream || "").trim(),
        academicYear: String(manager.academicYear || "").trim()
    };
}


/**
 * Appends an immutable transfer history event.
 */
function appendTransferHistory_(
    transferId,
    username,
    eventType,
    previousStatus,
    newStatus,
    note,
    actorUsername,
    actorRole
) {

    const sheet = getTransferWorkflowHistorySheet_();

    sheet.appendRow([
        Utilities.getUuid(),
        transferId,
        username,
        eventType,
        previousStatus || "",
        newStatus || "",
        note || "",
        actorUsername,
        actorRole,
        new Date()
    ]);
}