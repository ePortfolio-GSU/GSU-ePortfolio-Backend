/*******************************************************
 * GSU AEGIS — LEARNER TRANSFER WORKFLOW
 * Secure transfer records and workflow history.
 *******************************************************/

const TRANSFER_WORKFLOW_CONFIG_ = {
    REQUESTS: "LearnerTransferWorkflow",
    HISTORY: "LearnerTransferHistory"
};


/**
 * Creates or validates a workflow sheet.
 * Existing records are never overwritten.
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

    if (sheet.getMaxColumns() < headers.length) {
        sheet.insertColumnsAfter(
            sheet.getMaxColumns(),
            headers.length - sheet.getMaxColumns()
        );
    }

    const existing = sheet.getRange(
        1, 1, 1, headers.length
    ).getDisplayValues()[0];

    headers.forEach((header, index) => {

        const currentHeader = String(
            existing[index] || ""
        ).trim();

        if (currentHeader === header) {
            return;
        }

        // Only permit a missing final header.
        if (
            !currentHeader &&
            index === headers.length - 1
        ) {

            // Never place a new header above existing data.
            if (sheet.getLastRow() > 1) {

                const columnData = sheet.getRange(
                    2,
                    index + 1,
                    sheet.getLastRow() - 1,
                    1
                ).getDisplayValues();

                const containsData = columnData.some(
                    cell => String(cell[0] || "").trim() !== ""
                );

                if (containsData) {
                    throw new Error(
                        "Transfer workflow schema conflict in " +
                        name +
                        ". The new column contains existing data."
                    );
                }
            }

            sheet.getRange(1, index + 1).setValue(header);
            existing[index] = header;
            return;
        }

        throw new Error(
            "Transfer workflow schema conflict in " +
            name + ". Expected: " + header
        );
    });

    return sheet;
}


/**
 * Transfer request records.
 */
function getTransferWorkflowRequestsSheet_() {

    return getTransferWorkflowSheet_(
        TRANSFER_WORKFLOW_CONFIG_.REQUESTS,
        [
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
            "ForwardedToRole"
        ]
    );
}


/**
 * Permanent chronological transfer history.
 */
function getTransferWorkflowHistorySheet_() {

    return getTransferWorkflowSheet_(
        TRANSFER_WORKFLOW_CONFIG_.HISTORY,
        [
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
        ]
    );
}


/**
 * Resolves the active Class Manager assigned to
 * the learner's current grade, class and stream.
 */
function getTransferClassManager_(learnerUsername) {

    const learner = getAcademicLearnerRecords_().find(
        item =>
            String(item.username).toLowerCase() ===
            String(learnerUsername).toLowerCase()
    );

    if (!learner) {
        throw new Error(
            "The learner has no active academic enrolment."
        );
    }

    const assignments = getAcademicTeacherAssignments_();

    const manager = assignments.find(item =>
        item.type === "CLASS_TEACHER" &&
        String(item.teacherUsername).trim() !== "" &&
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
            item.academicYear === learner.academicYear
        )
    );

    if (!manager) {
        throw new Error(
            "No active Class Manager is allocated to the learner's current class."
        );
    }

    return {
        username: manager.teacherUsername,
        grade: manager.grade,
        className: manager.className,
        stream: manager.stream,
        academicYear: manager.academicYear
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