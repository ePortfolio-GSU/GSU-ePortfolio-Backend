/************************************************
 * GSU AEGIS
 * AUDIT AND ACCOUNT INTEGRITY ENGINE
 ************************************************/


/************************************************
 * EXISTING AUDIT FUNCTIONS
 ************************************************/

function writeAuditLog(
    username,
    role,
    action,
    result,
    ipAddress,
    device
) {
    const sheet = getAuditSheet();

    sheet.appendRow([
        getCurrentTimestamp(),
        username,
        role,
        action,
        result,
        ipAddress || "",
        device || ""
    ]);
}


function logLogin(username, role, result) {
    writeAuditLog(
        username,
        role,
        "LOGIN",
        result,
        "",
        ""
    );
}


function logLogout(username, role) {
    writeAuditLog(
        username,
        role,
        "LOGOUT",
        "SUCCESS",
        "",
        ""
    );
}


function logPasswordChange(username, role) {
    writeAuditLog(
        username,
        role,
        "PASSWORD CHANGE",
        "SUCCESS",
        "",
        ""
    );
}


function logUserCreation(adminUser, role, createdUser) {
    writeAuditLog(
        adminUser,
        role,
        "CREATE USER",
        createdUser,
        "",
        ""
    );
}


function logAccountLock(username) {
    writeAuditLog(
        username,
        "",
        "ACCOUNT LOCKED",
        "LOCKED",
        "",
        ""
    );
}


/************************************************
 * INTEGRITY TIMESTAMP FORMATTER
 ************************************************/

function integrityTimestamp_(value) {
    if (!value) return "";

    if (value instanceof Date) {
        return isNaN(value.getTime())
            ? ""
            : value.toISOString();
    }

    const date = new Date(value);

    if (!isNaN(date.getTime())) {
        return date.toISOString();
    }

    return String(value);
}


/************************************************
 * AUDIT EVENT CLASSIFICATION
 ************************************************/

function classifyIntegrityEvent_(action, result) {
    const actionText = String(action || "").toUpperCase();
    const resultText = String(result || "").toUpperCase();

    if (
        /ROLE|PERMISSION|PRIVILEGE/.test(actionText)
    ) {
        return "ROLE_COMPLIANCE";
    }

    if (
        /LOCK|FAILED|DENIED|UNAUTHORIZED|SUSPICIOUS/.test(actionText) ||
        /FAILED|DENIED|LOCKED|UNAUTHORIZED/.test(resultText)
    ) {
        return "SECURITY_ALERT";
    }

    if (
        /LOGIN|LOGOUT|SESSION|ACCESS|AUTH/.test(actionText)
    ) {
        return "SYSTEM_ACCESS";
    }

    return "GENERAL_AUDIT";
}


/************************************************
 * ACCOUNT INTEGRITY DATA
 * ICT_ADMIN ONLY
 ************************************************/

function getAccountIntegrityData(request) {

    try {

        authorizeICTUserManagement_(request);

        /****************************************
         * READ ACCOUNT RECORDS
         ****************************************/

        const usersSheet = getUsersSheet();
        const userLastRow = usersSheet.getLastRow();

        const userRows = userLastRow >= 2
            ? usersSheet.getRange(2, 1, userLastRow - 1, 16).getValues()
            : [];

        const roleCounts = {};

        Object.values(ROLES).forEach(role => {
            roleCounts[role] = 0;
        });

        let activeAccounts = 0;
        let lockedAccounts = 0;
        let disabledAccounts = 0;

        const invalidRoleAccounts = [];
        const invalidStatusAccounts = [];
        const usernameOccurrences = {};

        const currentAccountRoles = {};

        userRows.forEach(row => {

            const username = String(row[1] || "").trim();
            const role = String(row[3] || "").trim();
            const status = String(row[6] || "").trim();

            const normalizedUsername = username.toLowerCase();

            if (normalizedUsername) {
                usernameOccurrences[normalizedUsername] =
                    (usernameOccurrences[normalizedUsername] || 0) + 1;

                currentAccountRoles[normalizedUsername] = role;
            }

            if (Object.prototype.hasOwnProperty.call(roleCounts, role)) {
                roleCounts[role]++;
            } else {
                invalidRoleAccounts.push({
                    username: username,
                    assignedRole: role || "NOT ASSIGNED"
                });
            }

            if (status === ACCOUNT_STATUS.ACTIVE) {
                activeAccounts++;
            } else if (status === ACCOUNT_STATUS.LOCKED) {
                lockedAccounts++;
            } else if (status === ACCOUNT_STATUS.DISABLED) {
                disabledAccounts++;
            } else {
                invalidStatusAccounts.push({
                    username: username,
                    assignedStatus: status || "NOT ASSIGNED"
                });
            }

        });

        const duplicateUsernames = Object.keys(usernameOccurrences)
            .filter(username => usernameOccurrences[username] > 1)
            .map(username => ({
                username: username,
                occurrences: usernameOccurrences[username]
            }));

        /****************************************
         * READ EXISTING AUDIT RECORDS
         ****************************************/

        const auditSheet = getAuditSheet();
        const auditLastRow = auditSheet.getLastRow();

        const auditRows = auditLastRow >= 2
            ? auditSheet.getRange(2, 1, auditLastRow - 1, 7).getValues()
            : [];

        let successfulLogins = 0;
        let failedLogins = 0;
        let lockoutEvents = 0;
        let logoutEvents = 0;
        let roleChangeEvents = 0;
        let accessEvents = 0;
        let securityAlertEvents = 0;

        const allEvents = auditRows.map(row => {

            const timestamp = integrityTimestamp_(row[0]);
            const username = String(row[1] || "");
            const role = String(row[2] || "");
            const action = String(row[3] || "");
            const result = String(row[4] || "");

            const eventType = classifyIntegrityEvent_(action, result);

            const actionText = action.toUpperCase();
            const resultText = result.toUpperCase();

            if (actionText === "LOGIN") {
                if (resultText === "SUCCESS") {
                    successfulLogins++;
                } else {
                    failedLogins++;
                }
            }

            if (actionText === "LOGOUT") {
                logoutEvents++;
            }

            if (
                actionText.includes("ACCOUNT LOCKED") ||
                actionText.includes("ACCOUNT_LOCKED")
            ) {
                lockoutEvents++;
            }

            if (/ROLE|PERMISSION|PRIVILEGE/.test(actionText)) {
                roleChangeEvents++;
            }

            if (eventType === "SYSTEM_ACCESS") {
                accessEvents++;
            }

            if (eventType === "SECURITY_ALERT") {
                securityAlertEvents++;
            }

            return {
                timestamp: timestamp,
                username: username,
                role: role,
                action: action,
                result: result,
                eventType: eventType,
                ipAddress: String(row[5] || ""),
                device: String(row[6] || "")
            };

        });

        /****************************************
         * ALL AUDIT EVENTS — NEWEST FIRST
         ****************************************/

        const recentEvents = allEvents
            .filter(event =>
                event.timestamp ||
                event.username ||
                event.action
            )
            .reverse();

        /****************************************
         * ALL SECURITY ALERT RECORDS
         ****************************************/

        const securityAlerts = recentEvents.filter(event =>
            event.eventType === "SECURITY_ALERT"
        );

        /****************************************
         * ROLE CHANGE DETAILS
         ****************************************/

        const roleChangeRecords = recentEvents
            .filter(event =>
                event.eventType === "ROLE_COMPLIANCE"
            )
            .map(event => {

                const action = String(event.action || "");
                const result = String(event.result || "");

                const changedMatch = action.match(
                    /^ROLE_CHANGED:\s*(.+)$/i
                );

                const assignedMatch = action.match(
                    /^ROLE_ASSIGNED:\s*(.+?)\s*->\s*(.+)$/i
                );

                let affectedAccount = "";
                let previousRole = "";
                let newRole = "";

                if (changedMatch) {

                    affectedAccount = changedMatch[1].trim();

                    const roleMatch = result.match(
                        /FROM:\s*(.+?)\s+TO:\s*(.+)$/i
                    );

                    if (roleMatch) {
                        previousRole = roleMatch[1].trim();
                        newRole = roleMatch[2].trim();
                    }

                } else if (assignedMatch) {

                    affectedAccount = assignedMatch[1].trim();
                    newRole = assignedMatch[2].trim();

                }

                return {
                    timestamp: event.timestamp,
                    administrator: event.username,
                    administratorRole: event.role,
                    affectedAccount: affectedAccount,
                    previousRole: previousRole,
                    newRole: newRole,
                    action: event.action,
                    result: event.result
                };

            });

        /****************************************
         * RESPONSE
         ****************************************/

        return {

            success: true,

            generatedAt: new Date().toISOString(),

            summary: {

                totalAccounts: userRows.length,
                activeAccounts: activeAccounts,
                lockedAccounts: lockedAccounts,
                disabledAccounts: disabledAccounts,
                invalidRoleAccounts: invalidRoleAccounts.length,
                invalidStatusAccounts: invalidStatusAccounts.length,
                duplicateUsernames: duplicateUsernames.length,
                totalAuditEvents: auditRows.length,
                successfulLogins: successfulLogins,
                failedLogins: failedLogins,
                lockoutEvents: lockoutEvents,
                logoutEvents: logoutEvents,
                roleChangeEvents: roleChangeEvents,
                accessEvents: accessEvents,
                securityAlertEvents: securityAlertEvents

            },

            roleCompliance: {

                roleCounts: roleCounts,
                invalidAccounts: invalidRoleAccounts,
                duplicateUsernames: duplicateUsernames,
                invalidStatusAccounts: invalidStatusAccounts,
                roleChangeEvents: roleChangeEvents,
                roleChangeRecords: roleChangeRecords

            },

            systemAccess: {

                successfulLogins: successfulLogins,
                failedLogins: failedLogins,
                logoutEvents: logoutEvents,

                // Preserve the total event count.
                accessEvents: accessEvents,

                // Return every recorded system access event.
                accessRecords: allEvents
                    .filter(event =>
                        event.eventType === "SYSTEM_ACCESS"
                    )
                    .reverse()

            },

            securityAlerts: securityAlerts,

            recentEvents: recentEvents,

            monitoringCoverage: {

                currentRoleAssignments: "AVAILABLE",

                historicalRoleChanges:
                    "AVAILABLE WHERE RECORDED IN AUDIT LOGS",

                loginMonitoring: "EXISTING LOGIN EVENTS",

                logoutMonitoring:
                    "ONLY AVAILABLE WHERE LOGOUT EVENTS WERE RECORDED",

                moduleAccessMonitoring: "NOT YET IMPLEMENTED",

                sessionCreationMonitoring:
                    "RECORDED FROM EVENT CAPTURE IMPLEMENTATION",

                sessionTerminationMonitoring:
                    "RECORDED WHEN SESSION EXISTS AT LOGOUT",

                sessionExpiryMonitoring: "NOT YET IMPLEMENTED",

                ipAndDeviceMonitoring:
                    "NOT YET AVAILABLE FROM CURRENT AUTHENTICATION FLOW"

            }

        };

    } catch (error) {

        console.error(
            "getAccountIntegrityData: " + error.message
        );

        return {
            success: false,
            message: error.message
        };

    }

}
/************************************************
 * GSU AEGIS
 * EVENT CAPTURE HELPERS
 ************************************************/

function recordIntegrityEvent_(
    username,
    role,
    action,
    result
) {
    try {
        writeAuditLog(
            username || "UNKNOWN",
            role || "UNKNOWN",
            action,
            result,
            "",
            ""
        );
    } catch (error) {
        console.error(
            "INTEGRITY EVENT CAPTURE ERROR: " + error.message
        );
    }
}


function logSessionCreated_(username, role) {
    recordIntegrityEvent_(
        username,
        role,
        "SESSION CREATED",
        "SUCCESS"
    );
}


function logSessionTerminated_(username, role) {
    recordIntegrityEvent_(
        username,
        role,
        "SESSION TERMINATED",
        "SUCCESS"
    );
}


function logAccessAttempt_(username, role, action, result) {
    const safeAction = String(action || "UNKNOWN")
        .replace(/[^a-zA-Z0-9_-]/g, "")
        .substring(0, 80);

    recordIntegrityEvent_(
        username,
        role,
        "ACCESS_ATTEMPT: " + (safeAction || "UNKNOWN"),
        result
    );
}