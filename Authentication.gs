function authenticateUser(username, password) {

    // Normalize usernames only.
    // NEVER clean, trim or alter passwords.
    username = cleanInput(username);

    if (typeof password !== "string") {
        return {
            success: false,
            message: "Invalid password."
        };
    }

    const userCheck = validateUsername(username);

    if (!userCheck.valid) {
        return {
            success: false,
            message: userCheck.message
        };
    }

    const passCheck = validatePassword(password);

    if (!passCheck.valid) {
        return {
            success: false,
            message: passCheck.message
        };
    }

    ensureIdentitySchema_();

    const sheet = getUsersSheet();

    if (!sheet) {
        throw new Error("USERS sheet was not found.");
    }

    const data = sheet.getDataRange().getValues();

    for (let i = 1; i < data.length; i++) {

        const row = data[i];

        if (cleanInput(row[1]) !== username) {
            continue;
        }

        const storedHash = row[2];
        const role = cleanInput(row[3]);
        const fullName = row[4];
        const className = row[5];
        const status = cleanInput(row[6]);
        const verificationStatus = cleanInput(row[17]);

        if (
            verificationStatus !==
            IDENTITY_VERIFICATION_.VERIFIED
        ) {

            try {
                logLogin(
                    username,
                    role,
                    "LOGIN DENIED - ACCOUNT NOT VERIFIED"
                );
            } catch (auditError) {
                console.error(
                    "Login audit error: " + auditError.message
                );
            }

            return {
                success: false,
                message: "Your account is awaiting administrator verification. Please contact the school administration."
            };
        }

        if (status !== ACCOUNT_STATUS.ACTIVE) {

            try {
                logLogin(
                    username,
                    role,
                    "ACCOUNT NOT ACTIVE"
                );
            } catch (auditError) {
                console.error(
                    "Login audit error: " + auditError.message
                );
            }

            return {
                success: false,
                message: "Account is not active."
            };
        }

        const failedAttempts = Number(row[8]) || 0;

        // Verify the exact password entered by the user.
        if (!verifyPassword(password, storedHash)) {

            const nextAttempts = failedAttempts + 1;

            sheet.getRange(i + 1, 9)
                .setValue(nextAttempts);

            if (accountLocked(nextAttempts)) {

                sheet.getRange(i + 1, 7)
                    .setValue(ACCOUNT_STATUS.LOCKED);

                try {
                    logAccountLock(username);
                } catch (auditError) {
                    console.error(
                        "Account lock audit error: " +
                        auditError.message
                    );
                }
            }

            try {
                logLogin(username, role, "FAILED");
            } catch (auditError) {
                console.error(
                    "Login audit error: " + auditError.message
                );
            }

            return {
                success: false,
                message: "Invalid username or password."
            };
        }

        // Successful authentication.
        sheet.getRange(i + 1, 9).setValue(0);

        sheet.getRange(i + 1, 10)
            .setValue(getCurrentTimestamp());

        // Read the dedicated force-change marker in column V.
        const forcePasswordChange =
            row.length >= 22 &&
            String(row[21]).trim().toUpperCase() === "YES";

        try {
            logLogin(username, role, "SUCCESS");
        } catch (auditError) {
            console.error(
                "Successful login audit error: " +
                auditError.message
            );
        }

        // Create the authenticated session.
        const sessionToken = createUserSession(
            username,
            role
        );

        return {
            success: true,
            username: username,
            fullName: fullName,
            role: role,
            className: className,
            firstLogin: row[7],
            forcePasswordChange: forcePasswordChange,
            sessionToken: sessionToken
        };
    }

    try {
        logLogin(
            username,
            "UNKNOWN",
            "FAILED - UNKNOWN USERNAME"
        );
    } catch (auditError) {
        console.error(
            "Unknown-user audit error: " +
            auditError.message
        );
    }

    return {
        success: false,
        message: "Invalid username or password."
    };
}
/**
 * CHANGE USER PASSWORD
 * Updates the password hash, first-login flag,
 * and password-change timestamp.
 *
 * Access is authorized by the session checks
 * in Bridge.gs before this function is called.
 */
function authenticateUser(username, password) {

    username = cleanInput(username);
    password = cleanInput(password);

    const userCheck = validateUsername(username);

    if (!userCheck.valid) {
        return {
            success: false,
            message: userCheck.message
        };
    }

    const passCheck = validatePassword(password);

    if (!passCheck.valid) {
        return {
            success: false,
            message: passCheck.message
        };
    }
ensureIdentitySchema_();
    const sheet = getUsersSheet();

    if (!sheet) {
        return {
            success: false,
            message: "User database is unavailable."
        };
    }

    const lastRow = sheet.getLastRow();

    if (lastRow < 2) {
        return {
            success: false,
            message: "Invalid username or password."
        };
    }

    // Read only the user records and required identity columns.
    const data = sheet.getRange(
        2,
        1,
        lastRow - 1,
        Math.max(sheet.getLastColumn(), 22)
    ).getValues();

    for (let i = 0; i < data.length; i++) {

        const row = data[i];
        const dbUsername = cleanInput(row[1]);

        if (dbUsername.toLowerCase() !== username.toLowerCase()) {
            continue;
        }

        const storedHash = row[2];
        const role = cleanInput(row[3]);
        const fullName = row[4];
        const className = row[5];
        const status = cleanInput(row[6]);

        // Blank verification status is accepted for legacy accounts.
        const verificationStatus = cleanInput(row[17]);

        if (
            verificationStatus &&
            verificationStatus !== IDENTITY_VERIFICATION_.VERIFIED
        ) {
            logLogin(
                username,
                role,
                "LOGIN DENIED - ACCOUNT NOT VERIFIED"
            );

            return {
                success: false,
                message: "Your account is awaiting administrator verification. Please contact the school administration."
            };
        }

        if (status !== ACCOUNT_STATUS.ACTIVE) {

            logLogin(
                username,
                role,
                "ACCOUNT NOT ACTIVE"
            );

            return {
                success: false,
                message: "Account is not active."
            };
        }

        let failedAttempts = Number(row[8]) || 0;

        if (!verifyPassword(password, storedHash)) {

            failedAttempts++;

            sheet.getRange(i + 2, 9)
                .setValue(failedAttempts);

            if (accountLocked(failedAttempts)) {

                sheet.getRange(i + 2, 7)
                    .setValue(ACCOUNT_STATUS.LOCKED);

                logAccountLock(username);
            }

            logLogin(username, role, "FAILED");

            return {
                success: false,
                message: "Invalid username or password."
            };
        }

        sheet.getRange(i + 2, 9).setValue(0);

        sheet.getRange(i + 2, 10)
            .setValue(getCurrentTimestamp());

        logLogin(username, role, "SUCCESS");

        // Column V is the exclusive first-login password-change marker.
        // Existing accounts with a blank V value are treated as normal accounts.
        const forcePasswordChange =
            cleanInput(row[21]).toUpperCase() === "YES";

        return {
            success: true,
            username: username,
            fullName: fullName,
            role: role,
            className: className,
            firstLogin: forcePasswordChange ? "YES" : "NO",
            forcePasswordChange: forcePasswordChange,
            sessionToken: createUserSession(username, role)
        };
    }

    logLogin(
        username,
        "UNKNOWN",
        "FAILED - UNKNOWN USERNAME"
    );

    return {
        success: false,
        message: "Invalid username or password."
    };
}