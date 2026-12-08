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
/************************************************
 * FIRST-LOGIN / ACCOUNT PASSWORD CHANGE
 ************************************************/

function changePassword(username, newPassword) {

    let lock = null;

    try {

        const target = cleanInput(username);

        if (!target) {
            return {
                success: false,
                message: "Username is required."
            };
        }

        const passwordCheck = validatePassword(newPassword);

        if (!passwordCheck.valid) {
            return {
                success: false,
                message: passwordCheck.message
            };
        }

        lock = LockService.getScriptLock();
        lock.waitLock(15000);

        ensureIdentitySchema_();

        const sheet = getUsersSheet();

        if (!sheet) {
            throw new Error("USERS sheet was not found.");
        }

        const data = sheet.getDataRange().getValues();

        let targetRow = -1;
        let role = "";

        for (let i = 1; i < data.length; i++) {

            if (
                cleanInput(data[i][1]).toLowerCase() ===
                target.toLowerCase()
            ) {
                targetRow = i + 1;
                role = cleanInput(data[i][3]);
                break;
            }
        }

        if (targetRow === -1) {
            return {
                success: false,
                message: "User account was not found."
            };
        }

        const newHash = hashPassword(newPassword);

        // Update the password and clear both first-login
        // and forced-password-change indicators.
        sheet.getRange(targetRow, 3).setValue(newHash);
        sheet.getRange(targetRow, 8).setValue("NO");
        sheet.getRange(targetRow, 22).setValue("NO");

        SpreadsheetApp.flush();

        try {
            logPasswordChange(target, role);
        } catch (auditError) {
            console.error(
                "Password change audit error: " +
                auditError.message
            );
        }

        return {
            success: true,
            message: "Password changed successfully."
        };

    } catch (error) {

        console.error(
            "CHANGE PASSWORD ERROR: " + error.message
        );

        return {
            success: false,
            message: "Password change could not be completed. Please try again."
        };

    } finally {

        if (lock && lock.hasLock()) {
            lock.releaseLock();
        }
    }
}