/************************************************
 * GSU E-PORTFOLIO
 * SECURE USER MANAGEMENT
 ************************************************/


/************************************************
 * IDENTITY & ACCESS — AUTHORIZATION ENGINE
 ************************************************/

const IDENTITY_SCHOOL_ID_ = "GSU_Embakasi_Academy";

const IDENTITY_COLUMNS_ = {
    SCHOOL_ID: 17,
    VERIFICATION_STATUS: 18,
    VERIFIED_BY: 19,
    VERIFIED_BY_ROLE: 20,
    VERIFIED_ON: 21
};

const IDENTITY_VERIFICATION_ = {
    PENDING: "PENDING",
    VERIFIED: "VERIFIED"
};


/**
 * Adds identity metadata without altering A:P.
 * Existing accounts are preserved and grandfathered
 * as verified. Newly created accounts remain pending.
 */
function ensureIdentitySchema_() {

    const sheet = getUsersSheet();

    if (!sheet) {
        throw new Error("USERS sheet was not found.");
    }

    const requiredHeaders = [
        "SchoolID",
        "VerificationStatus",
        "VerifiedBy",
        "VerifiedByRole",
        "VerifiedOn",
        "ForcePasswordChange"
    ];

    const firstNewColumn = 17;
    const lastRequiredColumn = 22;
    const legacySchoolID = "GSU_EMBAKASI";

    if (sheet.getMaxColumns() < lastRequiredColumn) {
        sheet.insertColumnsAfter(
            sheet.getMaxColumns(),
            lastRequiredColumn - sheet.getMaxColumns()
        );
    }

    const existingHeaders = sheet.getRange(
        1,
        firstNewColumn,
        1,
        requiredHeaders.length
    ).getValues()[0];

    for (let i = 0; i < requiredHeaders.length; i++) {

        const existing = cleanInput(existingHeaders[i]);

        if (existing && existing !== requiredHeaders[i]) {
            throw new Error(
                "Identity schema conflict at column " +
                (firstNewColumn + i) +
                ". Expected " + requiredHeaders[i] + "."
            );
        }

        if (!existing) {
            sheet.getRange(1, firstNewColumn + i)
                .setValue(requiredHeaders[i]);
        }
    }

    const lastRow = sheet.getLastRow();

    if (lastRow < 2) return;

    const metadataRange = sheet.getRange(
        2,
        firstNewColumn,
        lastRow - 1,
        requiredHeaders.length
    );

    const metadata = metadataRange.getValues();
    let changed = false;

    metadata.forEach(row => {

        const currentSchoolID = cleanInput(row[0]);

        if (!currentSchoolID || currentSchoolID === legacySchoolID) {
            row[0] = IDENTITY_SCHOOL_ID_;
            changed = true;
        }

        if (!cleanInput(row[1])) {
            row[1] = IDENTITY_VERIFICATION_.VERIFIED;
            changed = true;
        }

        // Existing accounts must never be forced to change passwords.
        if (!cleanInput(row[5])) {
            row[5] = "NO";
            changed = true;
        }
    });

    if (changed) {
        metadataRange.setValues(metadata);
    }
}


/**
 * Authenticates an administrative session.
 */
function authorizeIdentityAdmin_(request, allowedRoles) {

    const action = request && request.action
        ? request.action
        : "UNKNOWN";

    if (!request || !request.sessionToken) {
        logAccessAttempt_("UNKNOWN", "UNKNOWN", action, "DENIED");
        throw new Error("Authentication required.");
    }

    const session = getVerifiedSession(request.sessionToken);

    if (!session) {
        logAccessAttempt_("UNKNOWN", "UNKNOWN", action, "DENIED");
        throw new Error("Access denied. Session expired or invalid.");
    }

    if (!allowedRoles.includes(session.role)) {
        logAccessAttempt_(
            session.username,
            session.role,
            action,
            "DENIED"
        );

        throw new Error("Access denied.");
    }

    logAccessAttempt_(
        session.username,
        session.role,
        action,
        "SUCCESS"
    );

    return session;
}


function authorizeICTUserManagement_(request) {
    return authorizeIdentityAdmin_(request, [ROLES.ICT_ADMIN]);
}


function authorizeSchoolUserManagement_(request) {
    return authorizeIdentityAdmin_(request, [ROLES.SCHOOL_ADMIN]);
}


function authorizeIdentityManagement_(request) {
    return authorizeIdentityAdmin_(
        request,
        [ROLES.ICT_ADMIN, ROLES.SCHOOL_ADMIN]
    );
}


/************************************************
 * INTERNAL ACCOUNT CREATION
 ************************************************/

function createUser_(userData, createdBy) {

    if (
        !userData ||
        typeof userData !== "object" ||
        Array.isArray(userData)
    ) {
        throw new Error("Invalid account information.");
    }

    const username = cleanInput(userData.username);
    const fullName = cleanInput(userData.fullName);
    const className = cleanInput(userData.className);
    const role = cleanInput(userData.role);

    const usernameValidation = validateUsername(username);

    if (!usernameValidation.valid) {
        throw new Error(usernameValidation.message);
    }

    if (!fullName || fullName.length > 100) {
        throw new Error("Enter a valid full name.");
    }

    if (username.length > 60 || className.length > 60) {
        throw new Error("Account information exceeds permitted length.");
    }

    if (!VALID_ROLES.includes(role)) {
        throw new Error("Invalid account role.");
    }

    const lock = LockService.getScriptLock();
    lock.waitLock(15000);

    try {

        ensureIdentitySchema_();

        const sheet = getUsersSheet();
        const data = sheet.getDataRange().getValues();

        for (let i = 1; i < data.length; i++) {

            if (
                cleanInput(data[i][1]).toLowerCase() ===
                username.toLowerCase()
            ) {
                throw new Error("Username already exists.");
            }
        }

        const password = generateTemporaryPassword();
        const createdOn = getCurrentTimestamp();

        sheet.appendRow([
            generateUserID(),                 // A: UserID
            username,                         // B: Username
            hashPassword(password),           // C: Password
            role,                             // D: Role
            fullName,                         // E: FullName
            className,                        // F: Class
            ACCOUNT_STATUS.ACTIVE,            // G: Status
            "YES",                            // H: FirstLogin
            0,                                // I: FailedAttempts
            "",                               // J: LastLogin
            "NO",                             // K: PasswordReset
            "",                               // L
            "YES",                            // M: PasswordChangedOn
            createdOn,                        // N: CreatedOn
            createdBy,                        // O: CreatedBy
            "",                               // P
            IDENTITY_SCHOOL_ID_,              // Q: SchoolID
            IDENTITY_VERIFICATION_.VERIFIED,  // R: VerificationStatus
            createdBy,                        // S: VerifiedBy
            ROLES.ICT_ADMIN,                  // T: VerifiedByRole
            createdOn,                        // U: VerifiedOn
            "YES"                             // V: ForcePasswordChange
        ]);

        SpreadsheetApp.flush();

        writeAuditLog(
            createdBy,
            ROLES.ICT_ADMIN,
            "USER_CREATED: " + username,
            "SUCCESS",
            "",
            ""
        );

        writeAuditLog(
            createdBy,
            ROLES.ICT_ADMIN,
            "ROLE_ASSIGNED: " + username + " -> " + role,
            "SUCCESS",
            "",
            ""
        );

        writeAuditLog(
            createdBy,
            ROLES.ICT_ADMIN,
            "ACCOUNT_VERIFIED: " + username,
            "SUCCESS",
            "",
            ""
        );

        return {
            success: true,
            username: username,
            verificationStatus: IDENTITY_VERIFICATION_.VERIFIED,
            firstLogin: "YES",
            forcePasswordChange: true,
            temporaryPassword: password,
            message: "Account created and verified. The user must change the temporary password during the first login."
        };

    } finally {
        lock.releaseLock();
    }
}


/************************************************
 * INTERNAL PASSWORD RESET
 ************************************************/

function resetPassword_(
    username,
    administrator,
    administratorRole
) {

    const target = cleanInput(username);
    const administratorName = cleanInput(administrator);

    administratorRole = administratorRole || ROLES.ICT_ADMIN;

    if (!target) {
        throw new Error("Username is required.");
    }

    if (!administratorName) {
        throw new Error("Administrator identity is required.");
    }

    const lock = LockService.getScriptLock();
    lock.waitLock(15000);

    try {

        const sheet = getUsersSheet();
        const data = sheet.getDataRange().getValues();

        for (let i = 1; i < data.length; i++) {

            if (
                cleanInput(data[i][1]).toLowerCase() ===
                target.toLowerCase()
            ) {

                const role = cleanInput(data[i][3]);

                if (
                    role === ROLES.ICT_ADMIN &&
                    target.toLowerCase() ===
                    administratorName.toLowerCase()
                ) {
                    throw new Error(
                        "Use a separate administrator recovery procedure for your own account."
                    );
                }

                const temporaryPassword = generateTemporaryPassword();

                sheet.getRange(i + 1, 3)
                    .setValue(hashPassword(temporaryPassword));

                sheet.getRange(i + 1, 8).setValue("YES");
                sheet.getRange(i + 1, 9).setValue(0);

                writeAuditLog(
                    administratorName,
                    administratorRole,
                    "PASSWORD_RESET: " + target,
                    "SUCCESS",
                    "",
                    ""
                );

                return {
                    success: true,
                    username: target,
                    temporaryPassword: temporaryPassword,
                    message: "Password reset. Change required at next login."
                };
            }
        }

        throw new Error("User not found.");

    } finally {
        lock.releaseLock();
    }
}


/************************************************
 * INTERNAL ACCOUNT STATUS UPDATE
 ************************************************/

function updateAccountStatus_(username, status, administrator) {

    const target = cleanInput(username);
    const administratorName = cleanInput(administrator);

    const allowedStatuses = [
        ACCOUNT_STATUS.ACTIVE,
        ACCOUNT_STATUS.LOCKED,
        ACCOUNT_STATUS.DISABLED
    ];

    if (!target) {
        throw new Error("Username is required.");
    }

    if (!allowedStatuses.includes(status)) {
        throw new Error("Invalid account status.");
    }

    const lock = LockService.getScriptLock();
    lock.waitLock(15000);

    try {

        const sheet = getUsersSheet();
        const data = sheet.getDataRange().getValues();

        let targetRow = -1;
        let targetRole = "";

        for (let i = 1; i < data.length; i++) {

            if (
                cleanInput(data[i][1]).toLowerCase() ===
                target.toLowerCase()
            ) {
                targetRow = i + 1;
                targetRole = cleanInput(data[i][3]);
                break;
            }
        }

        if (targetRow === -1) {
            throw new Error("User not found.");
        }

        if (
            target.toLowerCase() === administratorName.toLowerCase() &&
            status !== ACCOUNT_STATUS.ACTIVE
        ) {
            throw new Error(
                "You cannot disable or lock your own administrator account."
            );
        }

        if (
            targetRole === ROLES.ICT_ADMIN &&
            status !== ACCOUNT_STATUS.ACTIVE
        ) {
            const activeAdmins = data.slice(1).filter(row =>
                cleanInput(row[3]) === ROLES.ICT_ADMIN &&
                cleanInput(row[6]) === ACCOUNT_STATUS.ACTIVE
            );

            if (activeAdmins.length <= 1) {
                throw new Error(
                    "The last active ICT administrator cannot be locked or disabled."
                );
            }
        }

        const previousStatus = cleanInput(data[targetRow - 1][6]);

        if (previousStatus === status) {
            return {
                success: true,
                message: "Account already has this status."
            };
        }

        sheet.getRange(targetRow, 7).setValue(status);

        writeAuditLog(
            administratorName,
            ROLES.ICT_ADMIN,
            "ACCOUNT_STATUS_CHANGED: " + target +
            " FROM " + previousStatus + " TO " + status,
            "SUCCESS",
            "",
            ""
        );

        return {
            success: true,
            message: "Account status updated successfully."
        };

    } finally {
        lock.releaseLock();
    }
}


/************************************************
 * INTERNAL ROLE CHANGE
 ************************************************/

function updateAccountRole_(username, newRole, administrator) {

    const target = cleanInput(username);
    const role = cleanInput(newRole);
    const administratorName = cleanInput(administrator);

    if (!target) {
        throw new Error("Username is required.");
    }

    if (!VALID_ROLES.includes(role)) {
        throw new Error("Invalid account role.");
    }

    if (target.toLowerCase() === administratorName.toLowerCase()) {
        throw new Error("You cannot change your own administrator role.");
    }

    const lock = LockService.getScriptLock();
    lock.waitLock(15000);

    try {

        const sheet = getUsersSheet();
        const data = sheet.getDataRange().getValues();

        let targetRow = -1;
        let previousRole = "";
        let targetStatus = "";

        for (let i = 1; i < data.length; i++) {

            if (
                cleanInput(data[i][1]).toLowerCase() ===
                target.toLowerCase()
            ) {
                targetRow = i + 1;
                previousRole = cleanInput(data[i][3]);
                targetStatus = cleanInput(data[i][6]);
                break;
            }
        }

        if (targetRow === -1) {
            throw new Error("User not found.");
        }

        if (previousRole === role) {
            return {
                success: true,
                message: "Account already has this role."
            };
        }

        if (
            previousRole === ROLES.ICT_ADMIN &&
            targetStatus === ACCOUNT_STATUS.ACTIVE &&
            role !== ROLES.ICT_ADMIN
        ) {
            const activeAdmins = data.slice(1).filter(row =>
                cleanInput(row[3]) === ROLES.ICT_ADMIN &&
                cleanInput(row[6]) === ACCOUNT_STATUS.ACTIVE
            );

            if (activeAdmins.length <= 1) {
                throw new Error(
                    "The last active ICT administrator cannot be demoted."
                );
            }
        }

        sheet.getRange(targetRow, 4).setValue(role);

        writeAuditLog(
            administratorName,
            ROLES.ICT_ADMIN,
            "ROLE_CHANGED: " + target,
            "FROM: " + previousRole + " TO: " + role,
            "",
            ""
        );

        return {
            success: true,
            username: target,
            previousRole: previousRole,
            newRole: role,
            message: "Account role updated successfully."
        };

    } finally {
        lock.releaseLock();
    }
}

/************************************************
 * LEARNER PROFILE — RESPONSE SHEET INTEGRATION
 ************************************************/

const LEARNER_PROFILE_CONFIG_ = {
    SPREADSHEET_ID: "1z0XI75K5L-Uh1rxG5hg0dVzBoKVudwUZJmiKxovl5_8",
    RESPONSE_SHEET_GID: 1852896170
};


/**
 * Builds a learner profile index using the exact
 * Assessment Number submitted through the profile form.
 * The latest matching submission is retained.
 */
function getLearnerProfileIndex_() {

    const profileIndex = {};

    try {

        const spreadsheet = SpreadsheetApp.openById(
            LEARNER_PROFILE_CONFIG_.SPREADSHEET_ID
        );

        const sheet = spreadsheet.getSheets().find(
            item => item.getSheetId() ===
                LEARNER_PROFILE_CONFIG_.RESPONSE_SHEET_GID
        );

        if (!sheet) {
            throw new Error("Learner profile response sheet not found.");
        }

        const values = sheet.getDataRange().getDisplayValues();

        if (values.length < 2) return profileIndex;

        const headers = {};

        values[0].forEach((header, index) => {
            headers[String(header || "").trim().toLowerCase()] = index;
        });

        const requiredColumns = {
            assessmentNumber: "assessment number",
            fullName: "learner's full name",
            dateOfBirth: "date of birth",
            grade: "grade",
            classStream: "class/stream",
            profilePhoto: "profile photo",
            talent: "talent/interests",
            career: "career aspirations",
            aboutMe: "about me",
            guardianName: "parent/guardian name",
            guardianPhone: "parent/guardian phone number"
        };

        const columns = {};

        Object.keys(requiredColumns).forEach(key => {
            columns[key] = headers[requiredColumns[key]];
        });

        if (columns.assessmentNumber === undefined) {
            throw new Error("Assessment Number column not found.");
        }

        for (let i = 1; i < values.length; i++) {

            const row = values[i];

            const assessmentNumber = String(
                row[columns.assessmentNumber] || ""
            ).trim().toLowerCase();

            if (!assessmentNumber) continue;

            profileIndex[assessmentNumber] = {
                assessmentNumber: row[columns.assessmentNumber] || "",
                fullName: row[columns.fullName] || "",
                dateOfBirth: row[columns.dateOfBirth] || "",
                grade: row[columns.grade] || "",
                classStream: row[columns.classStream] || "",
                profilePhoto: row[columns.profilePhoto] || "",
                talent: row[columns.talent] || "",
                careerAspirations: row[columns.career] || "",
                aboutMe: row[columns.aboutMe] || "",
                guardianName: row[columns.guardianName] || "",
                guardianPhone: row[columns.guardianPhone] || ""
            };
        }

    } catch (error) {
        console.error(
            "getLearnerProfileIndex_: " + error.message
        );
    }

    return profileIndex;
}


/************************************************
 * IDENTITY & ACCESS — MANAGED USERS API
 ************************************************/

function getManagedUsers(request) {

    try {

        authorizeICTUserManagement_(request);
        ensureIdentitySchema_();

        const sheet = getUsersSheet();
        const lastRow = sheet.getLastRow();

        if (lastRow < 2) {
            return {
                success: true,
                users: []
            };
        }

        const rows = sheet.getRange(
            2, 1, lastRow - 1, 21
        ).getValues();

        const onlineUsernames = getOnlineUsernames_();
        const learnerProfiles = getLearnerProfileIndex_();

        const users = rows
            .filter(row => cleanInput(row[1]))
            .map(row => {

                const username = String(row[1] || "");
                const role = String(row[3] || "");

                const learnerProfile = role === ROLES.LEARNER
                    ? learnerProfiles[username.trim().toLowerCase()] || null
                    : null;

                return {
                    username: username,
                    role: role,
                    fullName: String(row[4] || ""),
                    className: String(row[5] || ""),
                    status: String(row[6] || ""),
                    firstLogin: String(row[7] || ""),
                    lastLogin: row[9] instanceof Date
                        ? row[9].toISOString()
                        : String(row[9] || ""),
                    isOnline: onlineUsernames.has(username),
                    schoolId: String(row[16] || ""),
                    verificationStatus: String(row[17] || ""),
                    profilePhoto: learnerProfile
                        ? learnerProfile.profilePhoto
                        : "",
                    learnerProfile: learnerProfile
                };
            });

        return {
            success: true,
            users: users
        };

    } catch (error) {

        console.error("getManagedUsers: " + error.message);

        return {
            success: false,
            message: error.message
        };
    }
}


function getSchoolManagedUsers(request) {

    try {

        authorizeSchoolUserManagement_(request);
        ensureIdentitySchema_();

        const sheet = getUsersSheet();
        const lastRow = sheet.getLastRow();

        if (lastRow < 2) {
            return { success: true, users: [] };
        }

        const rows = sheet.getRange(
            2, 1, lastRow - 1, 21
        ).getValues();

        const onlineUsernames = getOnlineUsernames_();

        const permittedRoles = [
            ROLES.TEACHER,
            ROLES.LEARNER,
            ROLES.PARENT
        ];

        const users = rows
            .filter(row =>
                cleanInput(row[1]) &&
                cleanInput(row[16]) === IDENTITY_SCHOOL_ID_ &&
                permittedRoles.includes(cleanInput(row[3]))
            )
            .map(row => {

                const username = String(row[1] || "");

                return {
                    username: username,
                    role: String(row[3] || ""),
                    fullName: String(row[4] || ""),
                    className: String(row[5] || ""),
                    status: String(row[6] || ""),
                    firstLogin: String(row[7] || ""),
                    lastLogin: row[9] instanceof Date
                        ? row[9].toISOString()
                        : String(row[9] || ""),
                    isOnline: onlineUsernames.has(username),
                    verificationStatus: String(row[17] || "")
                };
            });

        return { success: true, users: users };

    } catch (error) {

        console.error("getSchoolManagedUsers: " + error.message);

        return {
            success: false,
            message: error.message
        };
    }
}

/************************************************
 * ROLE-BASED USER PROFILE SYSTEM
 * Secure profile viewing, editing and relationships
 ************************************************/

const USER_PROFILE_CONFIG_ = {
    SHEET_NAME: "UserProfiles",
    HEADERS: [
        "Username",
        "Role",
        "LinkedLearnerUsername",
        "ProfileData",
        "UpdatedBy",
        "UpdatedAt"
    ],
    MAX_FIELD_LENGTH: 2000
};


/**
 * Creates or validates the dedicated profile storage.
 * Authentication data remains in the existing USERS sheet.
 */
function getUserProfilesSheet_() {

    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    let sheet = ss.getSheetByName(
        USER_PROFILE_CONFIG_.SHEET_NAME
    );

    if (!sheet) {
        sheet = ss.insertSheet(
            USER_PROFILE_CONFIG_.SHEET_NAME
        );
    }

    const headers = USER_PROFILE_CONFIG_.HEADERS;

    if (sheet.getLastRow() === 0) {
        sheet.getRange(1, 1, 1, headers.length)
            .setValues([headers]);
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
        if (String(existing[index] || "").trim() !== header) {
            throw new Error(
                "UserProfiles schema conflict at column " +
                (index + 1) + ". Expected " + header + "."
            );
        }
    });

    return sheet;
}


/**
 * Reads profile storage into a username-indexed object.
 */
function getUserProfileStorageIndex_() {

    const sheet = getUserProfilesSheet_();
    const values = sheet.getDataRange().getValues();
    const index = {};

    for (let i = 1; i < values.length; i++) {

        const username = cleanInput(values[i][0])
            .toLowerCase();

        if (!username) continue;

        let profileData = {};

        try {
            profileData = values[i][3]
                ? JSON.parse(String(values[i][3]))
                : {};
        } catch (error) {
            console.error(
                "Invalid profile data for " + username
            );
        }

        index[username] = {
            rowNumber: i + 1,
            role: cleanInput(values[i][1]),
            linkedLearnerUsername: cleanInput(values[i][2]),
            profileData: profileData &&
                typeof profileData === "object" &&
                !Array.isArray(profileData)
                    ? profileData
                    : {}
        };
    }

    return index;
}


/**
 * Reads the authoritative USERS records.
 * Password hashes and security fields are never returned.
 */
function getUserProfileAccounts_() {

    ensureIdentitySchema_();

    const sheet = getUsersSheet();
    const lastRow = sheet.getLastRow();

    if (lastRow < 2) return [];

    const rows = sheet.getRange(
        2, 1, lastRow - 1, 21
    ).getValues();

    return rows
        .filter(row => cleanInput(row[1]))
        .map(row => ({
            username: cleanInput(row[1]),
            role: cleanInput(row[3]),
            fullName: cleanInput(row[4]),
            className: cleanInput(row[5]),
            schoolId: cleanInput(row[16])
        }));
}


/**
 * Combines account data, learner registration data
 * and saved profile updates.
 */
function buildUserProfileRecord_(
    account,
    storageIndex,
    learnerIndex
) {

    const key = account.username.toLowerCase();
    const stored = storageIndex[key] || {};
    const saved = stored.profileData || {};

    const learner = account.role === ROLES.LEARNER
        ? learnerIndex[key] || {}
        : {};

    const profile = Object.assign(
        {},
        learner,
        saved
    );

    // The USERS record remains authoritative for full name.
    profile.fullName = account.fullName;

    return {
        username: account.username,
        role: account.role,
        fullName: account.fullName,
        className: account.className,
        profile: profile,
        linkedLearnerUsername:
            stored.linkedLearnerUsername || ""
    };
}


/**
 * Determines whether a viewer may inspect a target profile.
 */
function canViewUserProfile_(
    viewer,
    target,
    storageIndex
) {

    if (!viewer || !target) return false;

    const viewerUsername = viewer.username.toLowerCase();
    const targetUsername = target.username.toLowerCase();

    if (viewer.role === ROLES.ICT_ADMIN) {
        return true;
    }

    if (viewerUsername === targetUsername) {
        return true;
    }

    if (viewer.role === ROLES.SCHOOL_ADMIN) {
        return target.role !== ROLES.ICT_ADMIN;
    }

    if (viewer.role === ROLES.TEACHER) {
        return [
            ROLES.TEACHER,
            ROLES.LEARNER,
            ROLES.PARENT
        ].includes(target.role);
    }

    if (viewer.role === ROLES.LEARNER) {

        if (target.role === ROLES.LEARNER) {
            return true;
        }

        if (target.role === ROLES.PARENT) {
            const parentRecord =
                storageIndex[targetUsername];

            return !!parentRecord &&
                parentRecord.linkedLearnerUsername
                    .toLowerCase() === viewerUsername;
        }

        return false;
    }

    if (viewer.role === ROLES.PARENT) {

        if (target.role !== ROLES.LEARNER) {
            return false;
        }

        const parentRecord =
            storageIndex[viewerUsername];

        return !!parentRecord &&
            parentRecord.linkedLearnerUsername
                .toLowerCase() === targetUsername;
    }

    return false;
}


/**
 * Returns one profile and the related profiles the
 * signed-in user is authorised to view.
 *
 * Request:
 * {
 *   action: "getUserProfile",
 *   sessionToken: "...",
 *   username: "optional target username"
 * }
 */
function getUserProfile(request) {

    try {

        request = request || {};

        const session = getVerifiedSession(
            request.sessionToken
        );

        if (!session) {
            throw new Error(
                "Session expired. Please sign in again."
            );
        }

        const accounts = getUserProfileAccounts_();
        const storageIndex =
            getUserProfileStorageIndex_();
        const learnerIndex =
            getLearnerProfileIndex_();

        const viewer = {
            username: session.username,
            role: session.role
        };

        const targetUsername = cleanInput(
            request.username || session.username
        ).toLowerCase();

        const targetAccount = accounts.find(
            account =>
                account.username.toLowerCase() ===
                targetUsername
        );

        if (!targetAccount) {
            throw new Error("User profile was not found.");
        }

        if (!canViewUserProfile_(
            viewer,
            targetAccount,
            storageIndex
        )) {
            logAccessAttempt_(
                session.username,
                session.role,
                "getUserProfile",
                "DENIED"
            );

            throw new Error(
                "You are not authorised to view this profile."
            );
        }

        const targetProfile = buildUserProfileRecord_(
            targetAccount,
            storageIndex,
            learnerIndex
        );

        const relatedProfiles = accounts
            .filter(account =>
                account.username.toLowerCase() !==
                    targetUsername &&
                canViewUserProfile_(
                    viewer,
                    account,
                    storageIndex
                )
            )
            .map(account =>
                buildUserProfileRecord_(
                    account,
                    storageIndex,
                    learnerIndex
                )
            );

        return {
            success: true,
            profile: targetProfile,
            relatedProfiles: relatedProfiles,
            canEdit: (
                session.role === ROLES.ICT_ADMIN ||
                session.username.toLowerCase() ===
                    targetUsername
            ),
            isICTAdmin:
                session.role === ROLES.ICT_ADMIN
        };

    } catch (error) {

        console.error(
            "getUserProfile: " + error.message
        );

        return {
            success: false,
            message: error.message
        };
    }
}


/**
 * Saves permitted profile fields.
 *
 * All users may update their own profile.
 * ICT Admin may update any user's profile.
 * Only ICT Admin may establish Parent-Learner links.
 *
 * Passwords, roles, permissions and account status
 * are deliberately excluded from this function.
 */
function saveUserProfile(request) {

    const lock = LockService.getScriptLock();

    try {

        request = request || {};

        const session = getVerifiedSession(
            request.sessionToken
        );

        if (!session) {
            throw new Error(
                "Session expired. Please sign in again."
            );
        }

        const targetUsername = cleanInput(
            request.username || session.username
        );

        if (!targetUsername) {
            throw new Error("Target username is required.");
        }

        const isICTAdmin =
            session.role === ROLES.ICT_ADMIN;

        if (
            !isICTAdmin &&
            targetUsername.toLowerCase() !==
                session.username.toLowerCase()
        ) {
            throw new Error(
                "You may only update your own profile."
            );
        }

        const submittedProfile = request.profile;

        if (
            !submittedProfile ||
            typeof submittedProfile !== "object" ||
            Array.isArray(submittedProfile)
        ) {
            throw new Error("Invalid profile information.");
        }

        lock.waitLock(15000);

        const accounts = getUserProfileAccounts_();

        const targetAccount = accounts.find(
            account =>
                account.username.toLowerCase() ===
                targetUsername.toLowerCase()
        );

        if (!targetAccount) {
            throw new Error("User account was not found.");
        }

        const commonFields = [
            "fullName",
            "profilePhoto",
            "aboutMe"
        ];

        const learnerFields = [
            "dateOfBirth",
            "grade",
            "classStream",
            "talent",
            "careerAspirations",
            "guardianName",
            "guardianPhone"
        ];

        const allowedFields = isICTAdmin
            ? commonFields.concat(learnerFields)
            : targetAccount.role === ROLES.LEARNER
                ? commonFields.concat(learnerFields)
                : commonFields;

        const currentIndex =
            getUserProfileStorageIndex_();

        const key = targetUsername.toLowerCase();
        const existing = currentIndex[key] || {
            rowNumber: 0,
            role: targetAccount.role,
            linkedLearnerUsername: "",
            profileData: {}
        };

        const updatedProfile = Object.assign(
            {},
            existing.profileData
        );

        allowedFields.forEach(field => {

            if (
                !Object.prototype.hasOwnProperty.call(
                    submittedProfile,
                    field
                )
            ) {
                return;
            }

            let value = submittedProfile[field];

            if (
                value !== null &&
                typeof value === "object"
            ) {
                throw new Error(
                    "Invalid value for profile field: " +
                    field
                );
            }

            value = cleanInput(value);

            const maxLength =
                field === "aboutMe" ||
                field === "careerAspirations" ||
                field === "talent"
                    ? USER_PROFILE_CONFIG_.MAX_FIELD_LENGTH
                    : 250;

            if (value.length > maxLength) {
                throw new Error(
                    "Profile field exceeds the permitted length: " +
                    field
                );
            }

            if (
                field === "profilePhoto" &&
                value &&
                !/^https:\/\//i.test(value)
            ) {
                throw new Error(
                    "Profile photo must use a secure HTTPS link."
                );
            }

            updatedProfile[field] = value;
        });

        if (
            Object.prototype.hasOwnProperty.call(
                submittedProfile,
                "fullName"
            ) &&
            !cleanInput(submittedProfile.fullName)
        ) {
            throw new Error("Full name cannot be empty.");
        }

        const profileSheet = getUserProfilesSheet_();

        let linkedLearnerUsername =
            existing.linkedLearnerUsername || "";

        if (
            Object.prototype.hasOwnProperty.call(
                request,
                "linkedLearnerUsername"
            )
        ) {

            if (!isICTAdmin) {
                throw new Error(
                    "Only ICT Admin may manage Parent-Learner links."
                );
            }

            if (targetAccount.role !== ROLES.PARENT) {
                throw new Error(
                    "A learner link can only be assigned to a Parent/Guardian account."
                );
            }

            linkedLearnerUsername = cleanInput(
                request.linkedLearnerUsername
            );

            if (linkedLearnerUsername) {

                const linkedLearner = accounts.find(
                    account =>
                        account.username.toLowerCase() ===
                        linkedLearnerUsername.toLowerCase()
                );

                if (
                    !linkedLearner ||
                    linkedLearner.role !== ROLES.LEARNER
                ) {
                    throw new Error(
                        "The linked account must be an existing Learner."
                    );
                }
            }
        }

        // Full name is stored in the authoritative USERS record.
        if (
            Object.prototype.hasOwnProperty.call(
                submittedProfile,
                "fullName"
            )
        ) {

            const usersSheet = getUsersSheet();
            const usersData = usersSheet.getDataRange()
                .getValues();

            let accountRow = -1;

            for (let i = 1; i < usersData.length; i++) {
                if (
                    cleanInput(usersData[i][1]).toLowerCase() ===
                    targetUsername.toLowerCase()
                ) {
                    accountRow = i + 1;
                    break;
                }
            }

            if (accountRow < 2) {
                throw new Error(
                    "The authoritative account record could not be located."
                );
            }

            usersSheet.getRange(accountRow, 5)
                .setValue(updatedProfile.fullName);
        }

        const storedValues = [
            targetUsername,
            targetAccount.role,
            linkedLearnerUsername,
            JSON.stringify(updatedProfile),
            session.username,
            getCurrentTimestamp()
        ];

        if (existing.rowNumber) {
            profileSheet.getRange(
                existing.rowNumber,
                1,
                1,
                storedValues.length
            ).setValues([storedValues]);
        } else {
            profileSheet.appendRow(storedValues);
        }

        writeAuditLog(
            session.username,
            session.role,
            "USER_PROFILE_UPDATED: " + targetUsername,
            "SUCCESS",
            "",
            ""
        );

        return {
            success: true,
            username: targetUsername,
            message: "Profile updated successfully."
        };

    } catch (error) {

        console.error(
            "saveUserProfile: " + error.message
        );

        try {
            if (request && request.sessionToken) {
                const session = getVerifiedSession(
                    request.sessionToken
                );

                if (session) {
                    writeAuditLog(
                        session.username,
                        session.role,
                        "USER_PROFILE_UPDATE",
                        "FAILED: " + error.message,
                        "",
                        ""
                    );
                }
            }
        } catch (auditError) {
            console.error(
                "Profile audit failure: " +
                auditError.message
            );
        }

        return {
            success: false,
            message: error.message
        };

    } finally {

        if (lock.hasLock()) {
            lock.releaseLock();
        }
    }
}

function verifyManagedUserAccount(request) {

    try {

        request = request || {};

        const session = authorizeIdentityManagement_(request);

        ensureIdentitySchema_();

        const username = cleanInput(request.username);

        if (!username) {
            throw new Error("Username is required.");
        }

        const lock = LockService.getScriptLock();
        lock.waitLock(15000);

        try {

            const sheet = getUsersSheet();
            const data = sheet.getDataRange().getValues();

            let targetRow = -1;
            let targetRole = "";
            let targetSchool = "";
            let verificationStatus = "";

            for (let i = 1; i < data.length; i++) {

                if (
                    cleanInput(data[i][1]).toLowerCase() ===
                    username.toLowerCase()
                ) {
                    targetRow = i + 1;
                    targetRole = cleanInput(data[i][3]);
                    targetSchool = cleanInput(data[i][16]);
                    verificationStatus = cleanInput(data[i][17]);
                    break;
                }
            }

            if (targetRow === -1) {
                throw new Error("User not found.");
            }

            if (
                session.role === ROLES.SCHOOL_ADMIN &&
                (
                    targetSchool !== IDENTITY_SCHOOL_ID_ ||
                    ![
                        ROLES.TEACHER,
                        ROLES.LEARNER,
                        ROLES.PARENT
                    ].includes(targetRole)
                )
            ) {
                throw new Error(
                    "You are not authorized to verify this account."
                );
            }

            if (
                verificationStatus ===
                IDENTITY_VERIFICATION_.VERIFIED
            ) {
                return {
                    success: true,
                    message: "Account is already verified."
                };
            }

            sheet.getRange(
                targetRow,
                IDENTITY_COLUMNS_.VERIFICATION_STATUS
            ).setValue(IDENTITY_VERIFICATION_.VERIFIED);

            sheet.getRange(
                targetRow,
                IDENTITY_COLUMNS_.VERIFIED_BY
            ).setValue(session.username);

            sheet.getRange(
                targetRow,
                IDENTITY_COLUMNS_.VERIFIED_BY_ROLE
            ).setValue(session.role);

            sheet.getRange(
                targetRow,
                IDENTITY_COLUMNS_.VERIFIED_ON
            ).setValue(getCurrentTimestamp());

            writeAuditLog(
                session.username,
                session.role,
                "ACCOUNT_VERIFIED: " + username,
                "SUCCESS",
                "",
                ""
            );

            return {
                success: true,
                username: username,
                verificationStatus: IDENTITY_VERIFICATION_.VERIFIED,
                message: "Account verified successfully."
            };

        } finally {
            lock.releaseLock();
        }

    } catch (error) {

        console.error("verifyManagedUserAccount: " + error.message);

        return {
            success: false,
            message: error.message
        };
    }
}


function updateSchoolManagedUserStatus(request) {

    try {

        request = request || {};

        const session = authorizeSchoolUserManagement_(request);

        ensureIdentitySchema_();

        const username = cleanInput(request.username);
        const status = cleanInput(request.status);

        if (!username) {
            throw new Error("Username is required.");
        }

        if (
            ![
                ACCOUNT_STATUS.ACTIVE,
                ACCOUNT_STATUS.LOCKED,
                ACCOUNT_STATUS.DISABLED
            ].includes(status)
        ) {
            throw new Error("Invalid account status.");
        }

        const lock = LockService.getScriptLock();
        lock.waitLock(15000);

        try {

            const sheet = getUsersSheet();
            const data = sheet.getDataRange().getValues();

            let targetRow = -1;
            let targetRole = "";
            let targetSchool = "";
            let previousStatus = "";

            for (let i = 1; i < data.length; i++) {

                if (
                    cleanInput(data[i][1]).toLowerCase() ===
                    username.toLowerCase()
                ) {
                    targetRow = i + 1;
                    targetRole = cleanInput(data[i][3]);
                    targetSchool = cleanInput(data[i][16]);
                    previousStatus = cleanInput(data[i][6]);
                    break;
                }
            }

            if (targetRow === -1) {
                throw new Error("User not found.");
            }

            if (
                targetSchool !== IDENTITY_SCHOOL_ID_ ||
                ![
                    ROLES.TEACHER,
                    ROLES.LEARNER,
                    ROLES.PARENT
                ].includes(targetRole)
            ) {
                throw new Error(
                    "You are not authorized to change this account."
                );
            }

            if (
                username.toLowerCase() ===
                session.username.toLowerCase()
            ) {
                throw new Error(
                    "You cannot change your own account status."
                );
            }

            if (previousStatus === status) {
                return {
                    success: true,
                    message: "Account already has this status."
                };
            }

            sheet.getRange(targetRow, 7).setValue(status);

            writeAuditLog(
                session.username,
                session.role,
                "SCHOOL_ACCOUNT_STATUS_CHANGED: " + username,
                "FROM: " + previousStatus + " TO: " + status,
                "",
                ""
            );

            return {
                success: true,
                username: username,
                status: status,
                message: "Account status updated successfully."
            };

        } finally {
            lock.releaseLock();
        }

    } catch (error) {

        console.error("updateSchoolManagedUserStatus: " + error.message);

        return {
            success: false,
            message: error.message
        };
    }
}


function resetSchoolManagedUserPassword(request) {

    try {

        request = request || {};

        const session = authorizeSchoolUserManagement_(request);

        ensureIdentitySchema_();

        const username = cleanInput(request.username);

        if (!username) {
            throw new Error("Username is required.");
        }

        const sheet = getUsersSheet();
        const data = sheet.getDataRange().getValues();

        let targetRole = "";
        let targetSchool = "";
        let found = false;

        for (let i = 1; i < data.length; i++) {

            if (
                cleanInput(data[i][1]).toLowerCase() ===
                username.toLowerCase()
            ) {
                targetRole = cleanInput(data[i][3]);
                targetSchool = cleanInput(data[i][16]);
                found = true;
                break;
            }
        }

        if (!found) {
            throw new Error("User not found.");
        }

        if (
            targetSchool !== IDENTITY_SCHOOL_ID_ ||
            ![
                ROLES.TEACHER,
                ROLES.LEARNER,
                ROLES.PARENT
            ].includes(targetRole)
        ) {
            throw new Error(
                "You are not authorized to reset this account."
            );
        }

        return resetPassword_(
            username,
            session.username,
            session.role
        );

    } catch (error) {

        console.error("resetSchoolManagedUserPassword: " + error.message);

        return {
            success: false,
            message: error.message
        };
    }
}


function createManagedUser(request) {

    try {

        request = request || {};

        const session = authorizeICTUserManagement_(request);

        return createUser_(
            request.userData,
            session.username
        );

    } catch (error) {

        console.error("createManagedUser: " + error.message);

        return {
            success: false,
            message: error.message
        };
    }
}


function resetManagedUserPassword(request) {

    try {

        request = request || {};

        const session = authorizeICTUserManagement_(request);

        if (!request.username) {
            throw new Error("Username is required.");
        }

        return resetPassword_(
            request.username,
            session.username,
            session.role
        );

    } catch (error) {

        console.error("resetManagedUserPassword: " + error.message);

        return {
            success: false,
            message: error.message
        };
    }
}


function updateManagedUserStatus(request) {

    try {

        request = request || {};

        const session = authorizeICTUserManagement_(request);

        return updateAccountStatus_(
            request.username,
            request.status,
            session.username
        );

    } catch (error) {

        console.error("updateManagedUserStatus: " + error.message);

        return {
            success: false,
            message: error.message
        };
    }
}


function updateManagedUserRole(request) {

    try {

        request = request || {};

        const session = authorizeICTUserManagement_(request);

        return updateAccountRole_(
            request.username,
            request.role,
            session.username
        );

    } catch (error) {

        console.error("updateManagedUserRole: " + error.message);

        return {
            success: false,
            message: error.message
        };
    }
}


/************************************************
 * LEGACY STATUS HELPERS
 ************************************************/

function activateUser_(username, administrator) {
    return updateAccountStatus_(
        username,
        ACCOUNT_STATUS.ACTIVE,
        administrator
    );
}

function lockUser_(username, administrator) {
    return updateAccountStatus_(
        username,
        ACCOUNT_STATUS.LOCKED,
        administrator
    );
}

function disableUser_(username, administrator) {
    return updateAccountStatus_(
        username,
        ACCOUNT_STATUS.DISABLED,
        administrator
    );
}


/************************************************
 * MANUAL PASSWORD MIGRATION
 ************************************************/

function hashExistingPlainTextPasswords_() {

    const sheet = getUsersSheet();
    const lastRow = sheet.getLastRow();

    for (let row = 2; row <= lastRow; row++) {

        const cell = sheet.getRange(row, 3);
        const value = String(cell.getValue());

        if (value && !/^[a-f0-9]{64}$/i.test(value)) {
            cell.setValue(hashPassword(value));
        }
    }

    return "Password conversion completed.";
}


/************************************************
 * TEST ACCOUNT PROVISIONING
 ************************************************/

function provisionTestAccounts_() {

    const sheet = getUsersSheet();

    const accounts = [
        {
            username: "schooladmin_test",
            role: ROLES.SCHOOL_ADMIN,
            fullName: "SchoolAdmin Test",
            className: "N/A"
        },
        {
            username: "teacher_test",
            role: ROLES.TEACHER,
            fullName: "Teacher Test",
            className: "N/A"
        },
        {
            username: "parent_test",
            role: ROLES.PARENT,
            fullName: "Parent Test",
            className: "N/A"
        }
    ];

    const existingUsers = sheet.getDataRange().getValues()
        .slice(1)
        .map(row => String(row[1]).trim().toLowerCase());

    for (const account of accounts) {

        if (existingUsers.includes(account.username.toLowerCase())) {
            throw new Error("Username already exists: " + account.username);
        }
    }

    const credentials = [];

    for (const account of accounts) {

        const result = createUser_(account, "ictadmin");

        if (!result.success) {
            throw new Error(result.message);
        }

        credentials.push(
            account.username + " : " + result.temporaryPassword
        );
    }

    const data = sheet.getDataRange().getValues();

    for (let i = 1; i < data.length; i++) {

        if (String(data[i][1]).trim() === "parent_test") {
            sheet.getRange(i + 1, 16).setValue("12345678");
            break;
        }
    }

    console.log(
        "GSU TEST ACCOUNT CREDENTIALS:\n" +
        credentials.join("\n")
    );
}


/************************************************
 * GSU AEGIS
 * INSTITUTIONAL MANAGEMENT BACKEND
 ************************************************/

const INSTITUTIONAL_CONFIG_ = {
    PROFILE_SHEET: "InstitutionProfile",
    RECORDS_SHEET: "InstitutionalRecords",
    ADMISSIONS_SHEET: "AdmissionApplications",
    ENROLMENTS_SHEET: "LearnerEnrolments",
    TRANSFERS_SHEET: "LearnerTransfers",

    RECORD_TYPES: [
        "DEPARTMENT",
        "LEVEL",
        "CLASS",
        "STREAM",
        "SUBJECT",
        "ACADEMIC_YEAR",
        "HOUSE",
        "FACILITY",
        "POLICY",
        "CONTACT"
    ],

    PROFILE_FIELDS: [
    "institutionName",
    "schoolAbbreviation",
    "logoUrl",
    "motto",
    "vision",
    "mission",
    "coreValues",
    "schoolType",
    "schoolCategory",
    "genderComposition",
    "establishedYear",
    "ministryEducationCode",
    "knecCentreCode",
    "nemisId",
    "registrationNumber",
    "registrationStatus",
    "county",
    "subCounty",
    "ward",
    "address",
    "postalAddress",
    "gpsLocation",
    "phone",
    "email",
    "website",
    "socialMedia",
    "principalName",
    "deputyPrincipalName",
    "seniorTeachers",
    "headsOfDepartments",
    "administrativeOfficers",
    "bomLeadership",
    "curriculumOffered",
    "educationLevels",
    "grades",
    "classes",
    "streams",
    "learningAreas",
    "subjects",
    "academicYears",
    "terms",
    "seniorSchoolPathways",
    "schoolColours",
    "emblemUrl",
    "letterheadUrl",
    "stampUrl",
    "registrationCertificatesUrl",
    "institutionalPoliciesUrl",
    "officialPhotographsUrl"
],

    ADMISSION_STATUSES: [
        "SUBMITTED",
        "UNDER_REVIEW",
        "ACCEPTED",
        "REJECTED",
        "WAITLISTED"
    ],

    TRANSFER_STATUSES: [
        "PENDING",
        "APPROVED",
        "REJECTED"
    ],

    ENROLMENT_STATUSES: [
        "ACTIVE",
        "INACTIVE",
        "COMPLETED",
        "TRANSFERRED",
        "WITHDRAWN"
    ]
};


/************************************************
 * INSTITUTIONAL STORAGE
 ************************************************/

function getInstitutionalSheet_(sheetName, headers) {

    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    let sheet = ss.getSheetByName(sheetName);

    if (!sheet) {
        sheet = ss.insertSheet(sheetName);
    }

    if (sheet.getMaxColumns() < headers.length) {
        sheet.insertColumnsAfter(
            sheet.getMaxColumns(),
            headers.length - sheet.getMaxColumns()
        );
    }

    if (sheet.getLastRow() === 0) {

        sheet.getRange(1, 1, 1, headers.length)
            .setValues([headers]);

        return sheet;
    }

    const existingHeaders = sheet.getRange(
        1, 1, 1, headers.length
    ).getValues()[0];

    for (let i = 0; i < headers.length; i++) {

        if (
            String(existingHeaders[i] || "").trim() !==
            headers[i]
        ) {
            throw new Error(
                "Institutional database schema mismatch in " +
                sheetName +
                ". Expected column: " + headers[i]
            );
        }
    }

    return sheet;
}


function getInstitutionProfileSheet_() {
    return getInstitutionalSheet_(
        INSTITUTIONAL_CONFIG_.PROFILE_SHEET,
        ["Key", "Value", "UpdatedBy", "UpdatedAt"]
    );
}


function getInstitutionalRecordsSheet_() {
    return getInstitutionalSheet_(
        INSTITUTIONAL_CONFIG_.RECORDS_SHEET,
        [
            "RecordID",
            "RecordType",
            "Code",
            "Name",
            "ParentID",
            "Description",
            "Status",
            "Metadata",
            "CreatedBy",
            "CreatedAt",
            "UpdatedBy",
            "UpdatedAt"
        ]
    );
}


function getAdmissionApplicationsSheet_() {

    const legacyHeaders = [
        "ApplicationID",
        "ApplicantName",
        "DateOfBirth",
        "Gender",
        "ApplyingForClass",
        "GuardianName",
        "GuardianPhone",
        "GuardianEmail",
        "PreviousSchool",
        "Notes",
        "Status",
        "SubmittedBy",
        "SubmittedAt",
        "ReviewedBy",
        "ReviewedAt"
    ];

    const additionalHeaders = [
        "Nationality",
        "Religion",
        "HealthCondition",
        "BloodGroup",
        "GuardianRelationship",
        "GuardianWhatsApp",
        "GuardianOccupation",
        "GuardianAddress",
        "AdditionalContact",
        "PreferredSection",
        "AcademicYear",
        "Term",
        "Session",
        "StudentPhotoFileID",
        "StudentPhotoURL",
        "DocumentsJSON",
        "ApplicationStage",
        "ApplicationType",
        "AssignedTo",
        "ApplicationFee",
        "PaymentMethod",
        "TransactionID",
        "PaymentDate",
        "PaymentStatus",
        "InterviewDate",
        "InterviewTime",
        "DecisionHistoryJSON",
        "InternalNotesJSON",
        "LearnerUsername",
        "EnrolmentID",
        "AdmittedAt",
        "CancelledAt",
        "LastUpdatedAt"
    ];

    // Validate and preserve the original database structure.
    const sheet = getInstitutionalSheet_(
        INSTITUTIONAL_CONFIG_.ADMISSIONS_SHEET,
        legacyHeaders
    );

    // Add new fields without disturbing existing records.
    const startColumn = legacyHeaders.length + 1;

    additionalHeaders.forEach((header, index) => {

        const column = startColumn + index;
        const existingHeader = String(
            sheet.getRange(1, column).getValue() || ""
        ).trim();

        if (existingHeader && existingHeader !== header) {
            throw new Error(
                "Admissions database schema mismatch at column " +
                column +
                ". Expected: " +
                header
            );
        }

        if (!existingHeader) {
            sheet.getRange(1, column).setValue(header);
        }
    });

    return sheet;
}


function getLearnerEnrolmentsSheet_() {
    return getInstitutionalSheet_(
        INSTITUTIONAL_CONFIG_.ENROLMENTS_SHEET,
        [
            "EnrolmentID",
            "Username",
            "FullName",
            "ClassName",
            "Stream",
            "AcademicYear",
            "Status",
            "EnrolledBy",
            "EnrolledAt"
        ]
    );
}


function getLearnerTransfersSheet_() {
    return getInstitutionalSheet_(
        INSTITUTIONAL_CONFIG_.TRANSFERS_SHEET,
        [
            "TransferID",
            "Username",
            "FullName",
            "FromClass",
            "ToClass",
            "Reason",
            "Status",
            "RequestedBy",
            "RequestedAt",
            "ReviewedBy",
            "ReviewedAt"
        ]
    );
}


/************************************************
 * INSTITUTIONAL VALIDATION
 ************************************************/

function getInstitutionalAdministrator_(request) {

    return authorizeIdentityAdmin_(
        request,
        [ROLES.ICT_ADMIN, ROLES.SCHOOL_ADMIN]
    );
}


function validateInstitutionalText_(
    value,
    fieldName,
    maximumLength,
    required
) {

    const result = cleanInput(value);

    if (required && !result) {
        throw new Error(fieldName + " is required.");
    }

    if (result.length > maximumLength) {
        throw new Error(
            fieldName + " exceeds the permitted length."
        );
    }

    return result;
}


function validateInstitutionalRecordType_(recordType) {

    const type = cleanInput(recordType).toUpperCase();

    if (!INSTITUTIONAL_CONFIG_.RECORD_TYPES.includes(type)) {
        throw new Error("Invalid institutional record type.");
    }

    return type;
}


function getInstitutionalUser_(username) {

    const target = cleanInput(username).toLowerCase();

    if (!target) {
        throw new Error("Learner username is required.");
    }

    const sheet = getUsersSheet();

    if (!sheet || sheet.getLastRow() < 2) {
        throw new Error("No user accounts are available.");
    }

    const data = sheet.getDataRange().getValues();

    for (let i = 1; i < data.length; i++) {

        if (cleanInput(data[i][1]).toLowerCase() === target) {

            return {
                rowNumber: i + 1,
                username: cleanInput(data[i][1]),
                fullName: cleanInput(data[i][4]),
                className: cleanInput(data[i][5]),
                role: cleanInput(data[i][3]),
                status: cleanInput(data[i][6])
            };
        }
    }

    throw new Error("The specified user account was not found.");
}


function getInstitutionalRecordById_(sheet, recordId) {

    const target = cleanInput(recordId);

    if (!target) {
        throw new Error("Record ID is required.");
    }

    const data = sheet.getDataRange().getValues();

    for (let i = 1; i < data.length; i++) {

        if (String(data[i][0]) === target) {
            return {
                rowNumber: i + 1,
                row: data[i]
            };
        }
    }

    throw new Error("Institutional record was not found.");
}


/************************************************
 * INSTITUTION PROFILE — READ
 ************************************************/

function getInstitutionProfile(request) {

    try {

        const session = getVerifiedSession(
            request && request.sessionToken
        );

        if (!session) {
            throw new Error("Authentication required.");
        }

        const sheet = getInstitutionProfileSheet_();
        const lastRow = sheet.getLastRow();
        const profile = {};

        if (lastRow >= 2) {

            const rows = sheet.getRange(
                2, 1, lastRow - 1, 4
            ).getValues();

            rows.forEach(row => {

                const key = String(row[0] || "");

                if (
                    INSTITUTIONAL_CONFIG_.PROFILE_FIELDS.includes(key)
                ) {
                    profile[key] = String(row[1] || "");
                }
            });
        }

        return {
            success: true,
            profile: profile
        };

    } catch (error) {

        return {
            success: false,
            message: error.message
        };
    }
}


/************************************************
 * INSTITUTION PROFILE — SAVE
 ************************************************/

function saveInstitutionProfile(request) {

    let lock = null;

    try {

        request = request || {};

        const session = getInstitutionalAdministrator_(request);
        const submitted = request.profile;

        if (
            !submitted ||
            typeof submitted !== "object" ||
            Array.isArray(submitted)
        ) {
            throw new Error("Invalid school profile.");
        }

        const prepared = {};

        const longTextFields = [
            "vision",
            "mission",
            "coreValues",
            "socialMedia",
            "seniorTeachers",
            "headsOfDepartments",
            "administrativeOfficers",
            "bomLeadership",
            "seniorSchoolPathways"
        ];

        const urlFields = [
            "logoUrl",
            "emblemUrl",
            "letterheadUrl",
            "stampUrl",
            "registrationCertificatesUrl",
            "institutionalPoliciesUrl",
            "officialPhotographsUrl"
        ];

        Object.keys(submitted).forEach(key => {

            if (!INSTITUTIONAL_CONFIG_.PROFILE_FIELDS.includes(key)) {
                throw new Error(
                    "Unsupported school profile field: " + key
                );
            }

            prepared[key] = validateInstitutionalText_(
                submitted[key],
                key,
                longTextFields.includes(key) ? 3000 : 500,
                key === "institutionName"
            );
        });

        if (
            prepared.email &&
            !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(prepared.email)
        ) {
            throw new Error("Enter a valid official school email address.");
        }

        if (
            prepared.website &&
            !/^https?:\/\/[^\s]+$/i.test(prepared.website)
        ) {
            throw new Error("Enter a valid school website URL.");
        }

        urlFields.forEach(key => {

            if (
                prepared[key] &&
                !/^https?:\/\/[^\s]+$/i.test(prepared[key])
            ) {
                throw new Error(
                    "Enter a valid URL for " + key + "."
                );
            }
        });

        if (
            prepared.establishedYear &&
            !/^\d{4}$/.test(prepared.establishedYear)
        ) {
            throw new Error("Established year must contain four digits.");
        }

        lock = LockService.getScriptLock();
        lock.waitLock(15000);

        const sheet = getInstitutionProfileSheet_();
        const lastRow = sheet.getLastRow();
        const existing = {};

        if (lastRow >= 2) {

            sheet.getRange(
                2, 1, lastRow - 1, 4
            ).getValues().forEach((row, index) => {

                existing[String(row[0])] = index + 2;

            });
        }

        const timestamp = new Date();

        Object.keys(prepared).forEach(key => {

            const rowNumber = existing[key];

            if (rowNumber) {

                sheet.getRange(rowNumber, 2, 1, 3)
                    .setValues([[
                        prepared[key],
                        session.username,
                        timestamp
                    ]]);

            } else {

                sheet.appendRow([
                    key,
                    prepared[key],
                    session.username,
                    timestamp
                ]);

            }

        });

        writeAuditLog(
            session.username,
            session.role,
            "SCHOOL_PROFILE_UPDATED",
            "SUCCESS",
            "",
            ""
        );

        return {
            success: true,
            message: "School profile saved successfully."
        };

    } catch (error) {

        return {
            success: false,
            message: error.message
        };

    } finally {

        if (lock && lock.hasLock()) {
            lock.releaseLock();
        }

    }
}


/************************************************
 * INSTITUTIONAL RECORDS — READ
 ************************************************/

function getInstitutionalRecords(request) {

    try {

        request = request || {};

        getInstitutionalAdministrator_(request);

        const sheet = getInstitutionalRecordsSheet_();
        const lastRow = sheet.getLastRow();

        if (lastRow < 2) {
            return { success: true, records: [] };
        }

        const filterType = request.recordType
            ? validateInstitutionalRecordType_(request.recordType)
            : "";

        const rows = sheet.getRange(
            2, 1, lastRow - 1, 12
        ).getValues();

        const records = rows
            .filter(row =>
                !filterType || String(row[1]) === filterType
            )
            .map(row => {

                let metadata = {};

                try {
                    metadata = row[7] ? JSON.parse(String(row[7])) : {};
                } catch (error) {
                    metadata = {};
                }

                return {
                    recordId: String(row[0] || ""),
                    recordType: String(row[1] || ""),
                    code: String(row[2] || ""),
                    name: String(row[3] || ""),
                    parentId: String(row[4] || ""),
                    description: String(row[5] || ""),
                    status: String(row[6] || ""),
                    metadata: metadata,
                    createdBy: String(row[8] || ""),
                    createdAt: row[9] instanceof Date
                        ? row[9].toISOString()
                        : String(row[9] || ""),
                    updatedBy: String(row[10] || ""),
                    updatedAt: row[11] instanceof Date
                        ? row[11].toISOString()
                        : String(row[11] || "")
                };
            });

        return {
            success: true,
            records: records
        };

    } catch (error) {

        return {
            success: false,
            message: error.message
        };
    }
}


/************************************************
 * INSTITUTIONAL RECORDS — CREATE / UPDATE
 ************************************************/

function saveInstitutionalRecord(request) {

    let lock = null;

    try {

        request = request || {};

        const session = getInstitutionalAdministrator_(request);
        const record = request.record;

        if (
            !record ||
            typeof record !== "object" ||
            Array.isArray(record)
        ) {
            throw new Error("Invalid institutional record.");
        }

        const recordType =
            validateInstitutionalRecordType_(record.recordType);

        const code = validateInstitutionalText_(
            record.code, "Record code", 60, true
        );

        const name = validateInstitutionalText_(
            record.name, "Record name", 150, true
        );

        const parentId = validateInstitutionalText_(
            record.parentId, "Parent record ID", 100, false
        );

        const description = validateInstitutionalText_(
            record.description, "Description", 2000, false
        );

        const status = cleanInput(
            record.status || "ACTIVE"
        ).toUpperCase();

        if (!["ACTIVE", "INACTIVE", "ARCHIVED"].includes(status)) {
            throw new Error("Invalid institutional record status.");
        }

        const metadata = record.metadata || {};

        if (
            typeof metadata !== "object" ||
            Array.isArray(metadata)
        ) {
            throw new Error("Invalid record metadata.");
        }

        const metadataJSON = JSON.stringify(metadata);

        if (metadataJSON.length > 5000) {
            throw new Error("Record metadata is too large.");
        }

        lock = LockService.getScriptLock();
        lock.waitLock(15000);

        const sheet = getInstitutionalRecordsSheet_();
        const data = sheet.getDataRange().getValues();
        const recordId = cleanInput(record.recordId);

        let targetRow = -1;

        if (recordId) {

            const existing =
                getInstitutionalRecordById_(sheet, recordId);

            targetRow = existing.rowNumber;

            if (String(existing.row[1]) !== recordType) {
                throw new Error(
                    "An existing record cannot be changed to another record type."
                );
            }
        }

        for (let i = 1; i < data.length; i++) {

            if (i + 1 === targetRow) continue;

            if (
                String(data[i][1]) === recordType &&
                String(data[i][2]).toLowerCase() === code.toLowerCase() &&
                String(data[i][6]).toUpperCase() !== "ARCHIVED"
            ) {
                throw new Error("A record with this code already exists.");
            }
        }

        const timestamp = new Date();

        if (targetRow > 0) {

            const original = data[targetRow - 1];

            sheet.getRange(targetRow, 2, 1, 11)
                .setValues([[
                    recordType,
                    code,
                    name,
                    parentId,
                    description,
                    status,
                    metadataJSON,
                    original[8],
                    original[9],
                    session.username,
                    timestamp
                ]]);

        } else {

            sheet.appendRow([
                Utilities.getUuid(),
                recordType,
                code,
                name,
                parentId,
                description,
                status,
                metadataJSON,
                session.username,
                timestamp,
                session.username,
                timestamp
            ]);
        }

        writeAuditLog(
            session.username,
            session.role,
            recordId
                ? "INSTITUTIONAL_RECORD_UPDATED: " + code
                : "INSTITUTIONAL_RECORD_CREATED: " + code,
            "SUCCESS",
            "",
            ""
        );

        return {
            success: true,
            message: recordId
                ? "Institutional record updated successfully."
                : "Institutional record created successfully."
        };

    } catch (error) {

        return {
            success: false,
            message: error.message
        };

    } finally {

        if (lock && lock.hasLock()) {
            lock.releaseLock();
        }
    }
}


/************************************************
 * INSTITUTIONAL RECORD — STATUS UPDATE
 ************************************************/

function updateInstitutionalRecordStatus(request) {

    let lock = null;

    try {

        request = request || {};

        const session = getInstitutionalAdministrator_(request);
        const recordId = cleanInput(request.recordId);
        const status = cleanInput(request.status).toUpperCase();

        if (!recordId) {
            throw new Error("Record ID is required.");
        }

        if (!["ACTIVE", "INACTIVE", "ARCHIVED"].includes(status)) {
            throw new Error("Invalid institutional record status.");
        }

        lock = LockService.getScriptLock();
        lock.waitLock(15000);

        const sheet = getInstitutionalRecordsSheet_();

        const existing =
            getInstitutionalRecordById_(sheet, recordId);

        const previousStatus = String(existing.row[6] || "");

        sheet.getRange(existing.rowNumber, 7).setValue(status);

        sheet.getRange(existing.rowNumber, 11, 1, 2)
            .setValues([[
                session.username,
                new Date()
            ]]);

        writeAuditLog(
            session.username,
            session.role,
            "INSTITUTIONAL_RECORD_STATUS_CHANGED: " + recordId,
            previousStatus + " -> " + status,
            "",
            ""
        );

        return {
            success: true,
            message: "Institutional record status updated."
        };

    } catch (error) {

        return {
            success: false,
            message: error.message
        };

    } finally {

        if (lock && lock.hasLock()) {
            lock.releaseLock();
        }
    }
}

/************************************************
 * ADMISSION APPLICATION — SAVE STUDENT DRAFT
 ************************************************/

function saveAdmissionApplicationDraft(request) {

    let lock = null;

    try {

        request = request || {};

        const session = getVerifiedSession(request.sessionToken);

        if (!session) {
            throw new Error("Authentication required.");
        }

        if (
            ![
                ROLES.PARENT,
                ROLES.ICT_ADMIN,
                ROLES.SCHOOL_ADMIN
            ].includes(session.role)
        ) {
            throw new Error("You are not authorized to save admission drafts.");
        }

        const applicantName = validateInstitutionalText_(
            request.applicantName,
            "Student full name",
            120,
            true
        );

        const dateOfBirth = cleanInput(request.dateOfBirth);
        const parsedDate = new Date(dateOfBirth + "T00:00:00");

        if (
            !/^\d{4}-\d{2}-\d{2}$/.test(dateOfBirth) ||
            isNaN(parsedDate.getTime()) ||
            parsedDate.toISOString().slice(0, 10) !== dateOfBirth ||
            parsedDate.getTime() >= new Date().getTime()
        ) {
            throw new Error("Enter a valid date of birth in the past.");
        }

        const gender = cleanInput(request.gender).toUpperCase();

        if (!["MALE", "FEMALE", "OTHER"].includes(gender)) {
            throw new Error("Select a valid student gender.");
        }

        const applyingForClass = validateInstitutionalText_(
            request.applyingForClass,
            "Class applying for",
            60,
            true
        );

        const previousSchool = validateInstitutionalText_(
            request.previousSchool,
            "Previous school",
            150,
            false
        );

        const nationality = validateInstitutionalText_(
            request.nationality,
            "Nationality",
            80,
            false
        );

        const religion = validateInstitutionalText_(
            request.religion,
            "Religion",
            80,
            false
        );

        const healthCondition = validateInstitutionalText_(
            request.healthCondition,
            "Health information",
            1000,
            false
        );

        const bloodGroup = validateInstitutionalText_(
            request.bloodGroup,
            "Blood group",
            10,
            false
        );

        if (
            bloodGroup &&
            !/^(A|B|AB|O)[+-]$/i.test(bloodGroup)
        ) {
            throw new Error("Select a valid blood group.");
        }

        const applicationId = cleanInput(request.applicationId);

        lock = LockService.getScriptLock();
        lock.waitLock(15000);

        const sheet = getAdmissionApplicationsSheet_();
        const headers = sheet.getRange(
            1, 1, 1, sheet.getLastColumn()
        ).getValues()[0].map(value => String(value).trim());

        const column = {};

        headers.forEach((header, index) => {
            column[header] = index + 1;
        });

        const requiredHeaders = [
            "ApplicationID",
            "ApplicantName",
            "DateOfBirth",
            "Gender",
            "ApplyingForClass",
            "PreviousSchool",
            "Status",
            "SubmittedBy",
            "SubmittedAt",
            "Nationality",
            "Religion",
            "HealthCondition",
            "BloodGroup",
            "ApplicationStage",
            "LastUpdatedAt"
        ];

        requiredHeaders.forEach(header => {
            if (!column[header]) {
                throw new Error(
                    "Admissions database is missing the " +
                    header + " column."
                );
            }
        });

        let targetRow = 0;

        if (applicationId) {

            const lastRow = sheet.getLastRow();

            if (lastRow < 2) {
                throw new Error("The application draft was not found.");
            }

            const ids = sheet.getRange(
                2, column.ApplicationID,
                lastRow - 1, 1
            ).getValues();

            for (let i = 0; i < ids.length; i++) {

                if (String(ids[i][0]).trim() === applicationId) {
                    targetRow = i + 2;
                    break;
                }
            }

            if (!targetRow) {
                throw new Error("The application draft was not found.");
            }

            const owner = String(
                sheet.getRange(targetRow, column.SubmittedBy).getValue()
            ).trim().toLowerCase();

            const currentStatus = String(
                sheet.getRange(targetRow, column.Status).getValue()
            ).trim().toUpperCase();

            if (
                owner !== session.username.toLowerCase() &&
                ![
                    ROLES.ICT_ADMIN,
                    ROLES.SCHOOL_ADMIN
                ].includes(session.role)
            ) {
                throw new Error("You cannot modify this application.");
            }

            if (currentStatus !== "DRAFT") {
                throw new Error("Only draft applications can be edited.");
            }

        } else {

            const lastRow = sheet.getLastRow();

            if (lastRow >= 2) {

                const existing = sheet.getRange(
                    2, 1, lastRow - 1, column.Status
                ).getValues();

                const duplicate = existing.some(row =>
                    String(row[1] || "").trim().toLowerCase() ===
                        applicantName.toLowerCase() &&
                    String(row[2] || "").trim() === dateOfBirth &&
                    String(row[10] || "").trim().toUpperCase() !==
                        "REJECTED" &&
                    String(row[10] || "").trim().toUpperCase() !==
                        "CANCELLED"
                );

                if (duplicate) {
                    throw new Error(
                        "A matching admission application already exists."
                    );
                }
            }

            targetRow = sheet.getLastRow() + 1;

            sheet.getRange(targetRow, column.ApplicationID)
                .setValue(Utilities.getUuid());

            sheet.getRange(targetRow, column.SubmittedBy)
                .setValue(session.username);

            sheet.getRange(targetRow, column.SubmittedAt)
                .setValue(new Date());
        }

        const timestamp = new Date();

        const values = {
            ApplicantName: applicantName,
            DateOfBirth: dateOfBirth,
            Gender: gender,
            ApplyingForClass: applyingForClass,
            PreviousSchool: previousSchool,
            Nationality: nationality,
            Religion: religion,
            HealthCondition: healthCondition,
            BloodGroup: bloodGroup,
            Status: "DRAFT",
            ApplicationStage: "STUDENT_INFORMATION",
            LastUpdatedAt: timestamp
        };

        Object.keys(values).forEach(header => {
            sheet.getRange(targetRow, column[header])
                .setValue(values[header]);
        });

        const savedApplicationId = String(
            sheet.getRange(targetRow, column.ApplicationID).getValue()
        );

        writeAuditLog(
            session.username,
            session.role,
            "ADMISSION_STUDENT_DRAFT_SAVED: " + savedApplicationId,
            "SUCCESS",
            "",
            ""
        );

        return {
            success: true,
            applicationId: savedApplicationId,
            status: "DRAFT",
            stage: "STUDENT_INFORMATION",
            message: "Student information saved successfully."
        };

    } catch (error) {

        return {
            success: false,
            message: error.message
        };

    } finally {

        if (lock && lock.hasLock()) {
            lock.releaseLock();
        }
    }
}

/************************************************
 * ADMISSION APPLICATION — SAVE GUARDIAN DRAFT
 ************************************************/

function saveAdmissionGuardianDraft(request) {

    let lock = null;

    try {

        request = request || {};

        const session = getVerifiedSession(request.sessionToken);

        if (!session) {
            throw new Error("Authentication required.");
        }

        if (
            ![
                ROLES.PARENT,
                ROLES.ICT_ADMIN,
                ROLES.SCHOOL_ADMIN
            ].includes(session.role)
        ) {
            throw new Error(
                "You are not authorized to update guardian information."
            );
        }

        const applicationId = cleanInput(request.applicationId);

        if (!applicationId) {
            throw new Error("Application ID is required.");
        }

        const guardianName = validateInstitutionalText_(
            request.guardianName,
            "Parent/guardian full name",
            120,
            true
        );

        const guardianRelationship = validateInstitutionalText_(
            request.guardianRelationship,
            "Relationship to learner",
            60,
            true
        );

        const guardianPhone = cleanInput(request.guardianPhone)
            .replace(/[\s()-]/g, "");

        if (!/^\+?\d{8,15}$/.test(guardianPhone)) {
            throw new Error("Enter a valid guardian phone number.");
        }

        const guardianWhatsApp = cleanInput(
            request.guardianWhatsApp
        ).replace(/[\s()-]/g, "");

        if (
            guardianWhatsApp &&
            !/^\+?\d{8,15}$/.test(guardianWhatsApp)
        ) {
            throw new Error("Enter a valid WhatsApp number.");
        }

        const guardianEmail = cleanInput(request.guardianEmail);

        if (
            guardianEmail &&
            !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(guardianEmail)
        ) {
            throw new Error("Enter a valid guardian email address.");
        }

        const guardianOccupation = validateInstitutionalText_(
            request.guardianOccupation,
            "Guardian occupation",
            120,
            false
        );

        const guardianAddress = validateInstitutionalText_(
            request.guardianAddress,
            "Guardian physical address",
            300,
            false
        );

        const additionalContact = cleanInput(
            request.additionalContact
        ).replace(/[\s()-]/g, "");

        if (
            additionalContact &&
            !/^\+?\d{8,15}$/.test(additionalContact)
        ) {
            throw new Error("Enter a valid additional contact number.");
        }

        lock = LockService.getScriptLock();
        lock.waitLock(15000);

        const sheet = getAdmissionApplicationsSheet_();

        const headers = sheet.getRange(
            1,
            1,
            1,
            sheet.getLastColumn()
        ).getValues()[0].map(value => String(value).trim());

        const column = {};

        headers.forEach((header, index) => {
            column[header] = index + 1;
        });

        const requiredHeaders = [
            "ApplicationID",
            "Status",
            "SubmittedBy",
            "GuardianName",
            "GuardianPhone",
            "GuardianEmail",
            "GuardianRelationship",
            "GuardianWhatsApp",
            "GuardianOccupation",
            "GuardianAddress",
            "AdditionalContact",
            "ApplicationStage",
            "LastUpdatedAt"
        ];

        requiredHeaders.forEach(header => {
            if (!column[header]) {
                throw new Error(
                    "Admissions database is missing the " +
                    header + " column."
                );
            }
        });

        const lastRow = sheet.getLastRow();

        if (lastRow < 2) {
            throw new Error("Application draft not found.");
        }

        const applicationIds = sheet.getRange(
            2,
            column.ApplicationID,
            lastRow - 1,
            1
        ).getValues();

        let targetRow = 0;

        for (let i = 0; i < applicationIds.length; i++) {

            if (
                String(applicationIds[i][0]).trim() === applicationId
            ) {
                targetRow = i + 2;
                break;
            }
        }

        if (!targetRow) {
            throw new Error("Application draft not found.");
        }

        const owner = String(
            sheet.getRange(
                targetRow,
                column.SubmittedBy
            ).getValue()
        ).trim().toLowerCase();

        const currentStatus = String(
            sheet.getRange(
                targetRow,
                column.Status
            ).getValue()
        ).trim().toUpperCase();

        if (
            owner !== String(session.username).trim().toLowerCase() &&
            ![
                ROLES.ICT_ADMIN,
                ROLES.SCHOOL_ADMIN
            ].includes(session.role)
        ) {
            throw new Error(
                "You cannot modify this application."
            );
        }

        if (currentStatus !== "DRAFT") {
            throw new Error(
                "Only draft applications can be updated."
            );
        }

        const timestamp = new Date();

        const values = {
            GuardianName: guardianName,
            GuardianPhone: guardianPhone,
            GuardianEmail: guardianEmail,
            GuardianRelationship: guardianRelationship,
            GuardianWhatsApp: guardianWhatsApp,
            GuardianOccupation: guardianOccupation,
            GuardianAddress: guardianAddress,
            AdditionalContact: additionalContact,
            ApplicationStage: "GUARDIAN_INFORMATION",
            LastUpdatedAt: timestamp
        };

        Object.keys(values).forEach(header => {
            sheet.getRange(
                targetRow,
                column[header]
            ).setValue(values[header]);
        });

        SpreadsheetApp.flush();

        writeAuditLog(
            session.username,
            session.role,
            "ADMISSION_GUARDIAN_DRAFT_SAVED: " + applicationId,
            "SUCCESS",
            "",
            ""
        );

        return {
            success: true,
            applicationId: applicationId,
            status: "DRAFT",
            stage: "GUARDIAN_INFORMATION",
            message: "Parent/guardian information saved successfully."
        };

    } catch (error) {

        return {
            success: false,
            message: error.message
        };

    } finally {

        if (lock && lock.hasLock()) {
            lock.releaseLock();
        }
    }
}

/************************************************
 * ADMISSION APPLICATION — SAVE ACADEMIC DRAFT
 ************************************************/

function saveAdmissionAcademicDraft(request) {

    let lock = null;

    try {

        request = request || {};

        const session = getVerifiedSession(request.sessionToken);

        if (!session) {
            throw new Error("Authentication required.");
        }

        if (
            ![
                ROLES.PARENT,
                ROLES.ICT_ADMIN,
                ROLES.SCHOOL_ADMIN
            ].includes(session.role)
        ) {
            throw new Error(
                "You are not authorized to update academic information."
            );
        }

        const applicationId = cleanInput(request.applicationId);

        if (!applicationId) {
            throw new Error("Application ID is required.");
        }

        const preferredSection = validateInstitutionalText_(
            request.preferredSection,
            "Preferred section",
            80,
            false
        );

        const academicYear = validateInstitutionalText_(
            request.academicYear,
            "Academic year",
            30,
            true
        );

        const term = cleanInput(request.term).toUpperCase();

        if (!["TERM 1", "TERM 2", "TERM 3"].includes(term)) {
            throw new Error("Select a valid academic term.");
        }

        const academicSession = validateInstitutionalText_(
            request.session,
            "Academic session",
            60,
            false
        );

        if (
            !/^\d{4}(\/\d{4})?$/.test(academicYear) ||
            (
                academicYear.includes("/") &&
                Number(academicYear.split("/")[1]) !==
                Number(academicYear.split("/")[0]) + 1
            )
        ) {
            throw new Error(
                "Enter the academic year in YYYY or YYYY/YYYY format."
            );
        }

        lock = LockService.getScriptLock();
        lock.waitLock(15000);

        const sheet = getAdmissionApplicationsSheet_();

        const headers = sheet.getRange(
            1,
            1,
            1,
            sheet.getLastColumn()
        ).getValues()[0].map(value => String(value).trim());

        const column = {};

        headers.forEach((header, index) => {
            column[header] = index + 1;
        });

        const requiredHeaders = [
            "ApplicationID",
            "Status",
            "SubmittedBy",
            "PreferredSection",
            "AcademicYear",
            "Term",
            "Session",
            "ApplicationStage",
            "LastUpdatedAt"
        ];

        requiredHeaders.forEach(header => {
            if (!column[header]) {
                throw new Error(
                    "Admissions database is missing the " +
                    header + " column."
                );
            }
        });

        const lastRow = sheet.getLastRow();

        if (lastRow < 2) {
            throw new Error("Application draft not found.");
        }

        const applicationIds = sheet.getRange(
            2,
            column.ApplicationID,
            lastRow - 1,
            1
        ).getValues();

        let targetRow = 0;

        for (let i = 0; i < applicationIds.length; i++) {

            if (
                String(applicationIds[i][0]).trim() === applicationId
            ) {
                targetRow = i + 2;
                break;
            }
        }

        if (!targetRow) {
            throw new Error("Application draft not found.");
        }

        const owner = String(
            sheet.getRange(
                targetRow,
                column.SubmittedBy
            ).getValue()
        ).trim().toLowerCase();

        const currentStatus = String(
            sheet.getRange(
                targetRow,
                column.Status
            ).getValue()
        ).trim().toUpperCase();

        if (
            owner !== String(session.username).trim().toLowerCase() &&
            ![
                ROLES.ICT_ADMIN,
                ROLES.SCHOOL_ADMIN
            ].includes(session.role)
        ) {
            throw new Error(
                "You cannot modify this application."
            );
        }

        if (currentStatus !== "DRAFT") {
            throw new Error(
                "Only draft applications can be updated."
            );
        }

        const timestamp = new Date();

        const values = {
            PreferredSection: preferredSection,
            AcademicYear: academicYear,
            Term: term,
            Session: academicSession,
            ApplicationStage: "ACADEMIC_INFORMATION",
            LastUpdatedAt: timestamp
        };

        Object.keys(values).forEach(header => {
            sheet.getRange(
                targetRow,
                column[header]
            ).setValue(values[header]);
        });

        SpreadsheetApp.flush();

        writeAuditLog(
            session.username,
            session.role,
            "ADMISSION_ACADEMIC_DRAFT_SAVED: " + applicationId,
            "SUCCESS",
            "",
            ""
        );

        return {
            success: true,
            applicationId: applicationId,
            status: "DRAFT",
            stage: "ACADEMIC_INFORMATION",
            message: "Academic information saved successfully."
        };

    } catch (error) {

        return {
            success: false,
            message: error.message
        };

    } finally {

        if (lock && lock.hasLock()) {
            lock.releaseLock();
        }
    }
}

/************************************************
 * ADMISSIONS — SUBMIT APPLICATION
 ************************************************/

function submitAdmissionApplication(request) {

    let lock = null;

    try {

        request = request || {};

        const session = getVerifiedSession(request.sessionToken);

        if (!session) {
            throw new Error("Authentication required.");
        }

        if (
            ![
                ROLES.PARENT,
                ROLES.ICT_ADMIN,
                ROLES.SCHOOL_ADMIN
            ].includes(session.role)
        ) {
            throw new Error("You are not authorized to submit applications.");
        }

        const applicantName = validateInstitutionalText_(
            request.applicantName, "Applicant name", 120, true
        );

        const dateOfBirth = cleanInput(request.dateOfBirth);
        const parsedDate = new Date(dateOfBirth + "T00:00:00");

        if (
            !/^\d{4}-\d{2}-\d{2}$/.test(dateOfBirth) ||
            isNaN(parsedDate.getTime()) ||
            parsedDate.toISOString().slice(0, 10) !== dateOfBirth
        ) {
            throw new Error("Enter a valid date of birth.");
        }

        if (parsedDate.getTime() >= new Date().getTime()) {
            throw new Error("Date of birth must be in the past.");
        }

        const gender = cleanInput(request.gender).toUpperCase();

        if (!["MALE", "FEMALE", "OTHER"].includes(gender)) {
            throw new Error("Select a valid applicant gender.");
        }

        const applyingForClass = validateInstitutionalText_(
            request.applyingForClass, "Applying class", 60, true
        );

        const guardianName = validateInstitutionalText_(
            request.guardianName, "Guardian name", 120, true
        );

        const guardianPhone = cleanInput(request.guardianPhone)
            .replace(/[\s()-]/g, "");

        if (!/^\+?\d{8,15}$/.test(guardianPhone)) {
            throw new Error("Enter a valid guardian phone number.");
        }

        const guardianEmail = cleanInput(request.guardianEmail);

        if (
            guardianEmail &&
            !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(guardianEmail)
        ) {
            throw new Error("Enter a valid guardian email address.");
        }

        const previousSchool = validateInstitutionalText_(
            request.previousSchool, "Previous school", 150, false
        );

        const notes = validateInstitutionalText_(
            request.notes, "Additional notes", 1500, false
        );

        lock = LockService.getScriptLock();
        lock.waitLock(15000);

        const sheet = getAdmissionApplicationsSheet_();
        const lastRow = sheet.getLastRow();

        if (lastRow >= 2) {

            const existing = sheet.getRange(
                2, 1, lastRow - 1, 15
            ).getValues();

            const duplicate = existing.some(row =>
                String(row[1]).toLowerCase() === applicantName.toLowerCase() &&
                String(row[2]) === dateOfBirth &&
                String(row[6]) === guardianPhone &&
                String(row[10]).toUpperCase() !== "REJECTED"
            );

            if (duplicate) {
                throw new Error(
                    "A matching admission application already exists."
                );
            }
        }

        const applicationId = Utilities.getUuid();
        const timestamp = new Date();

        sheet.appendRow([
            applicationId,
            applicantName,
            dateOfBirth,
            gender,
            applyingForClass,
            guardianName,
            guardianPhone,
            guardianEmail,
            previousSchool,
            notes,
            "SUBMITTED",
            session.username,
            timestamp,
            "",
            ""
        ]);

        writeAuditLog(
            session.username,
            session.role,
            "ADMISSION_APPLICATION_SUBMITTED: " + applicationId,
            "SUCCESS",
            "",
            ""
        );

        return {
            success: true,
            applicationId: applicationId,
            status: "SUBMITTED",
            message: "Admission application submitted successfully."
        };

    } catch (error) {

        return {
            success: false,
            message: error.message
        };

    } finally {

        if (lock && lock.hasLock()) {
            lock.releaseLock();
        }
    }
}


/************************************************
 * LEARNER ENROLMENT — EXISTING ACCOUNT
 ************************************************/

function enrolExistingLearner(request) {

    let lock = null;

    try {

        request = request || {};

        const session = getInstitutionalAdministrator_(request);
        const username = cleanInput(request.username);

        if (!username) {
            throw new Error("Learner username is required.");
        }

        const className = validateInstitutionalText_(
            request.className, "Class", 60, true
        );

        const stream = validateInstitutionalText_(
            request.stream, "Stream", 60, false
        );

        const academicYear = validateInstitutionalText_(
            request.academicYear, "Academic year", 30, true
        );

        lock = LockService.getScriptLock();
        lock.waitLock(15000);

        const learner = getInstitutionalUser_(username);

        if (learner.role !== ROLES.LEARNER) {
            throw new Error("The selected account is not a learner account.");
        }

        if (learner.status !== ACCOUNT_STATUS.ACTIVE) {
            throw new Error("Only active learner accounts can be enrolled.");
        }

        const sheet = getLearnerEnrolmentsSheet_();
        const lastRow = sheet.getLastRow();

        if (lastRow >= 2) {

            const rows = sheet.getRange(
                2, 1, lastRow - 1, 9
            ).getValues();

            /*
             * A learner may have only ONE active enrolment
             * across all academic years.
             */
            const activeEnrolment = rows.some(row =>
                String(row[1] || "").trim().toLowerCase() ===
                    learner.username.toLowerCase() &&
                String(row[6] || "").trim().toUpperCase() === "ACTIVE"
            );

            if (activeEnrolment) {
                throw new Error(
                    "This learner already has an active enrolment. Close or transfer the existing enrolment before creating another."
                );
            }
        }

        const timestamp = new Date();

        sheet.appendRow([
            Utilities.getUuid(),
            learner.username,
            learner.fullName,
            className,
            stream,
            academicYear,
            "ACTIVE",
            session.username,
            timestamp
        ]);

        // USERS column F stores the learner's current class.
        getUsersSheet()
            .getRange(learner.rowNumber, 6)
            .setValue(className);

        writeAuditLog(
            session.username,
            session.role,
            "LEARNER_ENROLLED: " + learner.username,
            "SUCCESS",
            "",
            ""
        );

        return {
            success: true,
            username: learner.username,
            className: className,
            academicYear: academicYear,
            message: "Learner enrolled successfully."
        };

    } catch (error) {

        return {
            success: false,
            message: error.message
        };

    } finally {

        if (lock && lock.hasLock()) {
            lock.releaseLock();
        }
    }
}

/************************************************
 * LEARNER ENROLMENT — UPDATE EXISTING RECORD
 ************************************************/

function updateLearnerEnrolment(request) {

    let lock = null;

    try {

        request = request || {};

        const session = getInstitutionalAdministrator_(request);
        const enrolmentId = cleanInput(request.enrolmentId);

        if (!enrolmentId) {
            throw new Error("Enrolment ID is required.");
        }

        const className = validateInstitutionalText_(
            request.className, "Class", 60, true
        );

        const stream = validateInstitutionalText_(
            request.stream, "Stream", 60, false
        );

        const academicYear = validateInstitutionalText_(
            request.academicYear, "Academic year", 30, true
        );

        const status = cleanInput(request.status).toUpperCase();

        if (!INSTITUTIONAL_CONFIG_.ENROLMENT_STATUSES.includes(status)) {
            throw new Error("Invalid enrolment status.");
        }

        lock = LockService.getScriptLock();
        lock.waitLock(15000);

        const sheet = getLearnerEnrolmentsSheet_();
        const lastRow = sheet.getLastRow();

        if (lastRow < 2) {
            throw new Error("No enrolment records were found.");
        }

        const rows = sheet.getRange(
            2, 1, lastRow - 1, 9
        ).getValues();

        const matches = [];

        rows.forEach((row, index) => {
            if (String(row[0] || "").trim() === enrolmentId) {
                matches.push({
                    rowNumber: index + 2,
                    values: row
                });
            }
        });

        if (matches.length !== 1) {
            throw new Error(
                matches.length
                    ? "The enrolment ID is not unique."
                    : "The specified enrolment record was not found."
            );
        }

        const record = matches[0];
        const learnerUsername = cleanInput(record.values[1]);

        const learner = getInstitutionalUser_(learnerUsername);

        if (learner.role !== ROLES.LEARNER) {
            throw new Error("The enrolment is not linked to a learner account.");
        }

        if (status === "ACTIVE") {

            const anotherActiveEnrolment = rows.some((row, index) =>
                index + 2 !== record.rowNumber &&
                String(row[1] || "").trim().toLowerCase() ===
                    learnerUsername.toLowerCase() &&
                String(row[6] || "").trim().toUpperCase() === "ACTIVE"
            );

            if (anotherActiveEnrolment) {
                throw new Error(
                    "This learner already has another active enrolment."
                );
            }
        }

        sheet.getRange(
            record.rowNumber, 4, 1, 4
        ).setValues([[
            className,
            stream,
            academicYear,
            status
        ]]);

        // Keep the learner's current class synchronised.
        getUsersSheet()
            .getRange(learner.rowNumber, 6)
            .setValue(className);

        writeAuditLog(
            session.username,
            session.role,
            "LEARNER_ENROLMENT_UPDATED: " + learnerUsername,
            "SUCCESS",
            "",
            ""
        );

        return {
            success: true,
            enrolmentId: enrolmentId,
            username: learnerUsername,
            className: className,
            stream: stream,
            academicYear: academicYear,
            status: status,
            message: "Learner enrolment updated successfully."
        };

    } catch (error) {

        return {
            success: false,
            message: error.message
        };

    } finally {

        if (lock && lock.hasLock()) {
            lock.releaseLock();
        }
    }
}

/************************************************
 * LEARNER TRANSFER — REQUEST
 ************************************************/

function requestLearnerTransfer(request) {

    let lock = null;

    try {

        request = request || {};

        const session = getVerifiedSession(request.sessionToken);

        if (!session) {
            throw new Error("Authentication required.");
        }

        if (
            ![
                ROLES.LEARNER,
                ROLES.PARENT
            ].includes(session.role)
        ) {
            throw new Error(
                "Only a learner or the learner's linked parent may submit a stream transfer request."
            );
        }

        const toStream = validateInstitutionalText_(
            request.toStream,
            "Destination stream",
            60,
            true
        );

        const reason = validateInstitutionalText_(
            request.reason,
            "Transfer reason",
            1500,
            true
        );

        lock = LockService.getScriptLock();
        lock.waitLock(15000);

        let learnerUsername = "";
        let parentUsername = "";

        if (session.role === ROLES.LEARNER) {

            learnerUsername = cleanInput(session.username);

        } else {

            const profiles = getUserProfileStorageIndex_();
            const parentProfile = profiles[
                String(session.username).trim().toLowerCase()
            ];

            if (
                !parentProfile ||
                parentProfile.role !== ROLES.PARENT ||
                !parentProfile.linkedLearnerUsername
            ) {
                throw new Error(
                    "Your parent account is not linked to a learner."
                );
            }

            learnerUsername = cleanInput(
                parentProfile.linkedLearnerUsername
            );

            parentUsername = cleanInput(session.username);
        }

        if (!learnerUsername) {
            throw new Error("Learner username is required.");
        }

        const learner = getInstitutionalUser_(learnerUsername);

        if (
            !learner ||
            learner.role !== ROLES.LEARNER ||
            learner.status !== ACCOUNT_STATUS.ACTIVE
        ) {
            throw new Error(
                "The linked learner account is missing or inactive."
            );
        }

        const academicRecords = getAcademicLearnerRecords_();

        const academicRecord = academicRecords.find(item =>
            String(item.username || "").trim().toLowerCase() ===
            learnerUsername.toLowerCase()
        );

        if (!academicRecord) {
            throw new Error(
                "The learner has no active academic enrolment."
            );
        }

        const grade = cleanInput(academicRecord.grade);
        const className = cleanInput(academicRecord.className);
        const fromStream = cleanInput(academicRecord.stream);
        const academicYear = cleanInput(academicRecord.academicYear);

        if (
            !grade ||
            !className ||
            !fromStream ||
            !academicYear
        ) {
            throw new Error(
                "The learner's active enrolment is missing grade, class, stream or academic year information."
            );
        }

        if (
            fromStream.toLowerCase() ===
            toStream.toLowerCase()
        ) {
            throw new Error(
                "The destination stream is already the learner's current stream."
            );
        }

        const formerManager = getTransferClassManager_(
            learnerUsername
        );

        const receivingManager = getTransferDestinationManager_(
            grade,
            className,
            toStream,
            academicYear
        );

        if (
            String(formerManager.username).trim().toLowerCase() ===
            String(receivingManager.username).trim().toLowerCase()
        ) {
            throw new Error(
                "The same teacher is allocated as Class Manager for both streams. The transfer requires separate receiving and former Class Managers."
            );
        }

        const sheet = getTransferWorkflowRequestsSheet_();
        const lastRow = sheet.getLastRow();

        const activeStatuses = [
            "SUBMITTED_TO_CLASS_MANAGER",
            "FORWARDED_FOR_APPROVAL",
            "PENDING_ADMIN_APPROVAL",
            "ADMIN_APPROVED_AWAITING_CLASS_MANAGER_CONFIRMATION",
            "WAITING_FOR_FORMER_CLASS_MANAGER_CLEARANCE",
            "WAITING_FOR_RECEIVING_CLASS_MANAGER_APPROVAL"
        ];

        if (lastRow >= 2) {

            const existingRows = sheet.getRange(
                2,
                1,
                lastRow - 1,
                33
            ).getValues();

            const duplicate = existingRows.some(row => {

                const existingUsername = String(
                    row[1] || ""
                ).trim().toLowerCase();

                const existingStatus = String(
                    row[6] || ""
                ).trim().toUpperCase();

                return (
                    existingUsername === learnerUsername.toLowerCase() &&
                    activeStatuses.includes(existingStatus)
                );
            });

            if (duplicate) {
                throw new Error(
                    "This learner already has an active transfer request."
                );
            }
        }

        const transferId = Utilities.getUuid();
        const timestamp = new Date();

        const row = [
            transferId,                         // 1 TransferID
            learnerUsername,                    // 2 Username
            learner.fullName,                   // 3 FullName
            className,                          // 4 FromClass
            className,                          // 5 ToClass (same class)
            reason,                             // 6 Reason
            "SUBMITTED_TO_CLASS_MANAGER",       // 7 Status
            session.username,                   // 8 RequestedBy
            session.role,                       // 9 RequestedByRole
            timestamp,                          // 10 RequestedAt
            formerManager.username,             // 11 ClassManagerUsername
            "",                                 // 12 ForwardedBy
            "",                                 // 13 ForwardedByRole
            "",                                 // 14 ForwardedAt
            "",                                 // 15 DecisionBy
            "",                                 // 16 DecisionRole
            "",                                 // 17 DecisionAt
            "",                                 // 18 DecisionNote
            parentUsername,                     // 19 ParentUsername
            timestamp,                          // 20 LastUpdatedAt
            "",                                 // 21 ForwardedToRole
            grade,                              // 22 Grade
            fromStream,                         // 23 FromStream
            toStream,                           // 24 ToStream
            receivingManager.username,          // 25 ReceivingManagerUsername
            "PENDING",                          // 26 ReceivingManagerDecision
            "",                                 // 27 ReceivingManagerNote
            "",                                 // 28 ReceivingManagerDecisionAt
            formerManager.username,             // 29 FormerManagerUsername
            "PENDING",                          // 30 FormerManagerDecision
            "",                                 // 31 FormerManagerNote
            "",                                 // 32 FormerManagerDecisionAt
            ""                                  // 33 CompletedAt
        ];

        sheet.appendRow(row);

        appendTransferHistory_(
            transferId,
            learnerUsername,
            "STREAM_TRANSFER_SUBMITTED",
            "",
            "SUBMITTED_TO_CLASS_MANAGER",
            "Current stream: " + fromStream +
                ". Requested stream: " + toStream +
                ". Reason: " + reason,
            session.username,
            session.role
        );

        writeAuditLog(
            session.username,
            session.role,
            "LEARNER_STREAM_TRANSFER_SUBMITTED: " + transferId,
            "SUCCESS",
            "",
            ""
        );

        return {
            success: true,
            transferId: transferId,
            status: "SUBMITTED_TO_CLASS_MANAGER",
            fromStream: fromStream,
            toStream: toStream,
            classManagerUsername: formerManager.username,
            receivingManagerUsername: receivingManager.username,
            message: "Stream transfer request submitted to the current Class Manager."
        };

    } catch (error) {

        return {
            success: false,
            message: error.message
        };

    } finally {

        if (lock && lock.hasLock()) {
            lock.releaseLock();
        }
    }
}

function forwardLearnerTransfer(request) {

    let lock = null;

    try {

        request = request || {};

        const session = getVerifiedSession(request.sessionToken);

        if (!session) {
            throw new Error("Authentication required.");
        }

        if (session.role !== ROLES.TEACHER) {
            throw new Error(
                "Only the assigned current Class Manager may forward this request."
            );
        }

        const transferId = cleanInput(request.transferId);

        const forwardToRole = cleanInput(
            request.forwardToRole
        ).toUpperCase();

        const note = validateInstitutionalText_(
            request.note || "",
            "Forwarding note",
            1500,
            false
        );

        if (!transferId) {
            throw new Error("Transfer ID is required.");
        }

        if (
            ![
                ROLES.SCHOOL_ADMIN,
                ROLES.ICT_ADMIN
            ].includes(forwardToRole)
        ) {
            throw new Error(
                "A request can only be forwarded to the School Admin or ICT Admin."
            );
        }

        lock = LockService.getScriptLock();
        lock.waitLock(15000);

        const sheet = getTransferWorkflowRequestsSheet_();

        const existing = getInstitutionalRecordById_(
            sheet,
            transferId
        );

        const row = existing.row.slice();

        if (row.length < 33) {
            throw new Error(
                "The transfer record does not contain the required 33-column schema."
            );
        }

        if (
            String(row[6] || "").trim().toUpperCase() !==
            "SUBMITTED_TO_CLASS_MANAGER"
        ) {
            throw new Error(
                "This request is not awaiting Class Manager forwarding."
            );
        }

        const username = cleanInput(row[1]);

        if (!username) {
            throw new Error(
                "The transfer request has no learner username."
            );
        }

        const academicRecords = getAcademicLearnerRecords_();

        const academicRecord = academicRecords.find(item =>
            String(item.username || "").trim().toLowerCase() ===
            username.toLowerCase()
        );

        if (!academicRecord) {
            throw new Error(
                "The learner no longer has an active academic enrolment."
            );
        }

        if (
            String(academicRecord.className || "").trim().toLowerCase() !==
                String(row[3] || "").trim().toLowerCase() ||
            String(academicRecord.stream || "").trim().toLowerCase() !==
                String(row[22] || "").trim().toLowerCase() ||
            String(academicRecord.grade || "").trim().toLowerCase() !==
                String(row[21] || "").trim().toLowerCase()
        ) {
            throw new Error(
                "The learner's active class, stream or grade has changed since this request was submitted. The request cannot be forwarded."
            );
        }

        const classManager = getTransferClassManager_(username);

        const assignedManagerUsername = String(
            classManager.username ||
            classManager.teacherUsername ||
            ""
        ).trim().toLowerCase();

        const actingUsername = String(
            session.username || ""
        ).trim().toLowerCase();

        if (
            !assignedManagerUsername ||
            assignedManagerUsername !== actingUsername
        ) {
            throw new Error(
                "You are not the learner's currently assigned Class Manager."
            );
        }

        const recordedManagerUsername = String(
            row[10] || ""
        ).trim().toLowerCase();

        if (
            recordedManagerUsername &&
            recordedManagerUsername !== assignedManagerUsername
        ) {
            throw new Error(
                "The assigned Class Manager has changed. This request must be reviewed against the current allocation."
            );
        }

        const timestamp = new Date();

        const previousStatus = String(row[6] || "");

        row[6] = "FORWARDED_FOR_APPROVAL";
        row[11] = session.username;
        row[12] = session.role;
        row[13] = timestamp;
        row[19] = timestamp;
        row[20] = forwardToRole;

        sheet.getRange(
            existing.rowNumber,
            1,
            1,
            33
        ).setValues([row]);

        appendTransferHistory_(
            transferId,
            username,
            "FORWARDED",
            previousStatus,
            "FORWARDED_FOR_APPROVAL",
            "Forwarded to " + forwardToRole +
                (note ? ". " + note : ""),
            session.username,
            session.role
        );

        writeAuditLog(
            session.username,
            session.role,
            "LEARNER_STREAM_TRANSFER_FORWARDED: " +
                transferId + " TO " + forwardToRole,
            "SUCCESS",
            "",
            ""
        );

        return {
            success: true,
            transferId: transferId,
            status: "FORWARDED_FOR_APPROVAL",
            forwardedToRole: forwardToRole,
            message: "Stream transfer request forwarded to " +
                forwardToRole + " for administrative review."
        };

    } catch (error) {

        return {
            success: false,
            message: error.message
        };

    } finally {

        if (lock && lock.hasLock()) {
            lock.releaseLock();
        }
    }
}

/************************************************
 * LEARNER ENROLMENTS — RETRIEVE
 ************************************************/

function getLearnerEnrolments(request) {

    try {

        request = request || {};

        getInstitutionalAdministrator_(request);

        const sheet = getLearnerEnrolmentsSheet_();
        const lastRow = sheet.getLastRow();

        if (lastRow < 2) {
            return { success: true, enrolments: [] };
        }

        const filterStatus = cleanInput(request.status || "")
            .toUpperCase();

        if (
            filterStatus &&
            !INSTITUTIONAL_CONFIG_.ENROLMENT_STATUSES.includes(filterStatus)
        ) {
            throw new Error("Invalid enrolment status filter.");
        }

        const rows = sheet.getRange(
            2, 1, lastRow - 1, 9
        ).getValues();

        const enrolments = rows
            .filter(row =>
                !filterStatus ||
                String(row[6] || "").trim().toUpperCase() === filterStatus
            )
            .map(row => ({
                enrolmentId: String(row[0] || ""),
                username: String(row[1] || ""),
                fullName: String(row[2] || ""),
                className: String(row[3] || ""),
                stream: String(row[4] || ""),
                academicYear: String(row[5] || ""),
                status: String(row[6] || ""),
                enrolledBy: String(row[7] || ""),
                enrolledAt: row[8] instanceof Date
                    ? row[8].toISOString()
                    : String(row[8] || "")
            }));

        return {
            success: true,
            enrolments: enrolments
        };

    } catch (error) {

        return {
            success: false,
            message: error.message
        };
    }
}

/************************************************
 * LEARNER TRANSFER — APPROVE / REJECT
 ************************************************/

function approveLearnerTransfer(request) {

    let lock = null;

    try {

        request = request || {};

        const session = getInstitutionalAdministrator_(request);
        const transferId = cleanInput(request.transferId);
        const decision = cleanInput(request.status).toUpperCase();

        const decisionNote = validateInstitutionalText_(
            request.decisionNote || "",
            "Decision note",
            1500,
            decision === "REJECTED"
        );

        if (!transferId) {
            throw new Error("Transfer ID is required.");
        }

        if (!["APPROVED", "REJECTED"].includes(decision)) {
            throw new Error("Select APPROVED or REJECTED.");
        }

        if (decision === "REJECTED" && !decisionNote) {
            throw new Error(
                "A reason is required when rejecting a transfer request."
            );
        }

        lock = LockService.getScriptLock();
        lock.waitLock(15000);

        const sheet = getTransferWorkflowRequestsSheet_();

        const existing = getInstitutionalRecordById_(
            sheet,
            transferId
        );

        const row = existing.row.slice();

        if (row.length < 33) {
            throw new Error(
                "The transfer record does not contain the required 33-column schema."
            );
        }

        const currentStatus = String(row[6] || "")
            .trim()
            .toUpperCase();

        if (
            ![
                "FORWARDED_FOR_APPROVAL",
                "PENDING_ADMIN_APPROVAL"
            ].includes(currentStatus)
        ) {
            throw new Error(
                "This request is not awaiting administrative approval."
            );
        }

        if (currentStatus === "FORWARDED_FOR_APPROVAL") {

            const forwardedToRole = String(
                row[20] || ""
            ).trim().toUpperCase();

            if (
                forwardedToRole &&
                forwardedToRole !== session.role
            ) {
                throw new Error(
                    "This request was forwarded to a different administrator role."
                );
            }
        }

        const username = cleanInput(row[1]);

        if (!username) {
            throw new Error(
                "The transfer request has no learner username."
            );
        }

        const timestamp = new Date();

        if (decision === "APPROVED") {

            const learner = getInstitutionalUser_(username);

            if (
                !learner ||
                learner.role !== ROLES.LEARNER ||
                learner.status !== ACCOUNT_STATUS.ACTIVE
            ) {
                throw new Error(
                    "The associated learner account is missing or inactive."
                );
            }

            const grade = cleanInput(row[21]);
            const fromStream = cleanInput(row[22]);
            const toStream = cleanInput(row[23]);
            const className = cleanInput(row[3]);

            if (!grade || !className || !fromStream || !toStream) {
                throw new Error(
                    "The transfer record is missing its grade, class or stream information."
                );
            }

            if (
                fromStream.toLowerCase() ===
                toStream.toLowerCase()
            ) {
                throw new Error(
                    "The destination stream is already the learner's current stream."
                );
            }

            const academicRecords = getAcademicLearnerRecords_();

            const academicRecord = academicRecords.find(item =>
                String(item.username || "").trim().toLowerCase() ===
                username.toLowerCase()
            );

            if (!academicRecord) {
                throw new Error(
                    "The learner no longer has an active academic enrolment."
                );
            }

            if (
                String(academicRecord.className || "").trim().toLowerCase() !==
                    className.toLowerCase() ||
                String(academicRecord.stream || "").trim().toLowerCase() !==
                    fromStream.toLowerCase() ||
                String(academicRecord.grade || "").trim().toLowerCase() !==
                    grade.toLowerCase()
            ) {
                throw new Error(
                    "The learner's active grade, class or stream has changed. Review the request again."
                );
            }

            const enrolmentSheet = getLearnerEnrolmentsSheet_();
            const enrolmentLastRow = enrolmentSheet.getLastRow();

            if (enrolmentLastRow < 2) {
                throw new Error(
                    "No existing learner enrolment was found."
                );
            }

            const enrolments = enrolmentSheet.getRange(
                2,
                1,
                enrolmentLastRow - 1,
                9
            ).getValues();

            const activeEnrolments = [];

            enrolments.forEach((enrolment, index) => {

                if (
                    String(enrolment[1] || "").trim().toLowerCase() ===
                        username.toLowerCase() &&
                    String(enrolment[6] || "").trim().toUpperCase() ===
                        "ACTIVE"
                ) {
                    activeEnrolments.push({
                        rowNumber: index + 2,
                        data: enrolment
                    });
                }
            });

            if (activeEnrolments.length !== 1) {
                throw new Error(
                    "The learner must have exactly one active enrolment."
                );
            }

            const activeEnrolment = activeEnrolments[0].data;

            if (
                String(activeEnrolment[3] || "").trim().toLowerCase() !==
                    className.toLowerCase() ||
                String(activeEnrolment[4] || "").trim().toLowerCase() !==
                    fromStream.toLowerCase() ||
                !String(activeEnrolment[5] || "").trim()
            ) {
                throw new Error(
                    "The active enrolment does not match the requested learner class and current stream, or has no academic year."
                );
            }

            const academicYear = String(
                activeEnrolment[5] || ""
            ).trim();

            const formerManager = getTransferClassManager_(
                username
            );

            const receivingManager = getTransferDestinationManager_(
                grade,
                className,
                toStream,
                academicYear
            );

            const formerManagerUsername = String(
                formerManager.username ||
                formerManager.teacherUsername ||
                ""
            ).trim();

            const receivingManagerUsername = String(
                receivingManager.username ||
                receivingManager.teacherUsername ||
                ""
            ).trim();

            if (
                !formerManagerUsername ||
                !receivingManagerUsername
            ) {
                throw new Error(
                    "Both the former and receiving Class Managers must be assigned before administrative approval."
                );
            }

            if (
                formerManagerUsername.toLowerCase() ===
                receivingManagerUsername.toLowerCase()
            ) {
                throw new Error(
                    "The former and receiving streams must have different Class Managers for independent clearance."
                );
            }

            if (
                String(row[10] || "").trim().toLowerCase() !==
                    formerManagerUsername.toLowerCase() ||
                String(row[28] || "").trim().toLowerCase() !==
                    formerManagerUsername.toLowerCase() ||
                String(row[24] || "").trim().toLowerCase() !==
                    receivingManagerUsername.toLowerCase()
            ) {
                throw new Error(
                    "The Class Manager allocations have changed since the request was submitted. The request must be reviewed against the current allocations."
                );
            }

            row[25] = "PENDING";
            row[26] = "";
            row[27] = "";
            row[29] = "PENDING";
            row[30] = "";
            row[31] = "";

            row[6] =
                "ADMIN_APPROVED_AWAITING_CLASS_MANAGER_CONFIRMATION";

        } else {

            row[6] = "ADMIN_REJECTED";
        }

        row[14] = session.username;
        row[15] = session.role;
        row[16] = timestamp;
        row[17] = decisionNote;
        row[19] = timestamp;

        sheet.getRange(
            existing.rowNumber,
            1,
            1,
            33
        ).setValues([row]);

        appendTransferHistory_(
            transferId,
            username,
            decision === "APPROVED"
                ? "ADMIN_APPROVED"
                : "ADMIN_REJECTED",
            currentStatus,
            row[6],
            decisionNote ||
                "Administrative approval recorded. Awaiting independent Class Manager decisions.",
            session.username,
            session.role
        );

        writeAuditLog(
            session.username,
            session.role,
            "LEARNER_STREAM_TRANSFER_ADMIN_" +
                decision + ": " + transferId,
            "SUCCESS",
            "",
            ""
        );

        return {
            success: true,
            transferId: transferId,
            status: row[6],
            message: decision === "APPROVED"
                ? "Administrative approval recorded. The learner's enrolment remains unchanged until both Class Managers approve."
                : "Stream transfer request rejected by the administrator."
        };

    } catch (error) {

        return {
            success: false,
            message: error.message
        };

    } finally {

        if (lock && lock.hasLock()) {
            lock.releaseLock();
        }
    }
}


/************************************************
 * ADMISSION APPLICATIONS — RETRIEVE
 ************************************************/

function getAdmissionApplications(request) {

    try {

        request = request || {};

        getInstitutionalAdministrator_(request);

        const sheet = getAdmissionApplicationsSheet_();
        const lastRow = sheet.getLastRow();

        if (lastRow < 2) {
            return { success: true, applications: [] };
        }

        const filterStatus = cleanInput(request.status || "")
            .toUpperCase();

        if (
            filterStatus &&
            !INSTITUTIONAL_CONFIG_.ADMISSION_STATUSES.includes(filterStatus)
        ) {
            throw new Error("Invalid admission status filter.");
        }

        const rows = sheet.getRange(
            2, 1, lastRow - 1, 15
        ).getValues();

        const applications = rows
            .filter(row =>
                !filterStatus ||
                String(row[10] || "").trim().toUpperCase() === filterStatus
            )
            .map(row => ({
                applicationId: String(row[0] || ""),
                applicantName: String(row[1] || ""),
                dateOfBirth: row[2] instanceof Date
                    ? Utilities.formatDate(
                        row[2],
                        Session.getScriptTimeZone(),
                        "yyyy-MM-dd"
                    )
                    : String(row[2] || ""),
                gender: String(row[3] || ""),
                applyingForClass: String(row[4] || ""),
                guardianName: String(row[5] || ""),
                guardianPhone: String(row[6] || ""),
                guardianEmail: String(row[7] || ""),
                previousSchool: String(row[8] || ""),
                notes: String(row[9] || ""),
                status: String(row[10] || ""),
                submittedBy: String(row[11] || ""),
                submittedAt: row[12] instanceof Date
                    ? row[12].toISOString()
                    : String(row[12] || ""),
                reviewedBy: String(row[13] || ""),
                reviewedAt: row[14] instanceof Date
                    ? row[14].toISOString()
                    : String(row[14] || "")
            }));

        return {
            success: true,
            applications: applications
        };

    } catch (error) {

        return {
            success: false,
            message: error.message
        };
    }
}


/************************************************
 * ADMISSION APPLICATIONS — REVIEW
 ************************************************/

function reviewAdmissionApplication(request) {

    let lock = null;

    try {

        request = request || {};

        const session = getInstitutionalAdministrator_(request);
        const applicationId = cleanInput(request.applicationId);
        const decision = cleanInput(request.status).toUpperCase();

        if (!applicationId) {
            throw new Error("Application ID is required.");
        }

        if (
            ![
                "UNDER_REVIEW",
                "ACCEPTED",
                "REJECTED",
                "WAITLISTED"
            ].includes(decision)
        ) {
            throw new Error("Invalid admission review decision.");
        }

        lock = LockService.getScriptLock();
        lock.waitLock(15000);

        const sheet = getAdmissionApplicationsSheet_();
        const lastRow = sheet.getLastRow();

        if (lastRow < 2) {
            throw new Error("No admission applications were found.");
        }

        const rows = sheet.getRange(
            2, 1, lastRow - 1, 15
        ).getValues();

        let targetRow = -1;
        let currentStatus = "";

        for (let i = 0; i < rows.length; i++) {

            if (String(rows[i][0] || "").trim() === applicationId) {
                targetRow = i + 2;
                currentStatus = String(rows[i][10] || "")
                    .trim()
                    .toUpperCase();
                break;
            }
        }

        if (targetRow === -1) {
            throw new Error("Admission application not found.");
        }

        if (!["SUBMITTED", "UNDER_REVIEW"].includes(currentStatus)) {
            throw new Error(
                "This application has already received a final decision."
            );
        }

        const timestamp = new Date();

        sheet.getRange(targetRow, 11).setValue(decision);

        sheet.getRange(targetRow, 14, 1, 2)
            .setValues([[
                session.username,
                timestamp
            ]]);

        writeAuditLog(
            session.username,
            session.role,
            "ADMISSION_APPLICATION_REVIEWED: " + applicationId,
            currentStatus + " -> " + decision,
            "",
            ""
        );

        return {
            success: true,
            applicationId: applicationId,
            status: decision,
            message: "Admission application review saved."
        };

    } catch (error) {

        return {
            success: false,
            message: error.message
        };

    } finally {

        if (lock && lock.hasLock()) {
            lock.releaseLock();
        }
    }
}


/************************************************
 * LEARNER TRANSFERS — RETRIEVE
 ************************************************/

function getLearnerTransfers(request) {

    try {

        request = request || {};

        const session = getVerifiedSession(request.sessionToken);

        if (!session) {
            throw new Error("Authentication required.");
        }

        const permittedRoles = [
            ROLES.ICT_ADMIN,
            ROLES.SCHOOL_ADMIN,
            ROLES.TEACHER,
            ROLES.LEARNER,
            ROLES.PARENT
        ];

        if (!permittedRoles.includes(session.role)) {
            throw new Error(
                "You are not authorized to view transfer requests."
            );
        }

        const filterStatus = cleanInput(
            request.status || ""
        ).toUpperCase();

        const validStatuses = [
            "SUBMITTED_TO_CLASS_MANAGER",
            "FORWARDED_FOR_APPROVAL",
            "PENDING_ADMIN_APPROVAL",
            "ADMIN_APPROVED_AWAITING_CLASS_MANAGER_CONFIRMATION",
            "WAITING_FOR_FORMER_CLASS_MANAGER_CLEARANCE",
            "WAITING_FOR_RECEIVING_CLASS_MANAGER_APPROVAL",
            "ADMIN_REJECTED",
            "CLASS_MANAGER_REJECTED",
            "TRANSFER_COMPLETED"
        ];

        if (
            filterStatus &&
            !validStatuses.includes(filterStatus)
        ) {
            throw new Error("Invalid transfer status filter.");
        }

        const actorUsername = String(
            session.username || ""
        ).trim().toLowerCase();

        let linkedLearnerUsername = "";

        if (session.role === ROLES.PARENT) {

            const profileIndex = getUserProfileStorageIndex_();

            const parentProfile = profileIndex[actorUsername];

            if (
                !parentProfile ||
                parentProfile.role !== ROLES.PARENT ||
                !parentProfile.linkedLearnerUsername
            ) {
                throw new Error(
                    "Your parent account is not linked to a learner."
                );
            }

            linkedLearnerUsername = String(
                parentProfile.linkedLearnerUsername
            ).trim().toLowerCase();
        }

        const sheet = getTransferWorkflowRequestsSheet_();
        const lastRow = sheet.getLastRow();

        if (lastRow < 2) {
            return {
                success: true,
                transfers: []
            };
        }

        const rows = sheet.getRange(
            2, 1, lastRow - 1, 33
        ).getValues();

        const toISO = value => {

            if (value instanceof Date) {
                return value.toISOString();
            }

            return String(value || "");
        };

        const transfers = [];

        rows.forEach(row => {

            const username = String(row[1] || "").trim();
            const normalizedUsername = username.toLowerCase();

            const status = String(row[6] || "")
                .trim()
                .toUpperCase();

            if (
                filterStatus &&
                status !== filterStatus
            ) {
                return;
            }

            const requestedBy = String(
                row[7] || ""
            ).trim().toLowerCase();

            const forwardedBy = String(
                row[11] || ""
            ).trim().toLowerCase();

            const originalClassManager = String(
                row[10] || ""
            ).trim().toLowerCase();

            const receivingManager = String(
                row[24] || ""
            ).trim().toLowerCase();

            const formerManager = String(
                row[28] || ""
            ).trim().toLowerCase();

            let authorized = false;

            if (
                session.role === ROLES.ICT_ADMIN ||
                session.role === ROLES.SCHOOL_ADMIN
            ) {

                authorized = true;

            } else if (session.role === ROLES.LEARNER) {

                authorized =
                    normalizedUsername === actorUsername;

            } else if (session.role === ROLES.PARENT) {

                authorized =
                    normalizedUsername === linkedLearnerUsername;

            } else if (session.role === ROLES.TEACHER) {

                authorized =
                    actorUsername === requestedBy ||
                    actorUsername === forwardedBy ||
                    actorUsername === originalClassManager ||
                    actorUsername === receivingManager ||
                    actorUsername === formerManager;
            }

            if (!authorized) {
                return;
            }

            transfers.push({

                transferId: String(row[0] || ""),
                username: username,
                fullName: String(row[2] || ""),

                fromClass: String(row[3] || ""),
                toClass: String(row[4] || ""),
                reason: String(row[5] || ""),
                status: status,

                requestedBy: String(row[7] || ""),
                requestedByRole: String(row[8] || ""),
                requestedAt: toISO(row[9]),

                classManagerUsername: String(row[10] || ""),

                forwardedBy: String(row[11] || ""),
                forwardedByRole: String(row[12] || ""),
                forwardedAt: toISO(row[13]),

                decisionBy: String(row[14] || ""),
                decisionRole: String(row[15] || ""),
                decisionAt: toISO(row[16]),
                decisionNote: String(row[17] || ""),

                parentUsername: String(row[18] || ""),
                lastUpdatedAt: toISO(row[19]),
                forwardedToRole: String(row[20] || ""),

                grade: String(row[21] || ""),
                fromStream: String(row[22] || ""),
                toStream: String(row[23] || ""),

                receivingManagerUsername: String(row[24] || ""),
                receivingManagerDecision: String(row[25] || ""),
                receivingManagerNote: String(row[26] || ""),
                receivingManagerDecisionAt: toISO(row[27]),

                formerManagerUsername: String(row[28] || ""),
                formerManagerDecision: String(row[29] || ""),
                formerManagerNote: String(row[30] || ""),
                formerManagerDecisionAt: toISO(row[31]),

                completedAt: toISO(row[32])
            });
        });

        transfers.sort((a, b) =>
            String(b.requestedAt).localeCompare(
                String(a.requestedAt)
            )
        );

        return {
            success: true,
            transfers: transfers
        };

    } catch (error) {

        return {
            success: false,
            message: error.message
        };
    }
}

function requestLearnerTransfer(request) {

    let lock = null;

    try {

        request = request || {};

        const session = getVerifiedSession(request.sessionToken);

        if (!session) {
            throw new Error("Authentication required.");
        }

        if (
            ![
                ROLES.LEARNER,
                ROLES.PARENT
            ].includes(session.role)
        ) {
            throw new Error(
                "Only a learner or the learner's linked parent may submit a stream transfer request."
            );
        }

        const toStream = validateInstitutionalText_(
            request.toStream,
            "Destination stream",
            60,
            true
        );

        const reason = validateInstitutionalText_(
            request.reason,
            "Transfer reason",
            1500,
            true
        );

        lock = LockService.getScriptLock();
        lock.waitLock(15000);

        let learnerUsername = "";
        let parentUsername = "";

        if (session.role === ROLES.LEARNER) {

            learnerUsername = cleanInput(session.username);

        } else {

            const profiles = getUserProfileStorageIndex_();
            const parentProfile = profiles[
                String(session.username).trim().toLowerCase()
            ];

            if (
                !parentProfile ||
                parentProfile.role !== ROLES.PARENT ||
                !parentProfile.linkedLearnerUsername
            ) {
                throw new Error(
                    "Your parent account is not linked to a learner."
                );
            }

            learnerUsername = cleanInput(
                parentProfile.linkedLearnerUsername
            );

            parentUsername = cleanInput(session.username);
        }

        if (!learnerUsername) {
            throw new Error("Learner username is required.");
        }

        const learner = getInstitutionalUser_(learnerUsername);

        if (
            !learner ||
            learner.role !== ROLES.LEARNER ||
            learner.status !== ACCOUNT_STATUS.ACTIVE
        ) {
            throw new Error(
                "The linked learner account is missing or inactive."
            );
        }

        const academicRecords = getAcademicLearnerRecords_();

        const academicRecord = academicRecords.find(item =>
            String(item.username || "").trim().toLowerCase() ===
            learnerUsername.toLowerCase()
        );

        if (!academicRecord) {
            throw new Error(
                "The learner has no active academic enrolment."
            );
        }

        const grade = cleanInput(academicRecord.grade);
        const className = cleanInput(academicRecord.className);
        const fromStream = cleanInput(academicRecord.stream);
        const academicYear = cleanInput(academicRecord.academicYear);

        if (
            !grade ||
            !className ||
            !fromStream ||
            !academicYear
        ) {
            throw new Error(
                "The learner's active enrolment is missing grade, class, stream or academic year information."
            );
        }

        if (
            fromStream.toLowerCase() ===
            toStream.toLowerCase()
        ) {
            throw new Error(
                "The destination stream is already the learner's current stream."
            );
        }

        const formerManager = getTransferClassManager_(
            learnerUsername
        );

        const receivingManager = getTransferDestinationManager_(
            grade,
            className,
            toStream,
            academicYear
        );

        if (
            String(formerManager.username).trim().toLowerCase() ===
            String(receivingManager.username).trim().toLowerCase()
        ) {
            throw new Error(
                "The same teacher is allocated as Class Manager for both streams. The transfer requires separate receiving and former Class Managers."
            );
        }

        const sheet = getTransferWorkflowRequestsSheet_();
        const lastRow = sheet.getLastRow();

        const activeStatuses = [
            "SUBMITTED_TO_CLASS_MANAGER",
            "FORWARDED_FOR_APPROVAL",
            "PENDING_ADMIN_APPROVAL",
            "ADMIN_APPROVED_AWAITING_CLASS_MANAGER_CONFIRMATION",
            "WAITING_FOR_FORMER_CLASS_MANAGER_CLEARANCE",
            "WAITING_FOR_RECEIVING_CLASS_MANAGER_APPROVAL"
        ];

        if (lastRow >= 2) {

            const existingRows = sheet.getRange(
                2,
                1,
                lastRow - 1,
                33
            ).getValues();

            const duplicate = existingRows.some(row => {

                const existingUsername = String(
                    row[1] || ""
                ).trim().toLowerCase();

                const existingStatus = String(
                    row[6] || ""
                ).trim().toUpperCase();

                return (
                    existingUsername === learnerUsername.toLowerCase() &&
                    activeStatuses.includes(existingStatus)
                );
            });

            if (duplicate) {
                throw new Error(
                    "This learner already has an active transfer request."
                );
            }
        }

        const transferId = Utilities.getUuid();
        const timestamp = new Date();

        const row = [
            transferId,                         // 1 TransferID
            learnerUsername,                    // 2 Username
            learner.fullName,                   // 3 FullName
            className,                          // 4 FromClass
            className,                          // 5 ToClass (same class)
            reason,                             // 6 Reason
            "SUBMITTED_TO_CLASS_MANAGER",       // 7 Status
            session.username,                   // 8 RequestedBy
            session.role,                       // 9 RequestedByRole
            timestamp,                          // 10 RequestedAt
            formerManager.username,             // 11 ClassManagerUsername
            "",                                 // 12 ForwardedBy
            "",                                 // 13 ForwardedByRole
            "",                                 // 14 ForwardedAt
            "",                                 // 15 DecisionBy
            "",                                 // 16 DecisionRole
            "",                                 // 17 DecisionAt
            "",                                 // 18 DecisionNote
            parentUsername,                     // 19 ParentUsername
            timestamp,                          // 20 LastUpdatedAt
            "",                                 // 21 ForwardedToRole
            grade,                              // 22 Grade
            fromStream,                         // 23 FromStream
            toStream,                           // 24 ToStream
            receivingManager.username,          // 25 ReceivingManagerUsername
            "PENDING",                          // 26 ReceivingManagerDecision
            "",                                 // 27 ReceivingManagerNote
            "",                                 // 28 ReceivingManagerDecisionAt
            formerManager.username,             // 29 FormerManagerUsername
            "PENDING",                          // 30 FormerManagerDecision
            "",                                 // 31 FormerManagerNote
            "",                                 // 32 FormerManagerDecisionAt
            ""                                  // 33 CompletedAt
        ];

        sheet.appendRow(row);

        appendTransferHistory_(
            transferId,
            learnerUsername,
            "STREAM_TRANSFER_SUBMITTED",
            "",
            "SUBMITTED_TO_CLASS_MANAGER",
            "Current stream: " + fromStream +
                ". Requested stream: " + toStream +
                ". Reason: " + reason,
            session.username,
            session.role
        );

        writeAuditLog(
            session.username,
            session.role,
            "LEARNER_STREAM_TRANSFER_SUBMITTED: " + transferId,
            "SUCCESS",
            "",
            ""
        );

        return {
            success: true,
            transferId: transferId,
            status: "SUBMITTED_TO_CLASS_MANAGER",
            fromStream: fromStream,
            toStream: toStream,
            classManagerUsername: formerManager.username,
            receivingManagerUsername: receivingManager.username,
            message: "Stream transfer request submitted to the current Class Manager."
        };

    } catch (error) {

        return {
            success: false,
            message: error.message
        };

    } finally {

        if (lock && lock.hasLock()) {
            lock.releaseLock();
        }
    }
}


function forwardLearnerTransfer(request) {

    let lock = null;

    try {

        request = request || {};

        const session = getVerifiedSession(request.sessionToken);

        if (!session || session.role !== ROLES.TEACHER) {
            throw new Error("Only a Class Manager may forward this request.");
        }

        const transferId = cleanInput(request.transferId);
        const forwardToRole = cleanInput(request.forwardToRole).toUpperCase();

        const note = validateInstitutionalText_(
            request.note || "",
            "Forwarding note",
            1500,
            false
        );

        if (!transferId) {
            throw new Error("Transfer ID is required.");
        }

        if (![ROLES.SCHOOL_ADMIN, ROLES.ICT_ADMIN].includes(forwardToRole)) {
            throw new Error("Select a valid administrator role.");
        }

        lock = LockService.getScriptLock();
        lock.waitLock(15000);

        const sheet = getTransferWorkflowRequestsSheet_();
        const existing = getInstitutionalRecordById_(sheet, transferId);
        const row = existing.row;

        if (
            String(row[6] || "").trim().toUpperCase() !==
            "SUBMITTED_TO_CLASS_MANAGER"
        ) {
            throw new Error("This request is not awaiting Class Manager forwarding.");
        }

        const manager = getTransferClassManager_(row[1]);
        const managerUsername = String(
            manager.username || manager.teacherUsername || ""
        ).trim().toLowerCase();

        if (
            managerUsername !==
            String(session.username).trim().toLowerCase()
        ) {
            throw new Error("You are not the learner's current Class Manager.");
        }

        const timestamp = new Date();

        sheet.getRange(existing.rowNumber, 7).setValue(
            "FORWARDED_FOR_APPROVAL"
        );

        sheet.getRange(existing.rowNumber, 12, 1, 3).setValues([[
            session.username,
            session.role,
            timestamp
        ]]);

        sheet.getRange(existing.rowNumber, 20).setValue(timestamp);
        sheet.getRange(existing.rowNumber, 21).setValue(forwardToRole);

        appendTransferHistory_(
            transferId,
            row[1],
            "FORWARDED",
            "SUBMITTED_TO_CLASS_MANAGER",
            "FORWARDED_FOR_APPROVAL",
            "Forwarded to " + forwardToRole +
                (note ? ". " + note : ""),
            session.username,
            session.role
        );

        writeAuditLog(
            session.username,
            session.role,
            "LEARNER_TRANSFER_FORWARDED: " + transferId,
            "SUCCESS",
            "",
            ""
        );

        return {
            success: true,
            transferId: transferId,
            status: "FORWARDED_FOR_APPROVAL",
            forwardedToRole: forwardToRole,
            message: "Transfer request forwarded for administrative review."
        };

    } catch (error) {

        return {
            success: false,
            message: error.message
        };

    } finally {

        if (lock && lock.hasLock()) {
            lock.releaseLock();
        }
    }
}


function approveLearnerTransfer(request) {

    let lock = null;

    try {

        request = request || {};

        const session = getInstitutionalAdministrator_(request);
        const transferId = cleanInput(request.transferId);
        const decision = cleanInput(request.status).toUpperCase();

        const decisionNote = validateInstitutionalText_(
            request.decisionNote || "",
            "Decision note",
            1500,
            false
        );

        if (!transferId) {
            throw new Error("Transfer ID is required.");
        }

        if (!["APPROVED", "REJECTED"].includes(decision)) {
            throw new Error("Select APPROVED or REJECTED.");
        }

        if (decision === "REJECTED" && !decisionNote) {
            throw new Error(
                "A reason is required when rejecting a transfer request."
            );
        }

        lock = LockService.getScriptLock();
        lock.waitLock(15000);

        const sheet = getTransferWorkflowRequestsSheet_();

        const existing = getInstitutionalRecordById_(
            sheet,
            transferId
        );

        const row = existing.row;

        const currentStatus = String(row[6] || "")
            .trim()
            .toUpperCase();

        if (
            ![
                "FORWARDED_FOR_APPROVAL",
                "PENDING_ADMIN_APPROVAL"
            ].includes(currentStatus)
        ) {
            throw new Error(
                "This request is not awaiting administrative approval."
            );
        }

        if (currentStatus === "FORWARDED_FOR_APPROVAL") {

            const forwardedToRole = String(
                row[20] || ""
            ).trim().toUpperCase();

            if (
                forwardedToRole &&
                forwardedToRole !== session.role
            ) {
                throw new Error(
                    "This request was forwarded to a different administrator role."
                );
            }
        }

        const username = cleanInput(row[1]);

        if (!username) {
            throw new Error(
                "The transfer request has no learner username."
            );
        }

        let newStatus = decision;

        if (decision === "APPROVED") {

            const learner = getInstitutionalUser_(username);

            if (
                learner.role !== ROLES.LEARNER ||
                learner.status !== ACCOUNT_STATUS.ACTIVE
            ) {
                throw new Error(
                    "The associated learner account is not active."
                );
            }

            const grade = String(row[21] || "").trim();
            const fromClass = String(row[3] || "").trim();
            const fromStream = String(row[22] || "").trim();
            const toStream = String(row[23] || "").trim();

            const receivingManager = String(
                row[24] || ""
            ).trim();

            const formerManager = String(
                row[28] || ""
            ).trim();

            if (
                !grade ||
                !fromClass ||
                !fromStream ||
                !toStream
            ) {
                throw new Error(
                    "The transfer request is missing its grade, class or stream information."
                );
            }

            if (
                fromStream.toLowerCase() ===
                toStream.toLowerCase()
            ) {
                throw new Error(
                    "The destination stream must differ from the current stream."
                );
            }

            if (!receivingManager || !formerManager) {
                throw new Error(
                    "Both the receiving and former Class Managers must be assigned before administrative approval."
                );
            }

            const enrolmentSheet = getLearnerEnrolmentsSheet_();
            const enrolmentLastRow = enrolmentSheet.getLastRow();

            if (enrolmentLastRow < 2) {
                throw new Error(
                    "No learner enrolment records were found."
                );
            }

            const enrolments = enrolmentSheet.getRange(
                2, 1, enrolmentLastRow - 1, 9
            ).getValues();

            const activeEnrolments = enrolments.filter(item =>
                String(item[1] || "").trim().toLowerCase() ===
                    username.toLowerCase() &&
                String(item[6] || "").trim().toUpperCase() ===
                    "ACTIVE"
            );

            if (activeEnrolments.length !== 1) {
                throw new Error(
                    "The learner must have exactly one active enrolment."
                );
            }

            const activeEnrolment = activeEnrolments[0];

            if (
                String(activeEnrolment[3] || "").trim().toLowerCase() !==
                    fromClass.toLowerCase() ||
                String(activeEnrolment[4] || "").trim().toLowerCase() !==
                    fromStream.toLowerCase()
            ) {
                throw new Error(
                    "The learner's active enrolment no longer matches the original class and stream in this request."
                );
            }

            if (
                String(activeEnrolment[5] || "").trim() === ""
            ) {
                throw new Error(
                    "The learner's active enrolment has no academic year."
                );
            }

            newStatus =
                "ADMIN_APPROVED_AWAITING_CLASS_MANAGER_CONFIRMATION";
        }

        const timestamp = new Date();

        sheet.getRange(
            existing.rowNumber,
            7
        ).setValue(newStatus);

        sheet.getRange(
            existing.rowNumber,
            15,
            1,
            4
        ).setValues([[
            session.username,
            session.role,
            timestamp,
            decisionNote
        ]]);

        sheet.getRange(
            existing.rowNumber,
            20
        ).setValue(timestamp);

        appendTransferHistory_(
            transferId,
            username,
            "ADMIN_" + decision,
            currentStatus,
            newStatus,
            decisionNote,
            session.username,
            session.role
        );

        writeAuditLog(
            session.username,
            session.role,
            "LEARNER_TRANSFER_ADMIN_" + decision + ": " + transferId,
            "SUCCESS",
            "",
            ""
        );

        return {
            success: true,
            transferId: transferId,
            status: newStatus,
            message: decision === "APPROVED"
                ? "Administrative approval recorded. The transfer is now awaiting both Class Managers."
                : "Transfer request rejected by administration."
        };

    } catch (error) {

        return {
            success: false,
            message: error.message
        };

    } finally {

        if (lock && lock.hasLock()) {
            lock.releaseLock();
        }
    }
}


function decideLearnerTransferClassManager(request) {

    let lock = null;

    try {

        request = request || {};

        const session = getVerifiedSession(request.sessionToken);

        if (!session || session.role !== ROLES.TEACHER) {
            throw new Error(
                "Only an assigned Class Manager may decide this stage."
            );
        }

        const transferId = cleanInput(request.transferId);
        const stage = cleanInput(request.stage).toUpperCase();
        const decision = cleanInput(request.status).toUpperCase();

        const note = validateInstitutionalText_(
            request.note || "",
            "Decision note",
            1500,
            decision === "REJECTED"
        );

        if (!transferId) {
            throw new Error("Transfer ID is required.");
        }

        if (!["RECEIVING", "FORMER"].includes(stage)) {
            throw new Error("Invalid Class Manager decision stage.");
        }

        if (!["APPROVED", "REJECTED"].includes(decision)) {
            throw new Error("Select APPROVED or REJECTED.");
        }

        if (decision === "REJECTED" && !note) {
            throw new Error(
                "A reason is required when rejecting a transfer request."
            );
        }

        lock = LockService.getScriptLock();
        lock.waitLock(15000);

        const sheet = getTransferWorkflowRequestsSheet_();

        const existing = getInstitutionalRecordById_(
            sheet,
            transferId
        );

        const row = existing.row.slice();

        if (row.length < 33) {
            throw new Error(
                "The transfer record does not contain the required 33-column schema."
            );
        }

        const currentStatus = String(row[6] || "")
            .trim()
            .toUpperCase();

        if (![
            "ADMIN_APPROVED_AWAITING_CLASS_MANAGER_CONFIRMATION",
            "WAITING_FOR_FORMER_CLASS_MANAGER_CLEARANCE",
            "WAITING_FOR_RECEIVING_CLASS_MANAGER_APPROVAL"
        ].includes(currentStatus)) {
            throw new Error(
                "This request is not awaiting a Class Manager decision."
            );
        }

        const username = cleanInput(row[1]);
        const className = cleanInput(row[3]);
        const grade = cleanInput(row[21]);
        const fromStream = cleanInput(row[22]);
        const toStream = cleanInput(row[23]);

        if (
            !username ||
            !className ||
            !grade ||
            !fromStream ||
            !toStream
        ) {
            throw new Error(
                "The transfer record is missing learner, grade, class or stream information."
            );
        }

        if (
            fromStream.toLowerCase() ===
            toStream.toLowerCase()
        ) {
            throw new Error(
                "The destination stream matches the current stream."
            );
        }

        const academicRecords = getAcademicLearnerRecords_();

        const academicRecord = academicRecords.find(item =>
            String(item.username || "").trim().toLowerCase() ===
            username.toLowerCase()
        );

        if (!academicRecord) {
            throw new Error(
                "The learner no longer has an active academic enrolment."
            );
        }

        if (
            String(academicRecord.className || "").trim().toLowerCase() !==
                className.toLowerCase() ||
            String(academicRecord.stream || "").trim().toLowerCase() !==
                fromStream.toLowerCase() ||
            String(academicRecord.grade || "").trim().toLowerCase() !==
                grade.toLowerCase()
        ) {
            throw new Error(
                "The learner's active grade, class or stream has changed. This transfer cannot proceed."
            );
        }

        const academicYear = String(
            academicRecord.academicYear || ""
        ).trim();

        if (!academicYear) {
            throw new Error(
                "The learner's active enrolment has no academic year."
            );
        }

        const formerManager = getTransferClassManager_(
            username
        );

        const receivingManager = getTransferDestinationManager_(
            grade,
            className,
            toStream,
            academicYear
        );

        const formerManagerUsername = String(
            formerManager.username || ""
        ).trim();

        const receivingManagerUsername = String(
            receivingManager.username || ""
        ).trim();

        if (
            !formerManagerUsername ||
            !receivingManagerUsername
        ) {
            throw new Error(
                "Both streams must have an assigned Class Manager."
            );
        }

        if (
            formerManagerUsername.toLowerCase() ===
            receivingManagerUsername.toLowerCase()
        ) {
            throw new Error(
                "The former and receiving streams must have different Class Managers."
            );
        }

        if (
            String(row[10] || "").trim().toLowerCase() !==
                formerManagerUsername.toLowerCase() ||
            String(row[28] || "").trim().toLowerCase() !==
                formerManagerUsername.toLowerCase() ||
            String(row[24] || "").trim().toLowerCase() !==
                receivingManagerUsername.toLowerCase()
        ) {
            throw new Error(
                "The Class Manager allocations have changed since administrative approval. The request must be reviewed again."
            );
        }

        const actingUsername = String(
            session.username || ""
        ).trim().toLowerCase();

        const expectedManager = stage === "RECEIVING"
            ? receivingManagerUsername
            : formerManagerUsername;

        if (actingUsername !== expectedManager.toLowerCase()) {
            throw new Error(
                "You are not the currently assigned Class Manager for this decision stage."
            );
        }

        const decisionIndex = stage === "RECEIVING" ? 25 : 29;
        const noteIndex = stage === "RECEIVING" ? 26 : 30;
        const dateIndex = stage === "RECEIVING" ? 27 : 31;

        if (
            String(row[decisionIndex] || "").trim().toUpperCase() !==
            "PENDING"
        ) {
            throw new Error(
                "A decision has already been recorded for this Class Manager stage."
            );
        }

        const timestamp = new Date();

        const receivingDecision = stage === "RECEIVING"
            ? decision
            : String(row[25] || "").trim().toUpperCase();

        const formerDecision = stage === "FORMER"
            ? decision
            : String(row[29] || "").trim().toUpperCase();

        let newStatus = currentStatus;

        if (decision === "REJECTED") {

            newStatus = "CLASS_MANAGER_REJECTED";

        } else if (
            receivingDecision === "APPROVED" &&
            formerDecision === "APPROVED"
        ) {

            const enrolmentSheet = getLearnerEnrolmentsSheet_();
            const lastRow = enrolmentSheet.getLastRow();

            if (lastRow < 2) {
                throw new Error(
                    "No learner enrolment records were found."
                );
            }

            const enrolments = enrolmentSheet.getRange(
                2,
                1,
                lastRow - 1,
                9
            ).getValues();

            const activeEnrolments = [];

            enrolments.forEach((item, index) => {

                if (
                    String(item[1] || "").trim().toLowerCase() ===
                        username.toLowerCase() &&
                    String(item[6] || "").trim().toUpperCase() ===
                        "ACTIVE"
                ) {
                    activeEnrolments.push({
                        rowNumber: index + 2,
                        data: item
                    });
                }
            });

            if (activeEnrolments.length !== 1) {
                throw new Error(
                    "The learner must have exactly one active enrolment before transfer completion."
                );
            }

            const oldEnrolment = activeEnrolments[0];
            const oldData = oldEnrolment.data;

            if (
                String(oldData[3] || "").trim().toLowerCase() !==
                    className.toLowerCase() ||
                String(oldData[4] || "").trim().toLowerCase() !==
                    fromStream.toLowerCase() ||
                String(oldData[5] || "").trim() !== academicYear
            ) {
                throw new Error(
                    "The learner's active enrolment no longer matches the approved transfer request."
                );
            }

            const learner = getInstitutionalUser_(username);

            if (
                !learner ||
                learner.role !== ROLES.LEARNER ||
                learner.status !== ACCOUNT_STATUS.ACTIVE
            ) {
                throw new Error(
                    "The learner account is missing or inactive."
                );
            }

            const completedRow = row.slice();

            completedRow[decisionIndex] = decision;
            completedRow[noteIndex] = note;
            completedRow[dateIndex] = timestamp;
            completedRow[6] = "TRANSFER_COMPLETED";
            completedRow[19] = timestamp;
            completedRow[32] = timestamp;

            let newEnrolmentRow = -1;
            let oldEnrolmentUpdated = false;
            let transferRowUpdated = false;

            try {

                enrolmentSheet.appendRow([
                    Utilities.getUuid(),
                    username,
                    String(oldData[2] || learner.fullName || ""),
                    className,
                    toStream,
                    academicYear,
                    "ACTIVE",
                    session.username,
                    timestamp
                ]);

                newEnrolmentRow = enrolmentSheet.getLastRow();

                enrolmentSheet.getRange(
                    oldEnrolment.rowNumber,
                    7
                ).setValue("TRANSFERRED");

                oldEnrolmentUpdated = true;

                sheet.getRange(
                    existing.rowNumber,
                    1,
                    1,
                    33
                ).setValues([completedRow]);

                transferRowUpdated = true;

                appendTransferHistory_(
                    transferId,
                    username,
                    "CLASS_MANAGER_" + stage + "_APPROVED",
                    currentStatus,
                    "TRANSFER_COMPLETED",
                    note || "Both Class Managers approved. Learner enrolment moved to destination stream.",
                    session.username,
                    session.role
                );

            } catch (writeError) {

                if (transferRowUpdated) {
                    sheet.getRange(
                        existing.rowNumber,
                        1,
                        1,
                        33
                    ).setValues([row]);
                }

                if (oldEnrolmentUpdated) {
                    enrolmentSheet.getRange(
                        oldEnrolment.rowNumber,
                        7
                    ).setValue(oldData[6]);
                }

                if (newEnrolmentRow > 0) {
                    enrolmentSheet.deleteRow(newEnrolmentRow);
                }

                throw writeError;
            }

            writeAuditLog(
                session.username,
                session.role,
                "LEARNER_STREAM_TRANSFER_COMPLETED: " + transferId,
                "SUCCESS",
                "",
                ""
            );

            return {
                success: true,
                transferId: transferId,
                status: "TRANSFER_COMPLETED",
                message: "Both Class Managers approved. The learner's active enrolment is now in the destination stream."
            };
        }

        if (decision !== "REJECTED") {

            newStatus = stage === "RECEIVING"
                ? "WAITING_FOR_FORMER_CLASS_MANAGER_CLEARANCE"
                : "WAITING_FOR_RECEIVING_CLASS_MANAGER_APPROVAL";
        }

        row[decisionIndex] = decision;
        row[noteIndex] = note;
        row[dateIndex] = timestamp;
        row[6] = newStatus;
        row[19] = timestamp;

        sheet.getRange(
            existing.rowNumber,
            1,
            1,
            33
        ).setValues([row]);

        appendTransferHistory_(
            transferId,
            username,
            "CLASS_MANAGER_" + stage + "_" + decision,
            currentStatus,
            newStatus,
            note || "Class Manager approved this stage.",
            session.username,
            session.role
        );

        writeAuditLog(
            session.username,
            session.role,
            "LEARNER_STREAM_TRANSFER_CLASS_MANAGER_" +
                stage + "_" + decision + ": " + transferId,
            "SUCCESS",
            "",
            ""
        );

        return {
            success: true,
            transferId: transferId,
            status: newStatus,
            message: decision === "REJECTED"
                ? "The transfer was rejected at the Class Manager stage."
                : "Your Class Manager decision has been recorded."
        };

    } catch (error) {

        return {
            success: false,
            message: error.message
        };

    } finally {

        if (lock && lock.hasLock()) {
            lock.releaseLock();
        }
    }
}


function getLearnerTransfers(request) {

    try {

        request = request || {};

        const session = getVerifiedSession(request.sessionToken);

        if (!session) {
            throw new Error("Authentication required.");
        }

        const permittedRoles = [
            ROLES.ICT_ADMIN,
            ROLES.SCHOOL_ADMIN,
            ROLES.TEACHER,
            ROLES.LEARNER,
            ROLES.PARENT
        ];

        if (!permittedRoles.includes(session.role)) {
            throw new Error("You are not authorized to view transfer requests.");
        }

        const filterStatus = cleanInput(request.status || "").toUpperCase();
        const actor = String(session.username || "").trim().toLowerCase();

        let linkedLearner = "";

        if (session.role === ROLES.PARENT) {

            const profiles = getUserProfileStorageIndex_();
            const parent = profiles[actor];

            if (!parent || !parent.linkedLearnerUsername) {
                throw new Error("Your parent account is not linked to a learner.");
            }

            linkedLearner = String(parent.linkedLearnerUsername)
                .trim()
                .toLowerCase();
        }

        const sheet = getTransferWorkflowRequestsSheet_();
        const lastRow = sheet.getLastRow();

        if (lastRow < 2) {
            return { success: true, transfers: [] };
        }

        const rows = sheet.getRange(
            2, 1, lastRow - 1, 33
        ).getValues();

        const transfers = [];

        rows.forEach(row => {

            const username = String(row[1] || "").trim();
            const learnerKey = username.toLowerCase();
            const status = String(row[6] || "").trim().toUpperCase();

            if (filterStatus && filterStatus !== status) return;

            const requester = String(row[7] || "").trim().toLowerCase();
            const forwardedBy = String(row[11] || "").trim().toLowerCase();
            const receivingManager = String(row[24] || "").trim().toLowerCase();
            const formerManager = String(row[28] || "").trim().toLowerCase();

            let authorized = false;

            if (
                session.role === ROLES.ICT_ADMIN ||
                session.role === ROLES.SCHOOL_ADMIN
            ) {
                authorized = true;

            } else if (session.role === ROLES.LEARNER) {
                authorized = learnerKey === actor;

            } else if (session.role === ROLES.PARENT) {
                authorized = learnerKey === linkedLearner;

            } else if (session.role === ROLES.TEACHER) {

                authorized =
                    actor === requester ||
                    actor === forwardedBy ||
                    actor === receivingManager ||
                    actor === formerManager;
            }

            if (!authorized) return;

            transfers.push({
                transferId: String(row[0] || ""),
                username: username,
                fullName: String(row[2] || ""),
                fromClass: String(row[3] || ""),
                toClass: String(row[4] || ""),
                reason: String(row[5] || ""),
                status: status,
                requestedBy: String(row[7] || ""),
                requestedByRole: String(row[8] || ""),
                requestedAt: row[9] instanceof Date
                    ? row[9].toISOString()
                    : String(row[9] || ""),
                classManagerUsername: String(row[10] || ""),
                forwardedBy: String(row[11] || ""),
                forwardedByRole: String(row[12] || ""),
                forwardedAt: row[13] instanceof Date
                    ? row[13].toISOString()
                    : String(row[13] || ""),
                decisionBy: String(row[14] || ""),
                decisionRole: String(row[15] || ""),
                decisionAt: row[16] instanceof Date
                    ? row[16].toISOString()
                    : String(row[16] || ""),
                decisionNote: String(row[17] || ""),
                parentUsername: String(row[18] || ""),
                lastUpdatedAt: row[19] instanceof Date
                    ? row[19].toISOString()
                    : String(row[19] || ""),
                forwardedToRole: String(row[20] || ""),
                grade: String(row[21] || ""),
                fromStream: String(row[22] || ""),
                toStream: String(row[23] || ""),
                receivingManagerUsername: String(row[24] || ""),
                receivingManagerDecision: String(row[25] || ""),
                receivingManagerNote: String(row[26] || ""),
                receivingManagerDecisionAt: row[27] instanceof Date
                    ? row[27].toISOString()
                    : String(row[27] || ""),
                formerManagerUsername: String(row[28] || ""),
                formerManagerDecision: String(row[29] || ""),
                formerManagerNote: String(row[30] || ""),
                formerManagerDecisionAt: row[31] instanceof Date
                    ? row[31].toISOString()
                    : String(row[31] || ""),
                completedAt: row[32] instanceof Date
                    ? row[32].toISOString()
                    : String(row[32] || "")
            });
        });

        transfers.sort((a, b) =>
            String(b.requestedAt).localeCompare(String(a.requestedAt))
        );

        return {
            success: true,
            transfers: transfers
        };

    } catch (error) {

        return {
            success: false,
            message: error.message
        };
    }
}


function getLearnerTransferHistory(request) {

    try {

        request = request || {};

        const session = getVerifiedSession(request.sessionToken);

        if (!session) {
            throw new Error("Authentication required.");
        }

        const transferId = cleanInput(request.transferId);

        if (!transferId) {
            throw new Error("Transfer ID is required.");
        }

        const requestsSheet = getTransferWorkflowRequestsSheet_();
        const lastRow = requestsSheet.getLastRow();

        if (lastRow < 2) {
            throw new Error("Transfer request not found.");
        }

        const rows = requestsSheet.getRange(
            2, 1, lastRow - 1, 33
        ).getValues();

        const transfer = rows.find(row =>
            String(row[0] || "").trim() === transferId
        );

        if (!transfer) {
            throw new Error("Transfer request not found.");
        }

        const actor = String(session.username || "").trim().toLowerCase();
        const learner = String(transfer[1] || "").trim().toLowerCase();

        let authorized = false;

        if (
            session.role === ROLES.ICT_ADMIN ||
            session.role === ROLES.SCHOOL_ADMIN
        ) {
            authorized = true;

        } else if (session.role === ROLES.LEARNER) {
            authorized = actor === learner;

        } else if (session.role === ROLES.PARENT) {

            const profiles = getUserProfileStorageIndex_();
            const parent = profiles[actor];

            authorized = !!(
                parent &&
                parent.linkedLearnerUsername &&
                String(parent.linkedLearnerUsername).trim().toLowerCase() === learner
            );

        } else if (session.role === ROLES.TEACHER) {

            authorized = [
                transfer[7],
                transfer[11],
                transfer[10],
                transfer[24],
                transfer[28]
            ].some(username =>
                String(username || "").trim().toLowerCase() === actor
            );
        }

        if (!authorized) {
            throw new Error("You are not authorized to view this transfer history.");
        }

        const historySheet = getTransferWorkflowHistorySheet_();
        const historyLastRow = historySheet.getLastRow();

        if (historyLastRow < 2) {
            return {
                success: true,
                transferId: transferId,
                history: []
            };
        }

        const historyRows = historySheet.getRange(
            2, 1, historyLastRow - 1, 10
        ).getValues();

        const history = historyRows
            .filter(row =>
                String(row[1] || "").trim() === transferId
            )
            .map(row => ({
                eventId: String(row[0] || ""),
                transferId: String(row[1] || ""),
                username: String(row[2] || ""),
                eventType: String(row[3] || ""),
                previousStatus: String(row[4] || ""),
                newStatus: String(row[5] || ""),
                note: String(row[6] || ""),
                actorUsername: String(row[7] || ""),
                actorRole: String(row[8] || ""),
                eventAt: row[9] instanceof Date
                    ? row[9].toISOString()
                    : String(row[9] || "")
            }));

        history.sort((a, b) =>
            String(a.eventAt).localeCompare(String(b.eventAt))
        );

        return {
            success: true,
            transferId: transferId,
            history: history
        };

    } catch (error) {

        return {
            success: false,
            message: error.message
        };
    }
}
/*******************************************************
 * GSU ADMISSIONS — CONSOLIDATED WORKFLOW ENGINE
 *
 * Adds:
 * 1. Secure Drive document uploads
 * 2. Draft application finalisation
 * 3. Complete application retrieval
 * 4. Review decisions and decision history
 *******************************************************/


/* =====================================================
   SHARED ADMISSIONS HELPERS
===================================================== */

function admissionColumnMap_() {

    const sheet = getAdmissionApplicationsSheet_();

    const headers = sheet.getRange(
        1, 1, 1, sheet.getLastColumn()
    ).getValues()[0].map(value => String(value).trim());

    const columns = {};

    headers.forEach((header, index) => {
        if (header) columns[header] = index + 1;
    });

    return {
        sheet: sheet,
        columns: columns
    };
}


function admissionFindRow_(sheet, columns, applicationId) {

    if (sheet.getLastRow() < 2) return 0;

    const ids = sheet.getRange(
        2,
        columns.ApplicationID,
        sheet.getLastRow() - 1,
        1
    ).getValues();

    for (let i = 0; i < ids.length; i++) {

        if (
            String(ids[i][0]).trim() ===
            String(applicationId).trim()
        ) {
            return i + 2;
        }
    }

    return 0;
}


function admissionParseJSON_(value, fallback) {

    try {

        const parsed = JSON.parse(String(value || ""));

        return Array.isArray(parsed) ? parsed : fallback;

    } catch (error) {

        return fallback;
    }
}


function admissionDriveFolder_() {

    const properties = PropertiesService.getScriptProperties();

    let folderId = properties.getProperty(
        "GSU_ADMISSIONS_DRIVE_FOLDER_ID"
    );

    if (folderId) {

        try {
            return DriveApp.getFolderById(folderId);
        } catch (error) {
            properties.deleteProperty(
                "GSU_ADMISSIONS_DRIVE_FOLDER_ID"
            );
        }
    }

    const folder = DriveApp.createFolder(
        "GSU Embakasi Academy - Admission Documents"
    );

    properties.setProperty(
        "GSU_ADMISSIONS_DRIVE_FOLDER_ID",
        folder.getId()
    );

    return folder;
}


function admissionDateValue_(value) {

    if (!value) return "";

    if (value instanceof Date) {
        return isNaN(value.getTime())
            ? ""
            : value.toISOString();
    }

    return String(value);
}


/* =====================================================
   1. SAVE ADMISSION DOCUMENTS
===================================================== */

function saveAdmissionDocumentsDraft(request) {

    let lock = null;
    const createdFileIds = [];

    try {

        request = request || {};

        const session = getVerifiedSession(
            request.sessionToken
        );

        if (!session) {
            throw new Error("Authentication required.");
        }

        if (
            ![
                ROLES.PARENT,
                ROLES.ICT_ADMIN,
                ROLES.SCHOOL_ADMIN
            ].includes(session.role)
        ) {
            throw new Error(
                "You are not authorized to upload admission documents."
            );
        }

        const applicationId = cleanInput(
            request.applicationId
        );

        if (!applicationId) {
            throw new Error("Application ID is required.");
        }

        const files = request.documents;

        if (!Array.isArray(files) || !files.length) {
            throw new Error("Select at least one document.");
        }

        if (files.length > 8) {
            throw new Error(
                "A maximum of eight documents can be uploaded at once."
            );
        }

        lock = LockService.getScriptLock();
        lock.waitLock(20000);

        const data = admissionColumnMap_();
        const sheet = data.sheet;
        const columns = data.columns;

        const row = admissionFindRow_(
            sheet,
            columns,
            applicationId
        );

        if (!row) {
            throw new Error("Application draft not found.");
        }

        const owner = String(
            sheet.getRange(
                row,
                columns.SubmittedBy
            ).getValue()
        ).trim().toLowerCase();

        const status = String(
            sheet.getRange(
                row,
                columns.Status
            ).getValue()
        ).trim().toUpperCase();

        if (
            owner !== String(session.username).trim().toLowerCase() &&
            ![
                ROLES.ICT_ADMIN,
                ROLES.SCHOOL_ADMIN
            ].includes(session.role)
        ) {
            throw new Error(
                "You cannot upload documents to this application."
            );
        }

        if (status !== "DRAFT") {
            throw new Error(
                "Documents can only be added to draft applications."
            );
        }

        const existingDocuments = admissionParseJSON_(
            sheet.getRange(
                row,
                columns.DocumentsJSON
            ).getValue(),
            []
        );

        const allowedTypes = {
            "application/pdf": ".pdf",
            "image/jpeg": ".jpg",
            "image/png": ".png"
        };

        const folder = admissionDriveFolder_();
        const uploadedDocuments = [];

        files.forEach((item, index) => {

            if (!item || typeof item !== "object") {
                throw new Error(
                    "Invalid document at position " + (index + 1)
                );
            }

            const documentType = validateInstitutionalText_(
                item.documentType,
                "Document type",
                80,
                true
            );

            const originalName = validateInstitutionalText_(
                item.fileName,
                "Document filename",
                150,
                true
            );

            const mimeType = cleanInput(
                item.mimeType
            ).toLowerCase();

            if (!allowedTypes[mimeType]) {
                throw new Error(
                    "Only PDF, JPG and PNG documents are accepted."
                );
            }

            const base64 = String(item.base64 || "")
                .replace(/^data:[^,]+;base64,/, "")
                .trim();

            if (
                !base64 ||
                !/^[A-Za-z0-9+/]+={0,2}$/.test(base64)
            ) {
                throw new Error(
                    "Invalid file data for " + originalName
                );
            }

            const bytes = Utilities.base64Decode(base64);

            if (!bytes.length || bytes.length > 5 * 1024 * 1024) {
                throw new Error(
                    originalName +
                    " exceeds the 5 MB document limit or is empty."
                );
            }

            const safeName = originalName
                .replace(/[^\w.-]/g, "_")
                .replace(/^\.+/, "")
                .substring(0, 120);

            const timestamp = Utilities.formatDate(
                new Date(),
                Session.getScriptTimeZone(),
                "yyyyMMdd_HHmmss"
            );

            const storedName =
                applicationId + "_" +
                timestamp + "_" +
                index + "_" +
                safeName;

            const blob = Utilities.newBlob(
                bytes,
                mimeType,
                storedName
            );

            const file = folder.createFile(blob);

            createdFileIds.push(file.getId());

            uploadedDocuments.push({
                documentId: Utilities.getUuid(),
                documentType: documentType,
                fileName: originalName,
                storedFileName: storedName,
                mimeType: mimeType,
                fileId: file.getId(),
                fileUrl: file.getUrl(),
                uploadedBy: session.username,
                uploadedAt: new Date().toISOString()
            });

        });

        const allDocuments = existingDocuments.concat(
            uploadedDocuments
        );

        sheet.getRange(
            row,
            columns.DocumentsJSON
        ).setValue(JSON.stringify(allDocuments));

        sheet.getRange(
            row,
            columns.ApplicationStage
        ).setValue("DOCUMENTS");

        sheet.getRange(
            row,
            columns.LastUpdatedAt
        ).setValue(new Date());

        SpreadsheetApp.flush();

        writeAuditLog(
            session.username,
            session.role,
            "ADMISSION_DOCUMENTS_UPLOADED: " + applicationId,
            "SUCCESS",
            "",
            ""
        );

        return {
            success: true,
            applicationId: applicationId,
            documents: uploadedDocuments,
            totalDocuments: allDocuments.length,
            stage: "DOCUMENTS",
            message: "Admission documents uploaded successfully."
        };

    } catch (error) {

        createdFileIds.forEach(fileId => {
            try {
                DriveApp.getFileById(fileId).setTrashed(true);
            } catch (cleanupError) {
                console.error(cleanupError.message);
            }
        });

        return {
            success: false,
            message: error.message
        };

    } finally {

        if (lock && lock.hasLock()) {
            lock.releaseLock();
        }
    }
}


/* =====================================================
   2. FINALISE AN EXISTING ADMISSION DRAFT
===================================================== */

function finalizeAdmissionApplicationDraft(request) {

    let lock = null;

    try {

        request = request || {};

        const session = getVerifiedSession(
            request.sessionToken
        );

        if (!session) {
            throw new Error("Authentication required.");
        }

        if (
            ![
                ROLES.PARENT,
                ROLES.ICT_ADMIN,
                ROLES.SCHOOL_ADMIN
            ].includes(session.role)
        ) {
            throw new Error(
                "You are not authorized to submit applications."
            );
        }

        const applicationId = cleanInput(
            request.applicationId
        );

        if (!applicationId) {
            throw new Error("Application ID is required.");
        }

        lock = LockService.getScriptLock();
        lock.waitLock(20000);

        const data = admissionColumnMap_();
        const sheet = data.sheet;
        const columns = data.columns;

        const row = admissionFindRow_(
            sheet,
            columns,
            applicationId
        );

        if (!row) {
            throw new Error("Application draft not found.");
        }

        const owner = String(
            sheet.getRange(
                row,
                columns.SubmittedBy
            ).getValue()
        ).trim().toLowerCase();

        const status = String(
            sheet.getRange(
                row,
                columns.Status
            ).getValue()
        ).trim().toUpperCase();

        if (
            owner !== String(session.username).trim().toLowerCase() &&
            ![
                ROLES.ICT_ADMIN,
                ROLES.SCHOOL_ADMIN
            ].includes(session.role)
        ) {
            throw new Error(
                "You cannot submit this application."
            );
        }

        if (status !== "DRAFT") {
            throw new Error(
                "This application is no longer a draft."
            );
        }

        const requiredValues = [
            ["ApplicantName", "Student full name"],
            ["DateOfBirth", "Date of birth"],
            ["Gender", "Gender"],
            ["ApplyingForClass", "Class applying for"],
            ["GuardianName", "Guardian name"],
            ["GuardianPhone", "Guardian phone"],
            ["GuardianRelationship", "Guardian relationship"],
            ["AcademicYear", "Academic year"],
            ["Term", "Academic term"]
        ];

        requiredValues.forEach(([header, label]) => {

            if (!columns[header]) {
                throw new Error(
                    "Admissions database is missing " + header + "."
                );
            }

            const value = sheet.getRange(
                row,
                columns[header]
            ).getValue();

            if (!String(value || "").trim()) {
                throw new Error(
                    label + " is required before submission."
                );
            }
        });

        const dateOfBirth = String(
            sheet.getRange(
                row,
                columns.DateOfBirth
            ).getValue()
        ).trim();

        const parsedDate = new Date(
            dateOfBirth + "T00:00:00"
        );

        if (
            !/^\d{4}-\d{2}-\d{2}$/.test(dateOfBirth) ||
            isNaN(parsedDate.getTime()) ||
            parsedDate.toISOString().slice(0, 10) !== dateOfBirth ||
            parsedDate.getTime() >= new Date().getTime()
        ) {
            throw new Error("The student's date of birth is invalid.");
        }

        const guardianEmail = String(
            sheet.getRange(
                row,
                columns.GuardianEmail
            ).getValue() || ""
        ).trim();

        if (
            guardianEmail &&
            !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(guardianEmail)
        ) {
            throw new Error("The guardian email address is invalid.");
        }

        const timestamp = new Date();

        sheet.getRange(
            row,
            columns.Status
        ).setValue("SUBMITTED");

        sheet.getRange(
            row,
            columns.ApplicationStage
        ).setValue("SUBMITTED");

        sheet.getRange(
            row,
            columns.LastUpdatedAt
        ).setValue(timestamp);

        if (columns.ApplicationType && !sheet.getRange(
            row,
            columns.ApplicationType
        ).getValue()) {
            sheet.getRange(
                row,
                columns.ApplicationType
            ).setValue("NEW_ADMISSION");
        }

        SpreadsheetApp.flush();

        writeAuditLog(
            session.username,
            session.role,
            "ADMISSION_APPLICATION_SUBMITTED: " + applicationId,
            "SUCCESS",
            "",
            ""
        );

        return {
            success: true,
            applicationId: applicationId,
            status: "SUBMITTED",
            stage: "SUBMITTED",
            message: "Admission application submitted successfully."
        };

    } catch (error) {

        return {
            success: false,
            message: error.message
        };

    } finally {

        if (lock && lock.hasLock()) {
            lock.releaseLock();
        }
    }
}


/* =====================================================
   3. COMPLETE ADMISSIONS WORKSPACE DATA
===================================================== */

function getAdmissionWorkspaceData(request) {

    try {

        request = request || {};

        getInstitutionalAdministrator_(request);

        const data = admissionColumnMap_();
        const sheet = data.sheet;
        const columns = data.columns;

        const lastRow = sheet.getLastRow();

        if (lastRow < 2) {
            return {
                success: true,
                applications: [],
                summary: {
                    total: 0,
                    drafts: 0,
                    submitted: 0,
                    underReview: 0,
                    accepted: 0,
                    rejected: 0,
                    waitlisted: 0,
                    enrolled: 0
                }
            };
        }

        const rows = sheet.getRange(
            2,
            1,
            lastRow - 1,
            sheet.getLastColumn()
        ).getValues();

        const applications = rows.map(row => {

            const value = header => {
                return columns[header]
                    ? row[columns[header] - 1]
                    : "";
            };

            return {

                applicationId: String(value("ApplicationID") || ""),
                applicantName: String(value("ApplicantName") || ""),
                dateOfBirth: admissionDateValue_(value("DateOfBirth")),
                gender: String(value("Gender") || ""),
                applyingForClass: String(value("ApplyingForClass") || ""),
                previousSchool: String(value("PreviousSchool") || ""),
                notes: String(value("Notes") || ""),

                nationality: String(value("Nationality") || ""),
                religion: String(value("Religion") || ""),
                healthCondition: String(value("HealthCondition") || ""),
                bloodGroup: String(value("BloodGroup") || ""),

                guardianName: String(value("GuardianName") || ""),
                guardianRelationship: String(value("GuardianRelationship") || ""),
                guardianPhone: String(value("GuardianPhone") || ""),
                guardianEmail: String(value("GuardianEmail") || ""),
                guardianWhatsApp: String(value("GuardianWhatsApp") || ""),
                guardianOccupation: String(value("GuardianOccupation") || ""),
                guardianAddress: String(value("GuardianAddress") || ""),
                additionalContact: String(value("AdditionalContact") || ""),

                preferredSection: String(value("PreferredSection") || ""),
                academicYear: String(value("AcademicYear") || ""),
                term: String(value("Term") || ""),
                academicSession: String(value("Session") || ""),

                status: String(value("Status") || ""),
                applicationStage: String(value("ApplicationStage") || ""),
                applicationType: String(value("ApplicationType") || ""),
                assignedTo: String(value("AssignedTo") || ""),

                submittedBy: String(value("SubmittedBy") || ""),
                submittedAt: admissionDateValue_(value("SubmittedAt")),
                reviewedBy: String(value("ReviewedBy") || ""),
                reviewedAt: admissionDateValue_(value("ReviewedAt")),
                lastUpdatedAt: admissionDateValue_(value("LastUpdatedAt")),

                applicationFee: value("ApplicationFee") || "",
                paymentMethod: String(value("PaymentMethod") || ""),
                transactionId: String(value("TransactionID") || ""),
                paymentDate: admissionDateValue_(value("PaymentDate")),
                paymentStatus: String(value("PaymentStatus") || ""),

                interviewDate: admissionDateValue_(value("InterviewDate")),
                interviewTime: String(value("InterviewTime") || ""),

                studentPhotoFileId: String(value("StudentPhotoFileID") || ""),
                studentPhotoUrl: String(value("StudentPhotoURL") || ""),

                documents: admissionParseJSON_(
                    value("DocumentsJSON"),
                    []
                ),

                decisionHistory: admissionParseJSON_(
                    value("DecisionHistoryJSON"),
                    []
                ),

                internalNotes: admissionParseJSON_(
                    value("InternalNotesJSON"),
                    []
                ),

                learnerUsername: String(value("LearnerUsername") || ""),
                enrolmentId: String(value("EnrolmentID") || ""),
                admittedAt: admissionDateValue_(value("AdmittedAt"))

            };

        }).filter(application => application.applicationId);

        applications.sort((a, b) => {
            return String(b.submittedAt).localeCompare(
                String(a.submittedAt)
            );
        });

        const summary = {
            total: applications.length,
            drafts: 0,
            submitted: 0,
            underReview: 0,
            accepted: 0,
            rejected: 0,
            waitlisted: 0,
            enrolled: 0
        };

        applications.forEach(application => {

            const status = String(
                application.status
            ).toUpperCase();

            if (status === "DRAFT") summary.drafts++;
            if (status === "SUBMITTED") summary.submitted++;
            if (status === "UNDER_REVIEW") summary.underReview++;
            if (status === "ACCEPTED") summary.accepted++;
            if (status === "REJECTED") summary.rejected++;
            if (status === "WAITLISTED") summary.waitlisted++;

            if (
                application.learnerUsername ||
                application.enrolmentId
            ) {
                summary.enrolled++;
            }
        });

        return {
            success: true,
            applications: applications,
            summary: summary,
            generatedAt: new Date().toISOString()
        };

    } catch (error) {

        return {
            success: false,
            message: error.message
        };
    }
}


/* =====================================================
   4. REVIEW APPLICATION WITH DECISION HISTORY
===================================================== */

function reviewAdmissionApplicationV2(request) {

    let lock = null;

    try {

        request = request || {};

        const session = getInstitutionalAdministrator_(request);

        const applicationId = cleanInput(
            request.applicationId
        );

        const decision = cleanInput(
            request.status
        ).toUpperCase();

        const note = validateInstitutionalText_(
            request.note,
            "Review note",
            1500,
            false
        );

        if (!applicationId) {
            throw new Error("Application ID is required.");
        }

        if (
            ![
                "UNDER_REVIEW",
                "ACCEPTED",
                "REJECTED",
                "WAITLISTED"
            ].includes(decision)
        ) {
            throw new Error("Invalid admission review decision.");
        }

        lock = LockService.getScriptLock();
        lock.waitLock(20000);

        const data = admissionColumnMap_();
        const sheet = data.sheet;
        const columns = data.columns;

        const row = admissionFindRow_(
            sheet,
            columns,
            applicationId
        );

        if (!row) {
            throw new Error("Admission application not found.");
        }

        const currentStatus = String(
            sheet.getRange(
                row,
                columns.Status
            ).getValue()
        ).trim().toUpperCase();

        if (
            !["SUBMITTED", "UNDER_REVIEW"].includes(currentStatus)
        ) {
            throw new Error(
                "Only submitted or under-review applications can be reviewed."
            );
        }

        const timestamp = new Date();

        const history = admissionParseJSON_(
            sheet.getRange(
                row,
                columns.DecisionHistoryJSON
            ).getValue(),
            []
        );

        history.push({
            previousStatus: currentStatus,
            newStatus: decision,
            decisionNote: note,
            reviewedBy: session.username,
            reviewedAt: timestamp.toISOString()
        });

        sheet.getRange(
            row,
            columns.Status
        ).setValue(decision);

        sheet.getRange(
            row,
            columns.ApplicationStage
        ).setValue(decision);

        sheet.getRange(
            row,
            columns.ReviewedBy
        ).setValue(session.username);

        sheet.getRange(
            row,
            columns.ReviewedAt
        ).setValue(timestamp);

        sheet.getRange(
            row,
            columns.DecisionHistoryJSON
        ).setValue(JSON.stringify(history));

        sheet.getRange(
            row,
            columns.LastUpdatedAt
        ).setValue(timestamp);

        SpreadsheetApp.flush();

        writeAuditLog(
            session.username,
            session.role,
            "ADMISSION_APPLICATION_REVIEWED: " + applicationId,
            currentStatus + " -> " + decision,
            "",
            ""
        );

        return {
            success: true,
            applicationId: applicationId,
            previousStatus: currentStatus,
            status: decision,
            decisionHistory: history,
            message: "Admission application review saved."
        };

    } catch (error) {

        return {
            success: false,
            message: error.message
        };

    } finally {

        if (lock && lock.hasLock()) {
            lock.releaseLock();
        }
    }
}