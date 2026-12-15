/************************************************
 * GSU AEGIS
 * DASHBOARD ACCESS CONTROL & ROLE GOVERNANCE
 ************************************************/

const DASHBOARD_ACCESS_MODULES_ = [
    "identity_access_management",
    "institutional_management",
    "academic_operations",
    "digital_learning_centre",
    "academic_intelligence",
    "portfolio_project_studio",
    "electoral_management",
    "student_affairs",
    "co_curricular_activities",
    "financial_management",
    "communications_centre",
    "security_compliance",
    "platform_intelligence_navigation",
    "system_settings",
    "data_protection_recovery",
    "digital_support"
];

const DASHBOARD_ACCESS_ROLES_ = [
    "ICT_ADMIN",
    "SCHOOL_ADMIN",
    "TEACHER",
    "LEARNER",
    "PARENT"
];

/*
 * Initial access matches the existing role-specific
 * DASHBOARD_ROLES menus.
 */
const DASHBOARD_DEFAULT_ROLE_MODULES_ = {
    ICT_ADMIN: DASHBOARD_ACCESS_MODULES_.slice(),

    SCHOOL_ADMIN: [
        "identity_access_management",
        "institutional_management",
        "academic_operations",
        "digital_learning_centre",
        "academic_intelligence",
        "portfolio_project_studio",
        "student_affairs",
        "co_curricular_activities",
        "financial_management",
        "communications_centre",
        "security_compliance"
    ],

    TEACHER: [
        "academic_operations",
        "institutional_management",
        "digital_learning_centre",
        "academic_intelligence",
        "portfolio_project_studio",
        "electoral_management",
        "student_affairs",
        "co_curricular_activities",
        "communications_centre",
        "digital_support"
    ],

    LEARNER: [
        "academic_operations",
        "institutional_management",
        "digital_learning_centre",
        "academic_intelligence",
        "portfolio_project_studio",
        "electoral_management",
        "co_curricular_activities",
        "communications_centre"
    ],

    PARENT: [
        "academic_operations",
        "institutional_management",
        "academic_intelligence",
        "portfolio_project_studio",
        "communications_centre"
    ]
};


/************************************************
 * ACCESS CONTROL STORAGE
 ************************************************/

function getDashboardAccessSheet_() {

    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);

    let sheet = ss.getSheetByName("DashboardAccess");

    const headers = [
        "RecordType",
        "Role",
        "Username",
        "ModuleKey",
        "Access",
        "UpdatedBy",
        "UpdatedAt"
    ];

    if (!sheet) {
        sheet = ss.insertSheet("DashboardAccess");

        sheet.getRange(1, 1, 1, headers.length)
            .setValues([headers]);

        return sheet;
    }

    const existingHeaders = sheet.getRange(
        1,
        1,
        1,
        headers.length
    ).getValues()[0];

    for (let i = 0; i < headers.length; i++) {

        if (
            String(existingHeaders[i] || "").trim() !==
            headers[i]
        ) {
            throw new Error(
                "DashboardAccess schema mismatch. " +
                "Expected column: " + headers[i]
            );
        }
    }

    return sheet;
}


function getDashboardAccessRecords_() {

    const sheet = getDashboardAccessSheet_();
    const lastRow = sheet.getLastRow();

    if (lastRow < 2) return [];

    return sheet.getRange(
        2,
        1,
        lastRow - 1,
        7
    ).getValues();
}


/************************************************
 * EFFECTIVE ACCESS RESOLUTION
 ************************************************/

function isDashboardModuleAllowed_(
    role,
    username,
    moduleKey
) {

    if (
        !DASHBOARD_ACCESS_ROLES_.includes(role) ||
        !DASHBOARD_ACCESS_MODULES_.includes(moduleKey)
    ) {
        return false;
    }

    // ICT_ADMIN retains unrestricted system access.
    if (role === "ICT_ADMIN") return true;

    const records = getDashboardAccessRecords_();

    const normalizedUsername =
        String(username || "").trim().toLowerCase();

    // Individual exception takes precedence.
    const individualRecord = records.find(row =>
        row[0] === "USER" &&
        String(row[2] || "").trim().toLowerCase() ===
            normalizedUsername &&
        row[3] === moduleKey
    );

    if (individualRecord) {
        return individualRecord[4] === "ALLOW";
    }

    const roleRecords = records.filter(row =>
        row[0] === "ROLE" &&
        row[1] === role
    );

    // Preserve the existing role menu until ICT saves
    // an explicit access policy for that role.
    if (!roleRecords.length) {
        return (
            DASHBOARD_DEFAULT_ROLE_MODULES_[role] || []
        ).includes(moduleKey);
    }

    const moduleRecord = roleRecords.find(
        row => row[3] === moduleKey
    );

    // Once a role policy exists, unspecified modules
    // are denied.
    return Boolean(
        moduleRecord &&
        moduleRecord[4] === "ALLOW"
    );
}


/************************************************
 * USER DASHBOARD PERMISSIONS
 ************************************************/

function getMyDashboardAccess(request) {

    try {

        const session = getVerifiedSession(
            request && request.sessionToken
        );

        if (!session) {
            throw new Error(
                "Session expired. Please sign in again."
            );
        }

        const allowedModules =
            DASHBOARD_ACCESS_MODULES_.filter(moduleKey =>
                isDashboardModuleAllowed_(
                    session.role,
                    session.username,
                    moduleKey
                )
            );

        return {
            success: true,
            role: session.role,
            allowedModules: allowedModules
        };

    } catch (error) {

        return {
            success: false,
            message: error.message
        };
    }
}


/************************************************
 * ICT ADMIN — ACCESS CONFIGURATION
 ************************************************/

function getDashboardAccessConfig(request) {

    try {

        authorizeICTUserManagement_(request);

        const records = getDashboardAccessRecords_();

        const rolePolicies = {};

        DASHBOARD_ACCESS_ROLES_.forEach(role => {

            const roleRecords = records.filter(row =>
                row[0] === "ROLE" &&
                row[1] === role
            );

            if (!roleRecords.length) {

                rolePolicies[role] =
                    (
                        DASHBOARD_DEFAULT_ROLE_MODULES_[role] || []
                    ).slice();

            } else {

                rolePolicies[role] = roleRecords
                    .filter(row => row[4] === "ALLOW")
                    .map(row => row[3]);
            }
        });

        const overrides = records
            .filter(row => row[0] === "USER")
            .map(row => ({
                role: String(row[1] || ""),
                username: String(row[2] || ""),
                moduleKey: String(row[3] || ""),
                allowed: row[4] === "ALLOW"
            }));

        return {
            success: true,
            rolePolicies: rolePolicies,
            overrides: overrides
        };

    } catch (error) {

        return {
            success: false,
            message: error.message
        };
    }
}


/************************************************
 * ICT ADMIN — SAVE ACCESS CONFIGURATION
 ************************************************/

function saveDashboardAccessConfig(request) {

    let lock = null;

    try {

        const session =
            authorizeICTUserManagement_(request);

        const policies = request.policies;
        const overrides = request.overrides || [];

        if (!Array.isArray(policies)) {
            throw new Error("Invalid role access configuration.");
        }

        if (!Array.isArray(overrides)) {
            throw new Error("Invalid individual access exceptions.");
        }

        const expectedPolicyCount =
            DASHBOARD_ACCESS_ROLES_.length *
            DASHBOARD_ACCESS_MODULES_.length;

        if (policies.length !== expectedPolicyCount) {
            throw new Error(
                "The complete role access configuration is required."
            );
        }

        if (overrides.length > 500) {
            throw new Error(
                "Too many individual access exceptions."
            );
        }

        const policyPairs = new Set();
        const preparedPolicies = [];

        policies.forEach(policy => {

            const role = String(policy.role || "");
            const moduleKey = String(policy.moduleKey || "");

            if (
                !DASHBOARD_ACCESS_ROLES_.includes(role) ||
                !DASHBOARD_ACCESS_MODULES_.includes(moduleKey) ||
                typeof policy.allowed !== "boolean"
            ) {
                throw new Error(
                    "Invalid role or module permission."
                );
            }

            if (
                role === "ICT_ADMIN" &&
                policy.allowed !== true
            ) {
                throw new Error(
                    "ICT Administrator access cannot be restricted."
                );
            }

            const pair = role + "::" + moduleKey;

            if (policyPairs.has(pair)) {
                throw new Error(
                    "Duplicate role permission detected."
                );
            }

            policyPairs.add(pair);

            preparedPolicies.push({
                role: role,
                moduleKey: moduleKey,
                allowed: policy.allowed
            });
        });

        if (policyPairs.size !== expectedPolicyCount) {
            throw new Error(
                "One or more role permissions are missing."
            );
        }

        // Validate target accounts against the USERS sheet.
        const usersSheet = getUsersSheet();
        const lastUserRow = usersSheet.getLastRow();

        const accountRoles = new Map();

        if (lastUserRow >= 2) {

            const accountRows = usersSheet.getRange(
                2,
                2,
                lastUserRow - 1,
                3
            ).getValues();

            accountRows.forEach(row => {

                const username =
                    String(row[0] || "").trim().toLowerCase();

                const role = String(row[2] || "");

                if (username) {
                    accountRoles.set(username, role);
                }
            });
        }

        const overridePairs = new Set();
        const preparedOverrides = [];

        overrides.forEach(override => {

            const username =
                String(override.username || "")
                    .trim()
                    .toLowerCase();

            const moduleKey =
                String(override.moduleKey || "");

            if (
                !username ||
                !DASHBOARD_ACCESS_MODULES_.includes(moduleKey) ||
                typeof override.allowed !== "boolean"
            ) {
                throw new Error(
                    "Invalid individual permission."
                );
            }

            const actualRole = accountRoles.get(username);

            if (!actualRole) {
                throw new Error(
                    "An individual permission references an unknown account."
                );
            }

            if (actualRole === "ICT_ADMIN") {
                throw new Error(
                    "Individual restrictions cannot be applied to ICT Administrators."
                );
            }

            const pair = username + "::" + moduleKey;

            if (overridePairs.has(pair)) {
                throw new Error(
                    "Duplicate individual permission detected."
                );
            }

            overridePairs.add(pair);

            preparedOverrides.push({
                username: username,
                role: actualRole,
                moduleKey: moduleKey,
                allowed: override.allowed
            });
        });

        const timestamp = new Date();

        const rows = [[
            "RecordType",
            "Role",
            "Username",
            "ModuleKey",
            "Access",
            "UpdatedBy",
            "UpdatedAt"
        ]];

        preparedPolicies.forEach(policy => {

            rows.push([
                "ROLE",
                policy.role,
                "",
                policy.moduleKey,
                policy.allowed ? "ALLOW" : "DENY",
                session.username,
                timestamp
            ]);
        });

        preparedOverrides.forEach(override => {

            rows.push([
                "USER",
                override.role,
                override.username,
                override.moduleKey,
                override.allowed ? "ALLOW" : "DENY",
                session.username,
                timestamp
            ]);
        });

        lock = LockService.getScriptLock();
        lock.waitLock(20000);

        const sheet = getDashboardAccessSheet_();

        sheet.clearContents();

        sheet.getRange(
            1,
            1,
            rows.length,
            7
        ).setValues(rows);

        logAccessAttempt_(
            session.username,
            session.role,
            "saveDashboardAccessConfig",
            "SUCCESS"
        );

        return {
            success: true,
            message: "Dashboard access configuration saved."
        };

    } catch (error) {

        return {
            success: false,
            message: error.message
        };

    } finally {

        if (lock) {
            lock.releaseLock();
        }
    }
}


/************************************************
 * SERVER-SIDE MODULE ACCESS ENFORCEMENT
 ************************************************/

function enforceDashboardModuleAccess_(
    request,
    moduleKey
) {

    const session = getVerifiedSession(
        request && request.sessionToken
    );

    if (!session) {

        return {
            success: false,
            message: "Session expired. Please sign in again."
        };
    }

    const allowed = isDashboardModuleAllowed_(
        session.role,
        session.username,
        moduleKey
    );

    if (!allowed) {

        logAccessAttempt_(
            session.username,
            session.role,
            request.action || "UNKNOWN",
            "DENIED"
        );

        return {
            success: false,
            message: "You do not have permission to access this module."
        };
    }

    return null;
}


/************************************************
 * EXISTING API ACTION → MODULE MAPPING
 ************************************************/

function getDashboardActionModule_(action) {

    const mapping = {

        // IDENTITY AND ACCESS MANAGEMENT
        getManagedUsers: "identity_access_management",
        createManagedUser: "identity_access_management",
        resetManagedUserPassword: "identity_access_management",
        updateManagedUserStatus: "identity_access_management",
        updateManagedUserRole: "identity_access_management",
        getSchoolManagedUsers: "identity_access_management",
        verifyManagedUserAccount: "identity_access_management",
        updateSchoolManagedUserStatus: "identity_access_management",
        resetSchoolManagedUserPassword: "identity_access_management",

        // SECURITY AND COMPLIANCE
        getAccountIntegrityData: "security_compliance",

        // ACADEMIC OPERATIONS
        getCalendarData: "academic_operations",
        saveSchoolCalendarRecord: "academic_operations",
        deleteSchoolCalendarRecord: "academic_operations",
        saveSchoolEvent: "academic_operations",
        deleteSchoolEvent: "academic_operations",
        academicAdministration: "academic_operations",

        // INSTITUTIONAL MANAGEMENT
        getInstitutionProfile: "institutional_management",
        saveInstitutionProfile: "institutional_management",
        getInstitutionalRecords: "institutional_management",
        saveInstitutionalRecord: "institutional_management",
        updateInstitutionalRecordStatus: "institutional_management",

        // ADMISSIONS — APPLICATION WIZARD
        saveAdmissionApplicationDraft: "institutional_management",
        saveAdmissionGuardianDraft: "institutional_management",
        saveAdmissionAcademicDraft: "institutional_management",
        saveAdmissionDocumentsDraft: "institutional_management",
        finalizeAdmissionApplicationDraft: "institutional_management",
        submitAdmissionApplication: "institutional_management",

        // ADMISSIONS — APPLICATION MANAGEMENT
        getAdmissionWorkspaceData: "institutional_management",
        getAdmissionApplications: "institutional_management",
        reviewAdmissionApplication: "institutional_management",
        reviewAdmissionApplicationV2: "institutional_management",

        // LEARNER ENROLMENT
        enrolExistingLearner: "institutional_management",
        updateLearnerEnrolment: "institutional_management",
        getLearnerEnrolments: "institutional_management",

        // LEARNER TRANSFER SERVICES
        approveLearnerTransfer: "institutional_management",
        requestLearnerTransfer: "academic_operations",
        getLearnerTransfers: "academic_operations",
        getLearnerTransferHistory: "academic_operations",
        forwardLearnerTransfer: "academic_operations",
        decideLearnerTransferClassManager: "academic_operations",

        // DIGITAL LEARNING CENTRE
        getLearningCentreData: "digital_learning_centre",
        manageLearningCentreTasks: "digital_learning_centre"
    };

    return mapping[action] || null;
}