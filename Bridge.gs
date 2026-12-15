/**
 * CENTRALIZED ACCESS CAPTURE FOR CALENDAR AND EVENTS
 * Validates the session and records the API access result.
 */
function captureBridgeAccess_(request, action, operation) {

    const token = request && request.sessionToken;
    const session = token ? getVerifiedSession(token) : null;

    if (!session) {
        logAccessAttempt_(
            "UNKNOWN",
            "UNKNOWN",
            action,
            "DENIED"
        );

        return {
            success: false,
            message: "Session expired or invalid. Please sign in again."
        };
    }

    try {
        const result = operation();

        logAccessAttempt_(
            session.username,
            session.role,
            action,
            result && result.success === true
                ? "SUCCESS"
                : "DENIED"
        );

        return result;

    } catch (error) {

        logAccessAttempt_(
            session.username,
            session.role,
            action,
            "FAILED"
        );

        throw error;
    }
}

function bridge(request) {
    try {
        if (
            !request ||
            typeof request !== "object" ||
            Array.isArray(request) ||
            typeof request.action !== "string"
        ) {
            return {
                success: false,
                message: "Invalid API request."
            };
        }

        const action = request.action.trim();

        if (action === "login") {
            if (!request.username || !request.password) {
                return {
                    success: false,
                    message: "Username and password are required."
                };
            }

            return authenticateUser(
                request.username,
                request.password
            );
        }

        if (action === "changePassword") {
            const session = getVerifiedSession(
                request.sessionToken
            );

            if (!session) {
                logAccessAttempt_(
                    "UNKNOWN",
                    "UNKNOWN",
                    action,
                    "DENIED"
                );

                return {
                    success: false,
                    message: "Session expired. Please sign in again."
                };
            }

            if (
                String(session.username).toLowerCase() !==
                String(request.username || "").toLowerCase()
            ) {
                logAccessAttempt_(
                    session.username,
                    session.role,
                    action,
                    "DENIED"
                );

                return {
                    success: false,
                    message: "You are not authorized to change this account."
                };
            }

            const result = changePassword(
                session.username,
                request.newPassword
            );

            logAccessAttempt_(
                session.username,
                session.role,
                action,
                result && result.success === true
                    ? "SUCCESS"
                    : "FAILED"
            );

            return result;
        }

        if (action === "presence") {
            return recordSessionPresence_(
                request.sessionToken
            );
        }

        if (action === "logout") {
            if (!request.sessionToken) {
                return {
                    success: false,
                    message: "Session token is required."
                };
            }

            removeSessionPresence_(request.sessionToken);
            destroyUserSession(request.sessionToken);

            return {
                success: true,
                message: "Session ended successfully."
            };
        }

        const protectedModule =
            getDashboardActionModule_(action);

        if (protectedModule) {

            const accessDenied =
                enforceDashboardModuleAccess_(
                    request,
                    protectedModule
                );

            if (accessDenied) {
                return accessDenied;
            }
        }

        switch (action) {

    /****************************************
     * DASHBOARD ACCESS CONTROL
     ****************************************/

    case "getMyDashboardAccess":
        return getMyDashboardAccess(request);

    case "getDashboardAccessConfig":
        return getDashboardAccessConfig(request);

    case "saveDashboardAccessConfig":
        return saveDashboardAccessConfig(request);


    /****************************************
     * ROLE-BASED USER PROFILE MANAGEMENT
     ****************************************/

    case "getUserProfile":
        return getUserProfile(request);

    case "saveUserProfile":
        return saveUserProfile(request);


    /****************************************
     * ICT ADMIN — IDENTITY MANAGEMENT
     ****************************************/

    case "getManagedUsers":
        return getManagedUsers(request);

    case "createManagedUser":
        return createManagedUser(request);

    case "resetManagedUserPassword":
        return resetManagedUserPassword(request);

    case "updateManagedUserStatus":
        return updateManagedUserStatus(request);

    case "updateManagedUserRole":
        return updateManagedUserRole(request);


    /****************************************
     * SCHOOL ADMIN — USER MANAGEMENT
     ****************************************/

    case "getSchoolManagedUsers":
        return getSchoolManagedUsers(request);

    case "verifyManagedUserAccount":
        return verifyManagedUserAccount(request);

    case "updateSchoolManagedUserStatus":
        return updateSchoolManagedUserStatus(request);

    case "resetSchoolManagedUserPassword":
        return resetSchoolManagedUserPassword(request);


    /****************************************
     * ICT ADMIN — ACCOUNT INTEGRITY
     ****************************************/

    case "getAccountIntegrityData":
        return getAccountIntegrityData(request);


    /****************************************
     * SCHOOL CALENDAR
     ****************************************/

    case "getCalendarData":
        return captureBridgeAccess_(
            request,
            action,
            () => getCalendarData(request)
        );

    case "saveSchoolCalendarRecord":
        return captureBridgeAccess_(
            request,
            action,
            () => saveSchoolCalendarRecord(request)
        );

    case "deleteSchoolCalendarRecord":
        return captureBridgeAccess_(
            request,
            action,
            () => deleteSchoolCalendarRecord(request)
        );

    case "saveSchoolEvent":
        return captureBridgeAccess_(
            request,
            action,
            () => saveSchoolEvent(request)
        );

    case "deleteSchoolEvent":
        return captureBridgeAccess_(
            request,
            action,
            () => deleteSchoolEvent(request)
        );

        /****************************************
     * INSTITUTIONAL MANAGEMENT
     ****************************************/

    case "getInstitutionProfile":
        return captureBridgeAccess_(
            request,
            action,
            () => getInstitutionProfile(request)
        );

    case "saveInstitutionProfile":
        return captureBridgeAccess_(
            request,
            action,
            () => saveInstitutionProfile(request)
        );

    case "getInstitutionalRecords":
        return captureBridgeAccess_(
            request,
            action,
            () => getInstitutionalRecords(request)
        );

    case "saveInstitutionalRecord":
        return captureBridgeAccess_(
            request,
            action,
            () => saveInstitutionalRecord(request)
        );

    case "updateInstitutionalRecordStatus":
        return captureBridgeAccess_(
            request,
            action,
            () => updateInstitutionalRecordStatus(request)
        );

    /****************************************
     * ADMISSIONS — APPLICATION WIZARD
     ****************************************/

    case "saveAdmissionApplicationDraft":
        return captureBridgeAccess_(
            request,
            action,
            () => saveAdmissionApplicationDraft(request)
        );

    case "saveAdmissionGuardianDraft":
        return captureBridgeAccess_(
            request,
            action,
            () => saveAdmissionGuardianDraft(request)
        );

    case "saveAdmissionAcademicDraft":
        return captureBridgeAccess_(
            request,
            action,
            () => saveAdmissionAcademicDraft(request)
        );

    case "saveAdmissionDocumentsDraft":
        return captureBridgeAccess_(
            request,
            action,
            () => saveAdmissionDocumentsDraft(request)
        );

    case "finalizeAdmissionApplicationDraft":
        return captureBridgeAccess_(
            request,
            action,
            () => finalizeAdmissionApplicationDraft(request)
        );


    /****************************************
     * ADMISSIONS — APPLICATION MANAGEMENT
     ****************************************/

    case "getAdmissionWorkspaceData":
        return captureBridgeAccess_(
            request,
            action,
            () => getAdmissionWorkspaceData(request)
        );

    case "submitAdmissionApplication":
        return captureBridgeAccess_(
            request,
            action,
            () => submitAdmissionApplication(request)
        );

    case "reviewAdmissionApplication":
        return captureBridgeAccess_(
            request,
            action,
            () => reviewAdmissionApplication(request)
        );

    case "reviewAdmissionApplicationV2":
        return captureBridgeAccess_(
            request,
            action,
            () => reviewAdmissionApplicationV2(request)
        );

    case "getAdmissionApplications":
        return captureBridgeAccess_(
            request,
            action,
            () => getAdmissionApplications(request)
        );


    /****************************************
     * LEARNER ENROLMENT
     ****************************************/

    case "enrolExistingLearner":
        return captureBridgeAccess_(
            request,
            action,
            () => enrolExistingLearner(request)
        );

    case "updateLearnerEnrolment":
        return captureBridgeAccess_(
            request,
            action,
            () => updateLearnerEnrolment(request)
        );

    case "getLearnerEnrolments":
        return captureBridgeAccess_(
            request,
            action,
            () => getLearnerEnrolments(request)
        );


    /****************************************
     * LEARNER TRANSFERS
     ****************************************/

    case "requestLearnerTransfer":
        return captureBridgeAccess_(
            request,
            action,
            () => requestLearnerTransfer(request)
        );

    case "forwardLearnerTransfer":
        return captureBridgeAccess_(
            request,
            action,
            () => forwardLearnerTransfer(request)
        );

    case "approveLearnerTransfer":
        return captureBridgeAccess_(
            request,
            action,
            () => approveLearnerTransfer(request)
        );

    case "decideLearnerTransferClassManager":
        return captureBridgeAccess_(
            request,
            action,
            () => decideLearnerTransferClassManager(request)
        );

    case "getLearnerTransfers":
        return captureBridgeAccess_(
            request,
            action,
            () => getLearnerTransfers(request)
        );

    case "getLearnerTransferHistory":
        return captureBridgeAccess_(
            request,
            action,
            () => getLearnerTransferHistory(request)
        );

        case "updateLearnerEnrolment":
    return captureBridgeAccess_(
        request,
        action,
        () => updateLearnerEnrolment(request)
    );

    case "requestLearnerTransfer":
        return captureBridgeAccess_(
            request,
            action,
            () => requestLearnerTransfer(request)
        );

    case "forwardLearnerTransfer":
        return captureBridgeAccess_(
            request,
            action,
            () => forwardLearnerTransfer(request)
        );

    case "approveLearnerTransfer":
        return captureBridgeAccess_(
            request,
            action,
            () => approveLearnerTransfer(request)
        );

    case "decideLearnerTransferClassManager":
        return captureBridgeAccess_(
            request,
            action,
            () => decideLearnerTransferClassManager(request)
        );

    case "getLearnerTransfers":
        return captureBridgeAccess_(
            request,
            action,
            () => getLearnerTransfers(request)
        );

    case "getLearnerTransferHistory":
        return captureBridgeAccess_(
            request,
            action,
            () => getLearnerTransferHistory(request)
        );

case "getAdmissionApplications":
        return captureBridgeAccess_(
            request,
            action,
            () => getAdmissionApplications(request)
        );

    case "reviewAdmissionApplication":
        return captureBridgeAccess_(
            request,
            action,
            () => reviewAdmissionApplication(request)
        );

    case "getLearnerEnrolments":
        return captureBridgeAccess_(
            request,
            action,
            () => getLearnerEnrolments(request)
        );

    case "getLearningCentreData":
    return captureBridgeAccess_(
        request,
        action,
        () => getLearningCentreData(request)
    );

case "manageLearningCentreTasks":
    return captureBridgeAccess_(
        request,
        action,
        () => manageLearningCentreTasks(request)
    );

case "academicAdministration":
    return captureBridgeAccess_(
        request,
        action,
        () => academicAdministration(request)
    );

    default:
        return {
            success: false,
            message: "Unsupported API operation."
        };
}
    } catch (error) {
        console.error("API ERROR: " + error.message);

        return {
            success: false,
            message: "The request could not be completed. Check authorization and system configuration."
        };
    }
}