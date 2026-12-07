/*******************************************************
 * GSU AEGIS — ACADEMIC ADMINISTRATION
 * Uses existing identity, enrolment and profile systems.
 *******************************************************/

const ACADEMIC_ADMIN_CONFIG_ = {
    ALLOCATIONS: "AcademicAllocations",
    GROUPS: "AcademicGroups",
    REPORTS: "AcademicClassReports"
};

function getAcademicSheet_(name, headers) {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    let sheet = ss.getSheetByName(name);

    if (!sheet) {
        sheet = ss.insertSheet(name);
        sheet.getRange(1, 1, 1, headers.length)
            .setValues([headers]);
    } else {
        const existing = sheet.getRange(
            1, 1, 1, headers.length
        ).getDisplayValues()[0];

        headers.forEach((header, index) => {
            if (String(existing[index] || "").trim() !== header) {
                throw new Error(
                    "Academic sheet schema conflict: " + name
                );
            }
        });
    }

    return sheet;
}

function getAcademicAllocationsSheet_() {
    return getAcademicSheet_(
        ACADEMIC_ADMIN_CONFIG_.ALLOCATIONS,
        [
            "AllocationID", "Grade", "ClassName", "Stream",
            "AcademicYear", "AllocationType", "Subject",
            "TeacherUsername", "Status", "CreatedBy",
            "CreatedAt", "UpdatedAt"
        ]
    );
}

function getAcademicGroupsSheet_() {
    return getAcademicSheet_(
        ACADEMIC_ADMIN_CONFIG_.GROUPS,
        [
            "GroupID", "GroupType", "Name", "Grade",
            "ClassName", "Stream", "MembersJSON",
            "Status", "SubmittedBy", "SubmittedAt",
            "ReviewedBy", "ReviewedAt"
        ]
    );
}

function getAcademicReportsSheet_() {
    return getAcademicSheet_(
        ACADEMIC_ADMIN_CONFIG_.REPORTS,
        [
            "ReportID", "Grade", "ClassName", "Stream",
            "ReportType", "Details", "SubmittedBy",
            "SubmittedAt", "Status", "ReviewedBy",
            "ReviewedAt"
        ]
    );
}

function getAcademicSession_(request) {
    const session = getVerifiedSession(
        request && request.sessionToken
    );

    if (!session) {
        throw new Error("Session expired. Please sign in again.");
    }

    if (!isDashboardModuleAllowed_(
        session.role,
        session.username,
        "academic_operations"
    )) {
        throw new Error("You are not authorised to access Academic Administration.");
    }

    return session;
}

function isAcademicAdministrator_(session) {
    return [
        ROLES.ICT_ADMIN,
        ROLES.SCHOOL_ADMIN
    ].includes(session.role);
}

function academicKey_(grade, className, stream) {
    return [
        grade, className, stream
    ].map(value => String(value || "").trim().toLowerCase())
        .join("|");
}

function getAcademicTeacherAssignments_() {
    const sheet = getAcademicAllocationsSheet_();
    const last = sheet.getLastRow();

    if (last < 2) return [];

    return sheet.getRange(2, 1, last - 1, 12)
        .getValues()
        .filter(row =>
            String(row[8]).toUpperCase() === "ACTIVE"
        )
        .map(row => ({
            id: String(row[0]),
            grade: String(row[1]),
            className: String(row[2]),
            stream: String(row[3]),
            academicYear: String(row[4]),
            type: String(row[5]),
            subject: String(row[6]),
            teacherUsername: String(row[7])
        }));
}

function getAcademicLearnerRecords_() {
    const enrolments = getLearnerEnrolmentsSheet_();
    const last = enrolments.getLastRow();

    if (last < 2) return [];

    const rows = enrolments.getRange(
        2, 1, last - 1, 9
    ).getValues();

    const profiles = getUserProfileStorageIndex_();
    const externalProfiles = getLearnerProfileIndex_();

    return rows
        .filter(row =>
            String(row[6] || "").trim().toUpperCase() === "ACTIVE"
        )
        .map(row => {
            const username = String(row[1] || "").trim();
            const key = username.toLowerCase();
            const stored = profiles[key] || {};
            const profile = stored.profileData || {};
            const external = externalProfiles[key] || {};

            const grade = String(
                external.grade || profile.grade || ""
            ).trim();

            return {
                username: username,
                fullName: String(row[2] || "").trim(),
                className: String(row[3] || "").trim(),
                stream: String(row[4] || "").trim(),
                academicYear: String(row[5] || "").trim(),
                grade: grade || "Unspecified",
                gender: String(
                    external.gender || profile.gender || "Unspecified"
                ).trim(),
                specialCases: String(
                    external.specialCases ||
                    profile.specialCases ||
                    ""
                ).trim()
            };
        });
}

function getAcademicSubjects_() {
    const sheet = getInstitutionalRecordsSheet_();
    const last = sheet.getLastRow();

    if (last < 2) return [];

    return sheet.getRange(2, 1, last - 1, 12)
        .getValues()
        .filter(row =>
            String(row[1] || "").toUpperCase() === "SUBJECT" &&
            String(row[6] || "").toUpperCase() === "ACTIVE"
        )
        .map(row => ({
            id: String(row[0]),
            code: String(row[2]),
            name: String(row[3]),
            status: String(row[6])
        }));
}

function getAcademicAdministrationData(request) {
    try {
        const session = getAcademicSession_(request);
        const admin = isAcademicAdministrator_(session);

        if (
            !admin &&
            session.role !== ROLES.TEACHER
        ) {
            throw new Error(
                "This workspace is not available to your role."
            );
        }

        const username = String(session.username || "")
            .trim()
            .toLowerCase();

        const assignments = getAcademicTeacherAssignments_();

        const myAssignments = assignments.filter(item =>
            String(item.teacherUsername || "")
                .trim()
                .toLowerCase() === username
        );

        if (!admin && myAssignments.length === 0) {
            throw new Error(
                "You have no active Academic Administration allocation."
            );
        }

        /*
         * Determine the classes managed by this administrator
         * or by the currently authenticated Class Manager.
         */
        const classManagerAssignments = admin
            ? assignments.filter(item =>
                item.type === "CLASS_TEACHER"
            )
            : myAssignments.filter(item =>
                item.type === "CLASS_TEACHER"
            );

        const classManagerKeys = new Set(
            classManagerAssignments.map(item =>
                academicKey_(
                    item.grade,
                    item.className,
                    item.stream
                )
            )
        );

        /*
         * Learning Area Teachers are restricted to their own
         * allocated learning areas and class assignments.
         */
        const subjectAssignments = admin
            ? []
            : myAssignments.filter(item =>
                item.type === "SUBJECT_TEACHER"
            );

        /*
         * Administrators and Class Managers need the institutional
         * Learning Area catalogue to manage class offerings.
         * Learning Area Teachers without Class Manager allocation
         * do not receive this administrative catalogue.
         */
        const canManageOfferings =
            admin ||
            myAssignments.some(item =>
                item.type === "CLASS_TEACHER"
            );

        const learners = getAcademicLearnerRecords_();

        /*
         * Learning Area Teachers only see learners with VERIFIED
         * registrations for their allocated learning areas.
         */
        const registrationSheet = getAcademicRegistrationsSheet_();

        const registrationLastRow = registrationSheet.getLastRow();

        const registrationRows = registrationLastRow < 2
            ? []
            : registrationSheet.getRange(
                2,
                1,
                registrationLastRow - 1,
                14
            ).getValues();

        const verifiedRegistrations = registrationRows.filter(row =>
            String(row[9] || "").trim().toUpperCase() === "VERIFIED"
        );

        const visibleLearners = admin
            ? learners
            : learners.filter(learner => {
                const learnerClassKey = academicKey_(
                    learner.grade,
                    learner.className,
                    learner.stream
                );

                /*
                 * A Class Manager sees all learners in the
                 * allocated class and stream.
                 */
                if (classManagerKeys.has(learnerClassKey)) {
                    return true;
                }

                /*
                 * A Learning Area Teacher sees only learners
                 * registered and verified for their allocation.
                 */
                return subjectAssignments.some(assignment => {
                    const assignmentClassKey = academicKey_(
                        assignment.grade,
                        assignment.className,
                        assignment.stream
                    );

                    const sameClass =
                        assignmentClassKey === learnerClassKey;

                    const sameYear =
                        String(assignment.academicYear || "").trim() ===
                        String(learner.academicYear || "").trim();

                    if (!sameClass || !sameYear) {
                        return false;
                    }

                    return verifiedRegistrations.some(row => {
                        const sameLearner =
                            String(row[1] || "")
                                .trim()
                                .toLowerCase() ===
                            String(learner.username || "")
                                .trim()
                                .toLowerCase();

                        const sameLearningArea =
                            String(row[3] || "")
                                .trim()
                                .toLowerCase() ===
                            String(assignment.subject || "")
                                .trim()
                                .toLowerCase();

                        const sameClassRegistration =
                            academicKey_(
                                row[5],
                                row[6],
                                row[7]
                            ) === learnerClassKey;

                        const sameAcademicYear =
                            String(row[8] || "").trim() ===
                            String(learner.academicYear || "").trim();

                        return (
                            sameLearner &&
                            sameLearningArea &&
                            sameClassRegistration &&
                            sameAcademicYear
                        );
                    });
                });
            });

        /*
         * Retrieve academic groups.
         * Administrators see institutional groups.
         * Class Managers see groups belonging to their allocations.
         */
        const groupsSheet = getAcademicGroupsSheet_();
        const groupLast = groupsSheet.getLastRow();

        const groupRows = groupLast < 2
            ? []
            : groupsSheet.getRange(
                2,
                1,
                groupLast - 1,
                12
            ).getValues();

        const groups = groupRows
            .filter(row => {
                if (admin) {
                    return true;
                }

                const key = academicKey_(
                    row[3],
                    row[4],
                    row[5]
                );

                return classManagerKeys.has(key);
            })
            .map(row => {
                let members = [];

                try {
                    const parsed = JSON.parse(
                        String(row[6] || "[]")
                    );

                    members = Array.isArray(parsed)
                        ? parsed
                        : [];

                } catch (error) {
                    console.error(
                        "Invalid MembersJSON for academic group " +
                        String(row[0] || "")
                    );
                }

                return {
                    id: String(row[0] || ""),
                    type: String(row[1] || ""),
                    name: String(row[2] || ""),
                    grade: String(row[3] || ""),
                    className: String(row[4] || ""),
                    stream: String(row[5] || ""),
                    members: members,
                    status: String(row[7] || "")
                };
            });

        /*
         * Build the grade, class and stream register.
         * Seed it with allocated Class Manager classes first,
         * including classes that currently have zero learners.
         */
        const gradeMap = {};

        classManagerAssignments.forEach(assignment => {
            const grade = String(
                assignment.grade || "Unspecified"
            ).trim();

            const className = String(
                assignment.className || ""
            ).trim();

            const stream = String(
                assignment.stream || ""
            ).trim();

            const key = academicKey_(
                grade,
                className,
                stream
            );

            if (!gradeMap[grade]) {
                gradeMap[grade] = {};
            }

            if (!gradeMap[grade][key]) {
                gradeMap[grade][key] = {
                    grade: grade,
                    className: className,
                    stream: stream,
                    learners: [],
                    male: 0,
                    female: 0,
                    other: 0,
                    unspecifiedGender: 0,
                    specialCases: 0
                };
            }
        });

        /*
         * Add visible learners to their respective class groups.
         */
        visibleLearners.forEach(learner => {
            const grade = String(
                learner.grade || "Unspecified"
            ).trim();

            const key = academicKey_(
                grade,
                learner.className,
                learner.stream
            );

            if (!gradeMap[grade]) {
                gradeMap[grade] = {};
            }

            if (!gradeMap[grade][key]) {
                gradeMap[grade][key] = {
                    grade: grade,
                    className: learner.className,
                    stream: learner.stream,
                    learners: [],
                    male: 0,
                    female: 0,
                    other: 0,
                    unspecifiedGender: 0,
                    specialCases: 0
                };
            }

            const group = gradeMap[grade][key];

            group.learners.push(learner);

            const gender = String(
                learner.gender || "Unspecified"
            ).trim().toLowerCase();

            if (gender === "male") {
                group.male++;
            } else if (gender === "female") {
                group.female++;
            } else if (
                gender === "unspecified" ||
                !gender
            ) {
                group.unspecifiedGender++;
            } else {
                group.other++;
            }

            if (
                String(learner.specialCases || "").trim()
            ) {
                group.specialCases++;
            }
        });

        /*
         * Attach the relevant teacher allocations to each class.
         */
        const gradeGroups = Object.keys(gradeMap)
            .sort()
            .map(grade => ({
                grade: grade,

                classes: Object.keys(gradeMap[grade])
                    .map(key => {
                        const group = gradeMap[grade][key];

                        const permittedAssignments = admin
                            ? assignments
                            : myAssignments;

                        const classAssignments =
                            permittedAssignments.filter(item =>
                                academicKey_(
                                    item.grade,
                                    item.className,
                                    item.stream
                                ) === key
                            );

                        return Object.assign({}, group, {
                            total: group.learners.length,

                            classTeacher:
                                classAssignments.find(item =>
                                    item.type === "CLASS_TEACHER"
                                ) || null,

                            subjectTeachers:
                                classAssignments.filter(item =>
                                    item.type === "SUBJECT_TEACHER"
                                )
                        });
                    })
            }));

        /*
         * Return the workspace data.
         *
         * ICT Administrators:
         *   Institutional register, allocations, groups and catalogue.
         *
         * School Administrators:
         *   Institutional register, allocations, groups and catalogue.
         *
         * Class Managers:
         *   Allocated class register, relevant allocations, groups
         *   and Learning Area catalogue.
         *
         * Learning Area Teachers:
         *   Only their allocated class/learning-area register
         *   and their own assignments.
         */
        return {
            success: true,
            role: session.role,
            isAdministrator: admin,
            grades: gradeGroups,

            subjects: canManageOfferings
                ? getAcademicSubjects_()
                : [],

            assignments: admin
                ? assignments
                : myAssignments,

            groups: groups
        };

    } catch (error) {
        console.error(
            "Academic Administration workspace retrieval failed:",
            error
        );

        return {
            success: false,
            message: "The Academic Administration workspace could not be loaded. Please try again or contact School Administration."
        };
    }
}

function saveAcademicAllocation(request) {
    let lock = null;

    try {
        const session = getAcademicSession_(request);

        if (!isAcademicAdministrator_(session)) {
            throw new Error(
                "Only authorised administrators may allocate teachers."
            );
        }

        const data = request.data || {};

        const grade = validateInstitutionalText_(
            data.grade, "Grade", 60, true
        );

        const className = validateInstitutionalText_(
            data.className, "Class", 60, true
        );

        const stream = validateInstitutionalText_(
            data.stream, "Stream", 60, false
        );

        const year = validateInstitutionalText_(
            data.academicYear, "Academic year", 30, true
        );

        const type = cleanInput(data.type).toUpperCase();

        let subject = validateInstitutionalText_(
            data.subject || "", "Subject", 150, false
        );

        const teacherUsername = validateInstitutionalText_(
            data.teacherUsername, "Teacher username", 60, true
        );

        if (!["CLASS_TEACHER", "SUBJECT_TEACHER"].includes(type)) {
            throw new Error("Invalid teacher allocation type.");
        }

        if (type === "CLASS_TEACHER" && subject) {
            throw new Error(
                "A Class Manager allocation must not contain a learning area."
            );
        }

        if (type === "SUBJECT_TEACHER" && !subject) {
            throw new Error("Select an offered subject.");
        }

        const teacher = getInstitutionalUser_(teacherUsername);

        if (
            !teacher ||
            teacher.role !== ROLES.TEACHER ||
            teacher.status !== ACCOUNT_STATUS.ACTIVE
        ) {
            throw new Error("Select an active teacher account.");
        }

        if (type === "SUBJECT_TEACHER") {
            const offeredSubject = getAcademicSubjects_().find(item =>
                String(item.name || "").trim().toLowerCase() ===
                    subject.toLowerCase() ||
                String(item.code || "").trim().toLowerCase() ===
                    subject.toLowerCase()
            );

            if (!offeredSubject) {
                throw new Error(
                    "The selected subject is not registered as an offered subject."
                );
            }

            subject = String(offeredSubject.name).trim();
        }

        lock = LockService.getScriptLock();
        lock.waitLock(15000);

        const sheet = getAcademicAllocationsSheet_();
        const last = sheet.getLastRow();

        const rows = last < 2
            ? []
            : sheet.getRange(
                2, 1, last - 1, 12
            ).getValues();

        const existingIndex = rows.findIndex(row => {
            const sameClass =
                String(row[1] || "").trim().toLowerCase() ===
                    grade.toLowerCase() &&
                String(row[2] || "").trim().toLowerCase() ===
                    className.toLowerCase() &&
                String(row[3] || "").trim().toLowerCase() ===
                    stream.toLowerCase() &&
                String(row[4] || "").trim() === year &&
                String(row[5] || "").trim() === type;

            if (!sameClass) {
                return false;
            }

            if (type === "SUBJECT_TEACHER") {
                return String(row[6] || "").trim().toLowerCase() ===
                    subject.toLowerCase();
            }

            return true;
        });

        const timestamp = new Date();

        if (
            existingIndex >= 0 &&
            String(rows[existingIndex][8] || "")
                .trim()
                .toUpperCase() === "ACTIVE"
        ) {
            const existingRow = rows[existingIndex];

            sheet.getRange(existingIndex + 2, 7, 1, 6)
                .setValues([[
                    subject,
                    teacher.username,
                    "ACTIVE",
                    existingRow[9],
                    existingRow[10],
                    timestamp
                ]]);

        } else {
            sheet.appendRow([
                Utilities.getUuid(),
                grade,
                className,
                stream,
                year,
                type,
                subject,
                teacher.username,
                "ACTIVE",
                session.username,
                timestamp,
                timestamp
            ]);
        }

        writeAuditLog(
            session.username,
            session.role,
            "ACADEMIC_TEACHER_ALLOCATION: " + teacher.username,
            "SUCCESS",
            "",
            ""
        );

        return {
            success: true,
            message: "Teacher allocation saved successfully."
        };

    } catch (error) {
        console.error("Academic teacher allocation failed:", error);

        return {
            success: false,
            message: "The teacher allocation could not be saved. Please verify the details and try again."
        };

    } finally {
        if (lock && lock.hasLock()) {
            lock.releaseLock();
        }
    }
}

function submitAcademicGroup(request) {
    try {
        const session = getAcademicSession_(request);
        const data = request.data || {};

        if (session.role !== ROLES.TEACHER) {
            throw new Error("Only teachers may submit class clubs, societies or house lists.");
        }

        const grade = validateInstitutionalText_(data.grade, "Grade", 60, true);
        const className = validateInstitutionalText_(data.className, "Class", 60, true);
        const stream = validateInstitutionalText_(data.stream, "Stream", 60, false);
        const name = validateInstitutionalText_(data.name, "Group name", 100, true);
        const type = cleanInput(data.type).toUpperCase();

        if (!["CLUB", "SOCIETY", "HOUSE"].includes(type)) {
            throw new Error("Invalid group type.");
        }

        const assignments = getAcademicTeacherAssignments_();
        const authorised = assignments.some(item =>
            item.type === "CLASS_TEACHER" &&
            item.teacherUsername.toLowerCase() === session.username.toLowerCase() &&
            academicKey_(item.grade, item.className, item.stream) ===
            academicKey_(grade, className, stream)
        );

        if (!authorised) {
            throw new Error("You are not the allocated class teacher for this class.");
        }

        const members = Array.isArray(data.members)
            ? data.members.map(value => String(value))
            : [];

        if (!members.length || members.length > 500) {
            throw new Error("Select valid registered learners for this group.");
        }

        const allowed = getAcademicLearnerRecords_().filter(learner =>
            academicKey_(learner.grade, learner.className, learner.stream) ===
            academicKey_(grade, className, stream)
        );

        const allowedUsernames = new Set(
            allowed.map(item => item.username.toLowerCase())
        );

        if (members.some(username =>
            !allowedUsernames.has(username.toLowerCase())
        )) {
            throw new Error("The group contains a learner outside your allocated class.");
        }

        const sheet = getAcademicGroupsSheet_();

        sheet.appendRow([
            Utilities.getUuid(), type, name, grade,
            className, stream, JSON.stringify(members),
            "PENDING", session.username, new Date(), "", ""
        ]);

        writeAuditLog(
            session.username, session.role,
            "ACADEMIC_GROUP_SUBMITTED: " + name,
            "SUCCESS", "", ""
        );

        return {
            success: true,
            message: "Group submitted to School Administration for approval."
        };

    } catch (error) {
        console.error("Academic group submission failed:", error);

        return {
            success: false,
            message: "The group submission could not be completed. Please verify the details and try again."
        };
    }
}

function reviewAcademicGroup(request) {
    try {
        const session = getAcademicSession_(request);

        if (!isAcademicAdministrator_(session)) {
            throw new Error("Only School Administration or ICT Administration may review groups.");
        }

        const id = cleanInput(request.groupId);
        const decision = cleanInput(request.decision).toUpperCase();

        if (!id || !["APPROVED", "REJECTED"].includes(decision)) {
            throw new Error("Invalid group review request.");
        }

        const sheet = getAcademicGroupsSheet_();
        const last = sheet.getLastRow();

        if (last < 2) throw new Error("No group submissions found.");

        const rows = sheet.getRange(2, 1, last - 1, 12).getValues();
        const index = rows.findIndex(row => String(row[0]) === id);

        if (index < 0) throw new Error("Group submission not found.");

        sheet.getRange(index + 2, 8, 1, 5).setValues([[
            decision,
            rows[index][8],
            rows[index][9],
            session.username,
            new Date()
        ]]);

        writeAuditLog(
            session.username, session.role,
            "ACADEMIC_GROUP_" + decision + ": " + id,
            "SUCCESS", "", ""
        );

        return {
            success: true,
            message: "Group review completed."
        };

    } catch (error) {
        console.error("Academic group review failed:", error);

        return {
            success: false,
            message: "The group review could not be completed. Please verify your authorization and try again."
        };
    }
}

function submitAcademicClassReport(request) {
    try {
        const session = getAcademicSession_(request);

        if (session.role !== ROLES.TEACHER) {
            throw new Error("Only teachers may submit class reports.");
        }

        const data = request.data || {};
        const grade = validateInstitutionalText_(data.grade, "Grade", 60, true);
        const className = validateInstitutionalText_(data.className, "Class", 60, true);
        const stream = validateInstitutionalText_(data.stream, "Stream", 60, false);
        const details = validateInstitutionalText_(data.details, "Report", 2000, true);
        const type = validateInstitutionalText_(data.reportType, "Report type", 60, true);

        const authorised = getAcademicTeacherAssignments_().some(item =>
            item.teacherUsername.toLowerCase() === session.username.toLowerCase() &&
            academicKey_(item.grade, item.className, item.stream) ===
            academicKey_(grade, className, stream)
        );

        if (!authorised) {
            throw new Error("You are not allocated to this class.");
        }

        getAcademicReportsSheet_().appendRow([
            Utilities.getUuid(), grade, className, stream,
            type, details, session.username, new Date(),
            "SUBMITTED", "", ""
        ]);

        writeAuditLog(
            session.username, session.role,
            "ACADEMIC_CLASS_REPORT_SUBMITTED",
            "SUCCESS", "", ""
        );

        return {
            success: true,
            message: "Class report submitted to School Administration."
        };

    } catch (error) {
        console.error("Academic class report submission failed:", error);

        return {
            success: false,
            message: "The class report could not be submitted. Please verify the details and try again."
        };
    }
}

function saveLearnerDemographics(request) {
    try {
        const session = getAcademicSession_(request);

        if (!isAcademicAdministrator_(session)) {
            throw new Error("Only authorised administrators may verify learner demographic records.");
        }

        const username = validateInstitutionalText_(
            request.username, "Learner username", 60, true
        );

        const learner = getInstitutionalUser_(username);

        if (learner.role !== ROLES.LEARNER) {
            throw new Error("The selected account is not a learner.");
        }

        const gender = cleanInput(request.gender);
        const specialCases = cleanInput(request.specialCases || "");

        if (!["Male", "Female", "Other", "Prefer not to say"].includes(gender)) {
            throw new Error("Select a valid gender value.");
        }

        if (specialCases.length > 500) {
            throw new Error("Special-case information is too long.");
        }

        const index = getUserProfileStorageIndex_();
        const key = username.toLowerCase();
        const existing = index[key] || {
            rowNumber: 0,
            role: ROLES.LEARNER,
            linkedLearnerUsername: "",
            profileData: {}
        };

        const profile = Object.assign({}, existing.profileData, {
            gender: gender,
            specialCases: specialCases,
            demographicsVerified: true,
            demographicsVerifiedBy: session.username,
            demographicsVerifiedAt: new Date().toISOString()
        });

        const sheet = getUserProfilesSheet_();
        const values = [
            username,
            ROLES.LEARNER,
            existing.linkedLearnerUsername || "",
            JSON.stringify(profile),
            session.username,
            new Date()
        ];

        if (existing.rowNumber) {
            sheet.getRange(existing.rowNumber, 1, 1, 6)
                .setValues([values]);
        } else {
            sheet.appendRow(values);
        }

        writeAuditLog(
            session.username, session.role,
            "LEARNER_DEMOGRAPHICS_UPDATED: " + username,
            "SUCCESS", "", ""
        );

        return {
            success: true,
            message: "Learner demographic information saved."
        };

    } catch (error) {
        console.error("Learner demographics update failed:", error);

        return {
            success: false,
            message: "Learner demographic information could not be saved. Please verify the details and try again."
        };
    }
}



/***************************************************************
 * GSU AEGIS — LEARNER ACADEMIC WORKSPACE
 * Secure learner records, learning-area registration,
 * registration history and club/society membership.
 ***************************************************************/

const ACADEMIC_LEARNER_CONFIG_ = {
    OFFERINGS: "AcademicLearningAreaOfferings",
    REGISTRATIONS: "AcademicLearningAreaRegistrations",
    REGISTRATION_HISTORY: "AcademicRegistrationHistory",
    MEMBERSHIPS: "AcademicGroupMemberships",
    MEMBERSHIP_HISTORY: "AcademicMembershipHistory"
};


/* =============================================================
   WORKFLOW SHEETS
============================================================= */

function getAcademicWorkflowSheet_(name, headers) {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    let sheet = ss.getSheetByName(name);

    if (!sheet) {
        sheet = ss.insertSheet(name);
        sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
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
                "Academic workflow schema conflict in " + name +
                ". Expected column: " + header
            );
        }
    });

    return sheet;
}


function getAcademicOfferingsSheet_() {
    return getAcademicWorkflowSheet_(
        ACADEMIC_LEARNER_CONFIG_.OFFERINGS,
        [
            "OfferingID",
            "LearningAreaID",
            "LearningAreaName",
            "Grade",
            "ClassName",
            "Stream",
            "AcademicYear",
            "Category",
            "Status",
            "CreatedBy",
            "CreatedAt",
            "UpdatedAt"
        ]
    );
}


function getAcademicRegistrationsSheet_() {
    return getAcademicWorkflowSheet_(
        ACADEMIC_LEARNER_CONFIG_.REGISTRATIONS,
        [
            "RegistrationID",
            "Username",
            "LearningAreaID",
            "LearningAreaName",
            "OfferingID",
            "Grade",
            "ClassName",
            "Stream",
            "AcademicYear",
            "Status",
            "RequestedAt",
            "ReviewedBy",
            "ReviewedAt",
            "ReviewNote"
        ]
    );
}


function getAcademicRegistrationHistorySheet_() {
    return getAcademicWorkflowSheet_(
        ACADEMIC_LEARNER_CONFIG_.REGISTRATION_HISTORY,
        [
            "EventID",
            "RegistrationID",
            "Username",
            "LearningAreaID",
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


function getAcademicMembershipsSheet_() {
    return getAcademicWorkflowSheet_(
        ACADEMIC_LEARNER_CONFIG_.MEMBERSHIPS,
        [
            "MembershipID",
            "GroupID",
            "Username",
            "Status",
            "RequestedAt",
            "ReviewedBy",
            "ReviewedAt",
            "ReviewNote"
        ]
    );
}


function getAcademicMembershipHistorySheet_() {
    return getAcademicWorkflowSheet_(
        ACADEMIC_LEARNER_CONFIG_.MEMBERSHIP_HISTORY,
        [
            "EventID",
            "MembershipID",
            "GroupID",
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


function academicDateValue_(value) {
    return value instanceof Date
        ? value.toISOString()
        : String(value || "");
}


function academicAppendRegistrationEvent_(
    registration,
    eventType,
    previousStatus,
    newStatus,
    note,
    session
) {
    getAcademicRegistrationHistorySheet_().appendRow([
        Utilities.getUuid(),
        registration.id,
        registration.username,
        registration.learningAreaId,
        eventType,
        previousStatus || "",
        newStatus || "",
        note || "",
        session.username,
        session.role,
        new Date()
    ]);
}


function academicAppendMembershipEvent_(
    membership,
    eventType,
    previousStatus,
    newStatus,
    note,
    session
) {
    getAcademicMembershipHistorySheet_().appendRow([
        Utilities.getUuid(),
        membership.id,
        membership.groupId,
        membership.username,
        eventType,
        previousStatus || "",
        newStatus || "",
        note || "",
        session.username,
        session.role,
        new Date()
    ]);
}


/* =============================================================
   AUTHENTICATED LEARNER IDENTITY
============================================================= */

function getAcademicCurrentLearner_(username) {
    const account = getInstitutionalUser_(username);

    if (
        account.role !== ROLES.LEARNER ||
        account.status !== ACCOUNT_STATUS.ACTIVE
    ) {
        throw new Error("An active learner account is required.");
    }

    const sheet = getLearnerEnrolmentsSheet_();

    if (sheet.getLastRow() < 2) {
        throw new Error("No active learner enrolment was found.");
    }

    const rows = sheet.getRange(
        2, 1, sheet.getLastRow() - 1, 9
    ).getValues();

    const matches = rows.filter(row =>
        String(row[1] || "").trim().toLowerCase() ===
            account.username.toLowerCase() &&
        String(row[6] || "").trim().toUpperCase() === "ACTIVE"
    );

    if (matches.length !== 1) {
        throw new Error(
            matches.length
                ? "Multiple active enrolments exist. School Administration must reconcile this learner's records."
                : "No active learner enrolment was found."
        );
    }

    const row = matches[0];
    const profiles = getUserProfileStorageIndex_();
    const stored = profiles[account.username.toLowerCase()] || {};
    const profile = stored.profileData || {};
    const externalProfiles = getLearnerProfileIndex_();
    const external = externalProfiles[account.username.toLowerCase()] || {};

    const grade = String(
        profile.grade || external.grade || ""
    ).trim();

    if (!grade) {
        throw new Error(
            "Your grade is missing from your learner profile. Contact School Administration."
        );
    }

    return {
        username: account.username,
        fullName: account.fullName,
        grade: grade,
        className: String(row[3] || ""),
        stream: String(row[4] || ""),
        academicYear: String(row[5] || ""),
        enrolmentId: String(row[0] || "")
    };
}


/* =============================================================
   ACTIVE LEARNING-AREA OFFERINGS
============================================================= */

function getAcademicOfferingRecords_() {
    const sheet = getAcademicOfferingsSheet_();

    if (sheet.getLastRow() < 2) return [];

    return sheet.getRange(
        2, 1, sheet.getLastRow() - 1, 12
    ).getValues()
    .filter(row =>
        String(row[8] || "").toUpperCase() === "ACTIVE"
    )
    .map(row => ({
        id: String(row[0]),
        learningAreaId: String(row[1]),
        learningArea: String(row[2]),
        grade: String(row[3]),
        className: String(row[4]),
        stream: String(row[5]),
        academicYear: String(row[6]),
        category: String(row[7])
    }));
}


/* =============================================================
   LEARNER WORKSPACE DATA
============================================================= */

function getAcademicLearnerWorkspaceData_(session) {
    const learner = getAcademicCurrentLearner_(session.username);

    const assignments = getAcademicTeacherAssignments_().filter(item =>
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

    const classManager = assignments.find(item =>
        item.type === "CLASS_TEACHER"
    ) || null;

    const learningAreaTeachers = assignments.filter(item =>
        item.type === "SUBJECT_TEACHER"
    );

    const offerings = getAcademicOfferingRecords_().filter(item =>
        item.grade.toLowerCase() === learner.grade.toLowerCase() &&
        (!item.className ||
            item.className.toLowerCase() === learner.className.toLowerCase()) &&
        (!item.stream ||
            item.stream.toLowerCase() === learner.stream.toLowerCase()) &&
        (!item.academicYear ||
            item.academicYear === learner.academicYear)
    );

    const registrationSheet = getAcademicRegistrationsSheet_();

    const registrationRows = registrationSheet.getLastRow() < 2
        ? []
        : registrationSheet.getRange(
            2, 1, registrationSheet.getLastRow() - 1, 14
        ).getValues();

    const registrations = registrationRows
        .filter(row =>
            String(row[1] || "").toLowerCase() ===
            learner.username.toLowerCase()
        )
        .map(row => ({
            id: String(row[0]),
            learningAreaId: String(row[2]),
            learningArea: String(row[3]),
            offeringId: String(row[4]),
            grade: String(row[5]),
            className: String(row[6]),
            stream: String(row[7]),
            academicYear: String(row[8]),
            status: String(row[9]),
            requestedAt: academicDateValue_(row[10]),
            reviewedBy: String(row[11] || ""),
            reviewedAt: academicDateValue_(row[12]),
            reviewNote: String(row[13] || "")
        }));

    const historySheet = getAcademicRegistrationHistorySheet_();

    const registrationHistory = historySheet.getLastRow() < 2
        ? []
        : historySheet.getRange(
            2, 1, historySheet.getLastRow() - 1, 11
        ).getValues()
        .filter(row =>
            String(row[2] || "").toLowerCase() ===
            learner.username.toLowerCase()
        )
        .map(row => ({
            registrationId: String(row[1]),
            learningAreaId: String(row[3]),
            eventType: String(row[4]),
            previousStatus: String(row[5]),
            status: String(row[6]),
            note: String(row[7]),
            actor: String(row[8]),
            actorRole: String(row[9]),
            date: academicDateValue_(row[10])
        }));

    const groupSheet = getAcademicGroupsSheet_();

    const groupRows = groupSheet.getLastRow() < 2
        ? []
        : groupSheet.getRange(
            2, 1, groupSheet.getLastRow() - 1, 12
        ).getValues();

    const publishedGroups = groupRows
        .filter(row =>
            String(row[7] || "").toUpperCase() === "APPROVED" &&
            ["CLUB", "SOCIETY", "HOUSE"].includes(
                String(row[1] || "").toUpperCase()
            ) &&
            academicKey_(row[3], row[4], row[5]) ===
                academicKey_(
                    learner.grade,
                    learner.className,
                    learner.stream
                )
        )
        .map(row => ({
            id: String(row[0]),
            type: String(row[1]),
            name: String(row[2]),
            grade: String(row[3]),
            className: String(row[4]),
            stream: String(row[5]),
            originalMembers: (() => {
                try {
                    const parsed = JSON.parse(String(row[6] || "[]"));
                    return Array.isArray(parsed) ? parsed : [];
                } catch (error) {
                    return [];
                }
            })()
        }));

    const membershipSheet = getAcademicMembershipsSheet_();

    const membershipRows = membershipSheet.getLastRow() < 2
        ? []
        : membershipSheet.getRange(
            2, 1, membershipSheet.getLastRow() - 1, 8
        ).getValues();

    const memberships = membershipRows
        .filter(row =>
            String(row[2] || "").toLowerCase() ===
            learner.username.toLowerCase()
        )
        .map(row => ({
            id: String(row[0]),
            groupId: String(row[1]),
            status: String(row[3]),
            requestedAt: academicDateValue_(row[4]),
            reviewedBy: String(row[5] || ""),
            reviewedAt: academicDateValue_(row[6]),
            reviewNote: String(row[7] || "")
        }));

    const groups = publishedGroups
        .filter(group => group.type !== "HOUSE")
        .map(group => {
            const membership = memberships
                .slice()
                .reverse()
                .find(item => item.groupId === group.id);

            return {
                id: group.id,
                type: group.type,
                name: group.name,
                membershipId: membership ? membership.id : "",
                membershipStatus: membership
                    ? membership.status
                    : "NOT_JOINED"
            };
        });

    const house = publishedGroups.find(group =>
        group.type === "HOUSE" &&
        group.originalMembers.some(member =>
            String(member).toLowerCase() ===
            learner.username.toLowerCase()
        )
    ) || null;

    const relevantTeachers = registrations
        .filter(item => item.status === "VERIFIED")
        .map(registration => {
            const allocation = learningAreaTeachers.find(item =>
                item.subject.toLowerCase() ===
                registration.learningArea.toLowerCase()
            );

            return {
                learningArea: registration.learningArea,
                teacherUsername: allocation
                    ? allocation.teacherUsername
                    : "",
                allocationAvailable: Boolean(allocation)
            };
        });

    return {
        success: true,
        role: ROLES.LEARNER,
        isAdministrator: false,
        learner: learner,

        classManager: classManager
            ? {
                username: classManager.teacherUsername,
                grade: classManager.grade,
                className: classManager.className,
                stream: classManager.stream
            }
            : null,

        learningAreaTeachers: relevantTeachers,
        offerings: offerings,
        registrations: registrations,
        registrationHistory: registrationHistory,
        groups: groups,
        memberships: memberships,

        house: house
            ? {
                id: house.id,
                name: house.name
            }
            : null,

        progress: {
            available: false,
            reason: "Verified assessment results are not yet exposed to Academic Administration by the LMS or AAARS backend."
        }
    };
}


/* =============================================================
   CREATE LEARNING-AREA OFFERING
============================================================= */

function createAcademicLearningAreaOffering(request) {
    try {
        const session = getAcademicSession_(request);
        const data = request.data || {};

        const grade = validateInstitutionalText_(
            data.grade, "Grade", 60, true
        );

        const className = validateInstitutionalText_(
            data.className || "", "Class", 60, false
        );

        const stream = validateInstitutionalText_(
            data.stream || "", "Stream", 60, false
        );

        const academicYear = validateInstitutionalText_(
            data.academicYear, "Academic year", 30, true
        );

        const learningAreaId = validateInstitutionalText_(
            data.learningAreaId, "Learning area", 100, true
        );

        const category = cleanInput(data.category).toUpperCase();

        if (!["COMPULSORY", "ELECTIVE"].includes(category)) {
            throw new Error("Select COMPULSORY or ELECTIVE.");
        }

        const learningArea = getAcademicSubjects_().find(item =>
            item.id === learningAreaId
        );

        if (!learningArea) {
            throw new Error(
                "Select an active learning area from the institutional catalogue."
            );
        }

        if (!isAcademicAdministrator_(session)) {
            if (session.role !== ROLES.TEACHER) {
                throw new Error("You are not authorised to create offerings.");
            }

            const authorised = getAcademicTeacherAssignments_().some(item =>
                item.type === "CLASS_TEACHER" &&
                String(item.teacherUsername || "")
                    .trim()
                    .toLowerCase() ===
                    String(session.username || "")
                        .trim()
                        .toLowerCase() &&
                String(item.academicYear || "").trim() === academicYear &&
                academicKey_(
                    item.grade,
                    item.className,
                    item.stream
                ) === academicKey_(grade, className, stream)
            );

            if (!authorised) {
                throw new Error(
                    "Only the allocated Class Manager may create offerings for this class and academic year."
                );
            }
        }

        const lock = LockService.getScriptLock();
        lock.waitLock(15000);

        try {
            const sheet = getAcademicOfferingsSheet_();

            const rows = sheet.getLastRow() < 2
                ? []
                : sheet.getRange(
                    2, 1, sheet.getLastRow() - 1, 12
                ).getValues();

            const duplicate = rows.some(row =>
                String(row[1]) === learningAreaId &&
                academicKey_(row[3], row[4], row[5]) ===
                    academicKey_(grade, className, stream) &&
                String(row[6]) === academicYear &&
                String(row[7]).toUpperCase() === category &&
                String(row[8]).toUpperCase() === "ACTIVE"
            );

            if (duplicate) {
                throw new Error(
                    "This learning-area offering already exists."
                );
            }

            const id = Utilities.getUuid();

            sheet.appendRow([
                id,
                learningArea.id,
                learningArea.name,
                grade,
                className,
                stream,
                academicYear,
                category,
                "ACTIVE",
                session.username,
                new Date(),
                new Date()
            ]);

            writeAuditLog(
                session.username,
                session.role,
                "ACADEMIC_OFFERING_CREATED: " + id,
                "SUCCESS",
                "",
                ""
            );

            return {
                success: true,
                offeringId: id,
                message: "Learning-area offering published."
            };

        } finally {
            lock.releaseLock();
        }

    } catch (error) {
        console.error(
            "Academic offering creation failed:",
            error
        );

        return {
            success: false,
            message: "The learning-area offering could not be created. Please verify your details or contact School Administration."
        };
    }
}


/* =============================================================
   LEARNER REGISTRATION
============================================================= */

function registerLearnerLearningArea(request) {
    try {
        const session = getAcademicSession_(request);

        if (session.role !== ROLES.LEARNER) {
            throw new Error(
                "Only learners may submit their own registrations."
            );
        }

        const learner = getAcademicCurrentLearner_(session.username);

        const offeringId = validateInstitutionalText_(
            request.offeringId,
            "Offering",
            100,
            true
        );

        const offering = getAcademicOfferingRecords_().find(item =>
            item.id === offeringId
        );

        if (!offering) {
            throw new Error("This learning-area offering is unavailable.");
        }

        if (
            offering.grade.toLowerCase() !== learner.grade.toLowerCase() ||
            (offering.className &&
                offering.className.toLowerCase() !== learner.className.toLowerCase()) ||
            (offering.stream &&
                offering.stream.toLowerCase() !== learner.stream.toLowerCase()) ||
            (offering.academicYear &&
                offering.academicYear !== learner.academicYear)
        ) {
            throw new Error(
                "This offering is not available to your current class."
            );
        }

        const lock = LockService.getScriptLock();
        lock.waitLock(15000);

        try {
            const sheet = getAcademicRegistrationsSheet_();

            const rows = sheet.getLastRow() < 2
                ? []
                : sheet.getRange(
                    2, 1, sheet.getLastRow() - 1, 14
                ).getValues();

            const duplicate = rows.some(row =>
                String(row[1]).toLowerCase() ===
                    learner.username.toLowerCase() &&
                String(row[4]) === offeringId &&
                [
                    "PENDING",
                    "VERIFIED",
                    "PENDING_DEREGISTRATION"
                ].includes(String(row[9]).toUpperCase())
            );

            if (duplicate) {
                throw new Error(
                    "You already have an active or pending registration for this offering."
                );
            }

            const id = Utilities.getUuid();

            sheet.appendRow([
                id,
                learner.username,
                offering.learningAreaId,
                offering.learningArea,
                offering.id,
                learner.grade,
                learner.className,
                learner.stream,
                learner.academicYear,
                "PENDING",
                new Date(),
                "",
                "",
                ""
            ]);

            academicAppendRegistrationEvent_(
                {
                    id: id,
                    username: learner.username,
                    learningAreaId: offering.learningAreaId
                },
                "REGISTRATION_SUBMITTED",
                "",
                "PENDING",
                "",
                session
            );

            writeAuditLog(
                session.username,
                session.role,
                "LEARNER_REGISTRATION_SUBMITTED: " + id,
                "SUCCESS",
                "",
                ""
            );

            return {
                success: true,
                registrationId: id,
                status: "PENDING",
                message: "Registration submitted for verification."
            };

        } finally {
            lock.releaseLock();
        }

    } catch (error) {
        console.error(
            "Learner learning-area registration failed:",
            error
        );

        return {
            success: false,
            message: "Your registration could not be completed. Please try again or contact School Administration."
        };
    }
}


/* =============================================================
   VERIFY / REJECT / DEREGISTER
============================================================= */

function reviewLearnerLearningAreaRegistration(request) {
    try {
        const session = getAcademicSession_(request);

        const id = validateInstitutionalText_(
            request.registrationId,
            "Registration",
            100,
            true
        );

        const decision = cleanInput(request.decision).toUpperCase();

        const note = validateInstitutionalText_(
            request.note || "",
            "Review note",
            500,
            false
        );

        if (!["VERIFIED", "REJECTED", "DEREGISTERED"].includes(decision)) {
            throw new Error("Invalid registration decision.");
        }

        const lock = LockService.getScriptLock();
        lock.waitLock(15000);

        try {
            const sheet = getAcademicRegistrationsSheet_();

            if (sheet.getLastRow() < 2) {
                throw new Error("Registration was not found.");
            }

            const rows = sheet.getRange(
                2, 1, sheet.getLastRow() - 1, 14
            ).getValues();

            const index = rows.findIndex(row =>
                String(row[0]) === id
            );

            if (index < 0) {
                throw new Error("Registration was not found.");
            }

            const row = rows[index];
            const currentStatus = String(row[9]).toUpperCase();
            const registrationAcademicYear = String(
                row[8] || ""
            ).trim();

            if (
                decision === "DEREGISTERED" &&
                currentStatus !== "PENDING_DEREGISTRATION"
            ) {
                throw new Error(
                    "Only pending deregistration requests may be completed."
                );
            }

            if (
                decision !== "DEREGISTERED" &&
                currentStatus !== "PENDING"
            ) {
                throw new Error(
                    "Only pending registrations may be verified or rejected."
                );
            }

            const learner = getAcademicCurrentLearner_(
                String(row[1])
            );

            if (
                academicKey_(
                    learner.grade,
                    learner.className,
                    learner.stream
                ) !== academicKey_(row[5], row[6], row[7]) ||
                String(learner.academicYear || "").trim() !==
                    registrationAcademicYear
            ) {
                throw new Error(
                    "The learner's current enrolment differs from this registration. School Administration must reconcile it."
                );
            }

            if (!isAcademicAdministrator_(session)) {
                if (session.role !== ROLES.TEACHER) {
                    throw new Error(
                        "You are not authorised to review registrations."
                    );
                }

                const authorised = getAcademicTeacherAssignments_().some(item => {
                    if (
                        String(item.teacherUsername || "")
                            .trim()
                            .toLowerCase() !==
                        String(session.username || "")
                            .trim()
                            .toLowerCase()
                    ) {
                        return false;
                    }

                    if (
                        academicKey_(
                            item.grade,
                            item.className,
                            item.stream
                        ) !== academicKey_(row[5], row[6], row[7])
                    ) {
                        return false;
                    }

                    if (
                        String(item.academicYear || "").trim() !==
                        registrationAcademicYear
                    ) {
                        return false;
                    }

                    if (item.type === "CLASS_TEACHER") {
                        return true;
                    }

                    return item.type === "SUBJECT_TEACHER" &&
                        String(item.subject || "")
                            .trim()
                            .toLowerCase() ===
                        String(row[3] || "")
                            .trim()
                            .toLowerCase();
                });

                if (!authorised) {
                    throw new Error(
                        "Only the allocated Class Manager or relevant Learning Area Teacher may review this registration."
                    );
                }
            }

            sheet.getRange(index + 2, 10, 1, 5).setValues([[
                decision,
                row[10],
                session.username,
                new Date(),
                note
            ]]);

            academicAppendRegistrationEvent_(
                {
                    id: id,
                    username: String(row[1]),
                    learningAreaId: String(row[2])
                },
                "REGISTRATION_" + decision,
                currentStatus,
                decision,
                note,
                session
            );

            writeAuditLog(
                session.username,
                session.role,
                "LEARNER_REGISTRATION_" + decision + ": " + id,
                "SUCCESS",
                "",
                ""
            );

            return {
                success: true,
                status: decision,
                message: "Registration review saved."
            };

        } finally {
            lock.releaseLock();
        }

    } catch (error) {
        console.error(
            "Learning-area registration review failed:",
            error
        );

        return {
            success: false,
            message: "The registration review could not be completed. Please verify your authorization and try again."
        };
    }
}


function requestLearnerLearningAreaDeregistration(request) {
    try {
        const session = getAcademicSession_(request);

        if (session.role !== ROLES.LEARNER) {
            throw new Error(
                "Only learners may request deregistration of their own learning areas."
            );
        }

        const id = validateInstitutionalText_(
            request.registrationId,
            "Registration",
            100,
            true
        );

        const lock = LockService.getScriptLock();
        lock.waitLock(15000);

        try {
            const sheet = getAcademicRegistrationsSheet_();

            if (sheet.getLastRow() < 2) {
                throw new Error("Registration was not found.");
            }

            const rows = sheet.getRange(
                2, 1, sheet.getLastRow() - 1, 14
            ).getValues();

            const normalizedUsername = String(
                session.username || ""
            ).trim().toLowerCase();

            const index = rows.findIndex(row =>
                String(row[0] || "").trim() === id &&
                String(row[1] || "").trim().toLowerCase() ===
                    normalizedUsername
            );

            if (index < 0) {
                throw new Error("Your registration was not found.");
            }

            const row = rows[index];

            if (String(row[9] || "").trim().toUpperCase() !== "VERIFIED") {
                throw new Error(
                    "Only verified registrations may be submitted for deregistration."
                );
            }

            const learner = getAcademicCurrentLearner_(
                session.username
            );

            if (
                academicKey_(
                    learner.grade,
                    learner.className,
                    learner.stream
                ) !== academicKey_(row[5], row[6], row[7]) ||
                String(learner.academicYear || "").trim() !==
                    String(row[8] || "").trim()
            ) {
                throw new Error(
                    "This registration does not match your current class, stream and academic year. Contact School Administration for assistance."
                );
            }

            sheet.getRange(index + 2, 10, 1, 5).setValues([[
                "PENDING_DEREGISTRATION",
                row[10],
                "",
                "",
                "Deregistration requested by learner."
            ]]);

            academicAppendRegistrationEvent_(
                {
                    id: id,
                    username: session.username,
                    learningAreaId: String(row[2])
                },
                "DEREGISTRATION_REQUESTED",
                "VERIFIED",
                "PENDING_DEREGISTRATION",
                "",
                session
            );

            writeAuditLog(
                session.username,
                session.role,
                "LEARNER_DEREGISTRATION_REQUESTED: " + id,
                "SUCCESS",
                "",
                ""
            );

            return {
                success: true,
                status: "PENDING_DEREGISTRATION",
                message: "Deregistration request submitted."
            };

        } finally {
            lock.releaseLock();
        }

    } catch (error) {
        console.error(
            "Learner learning-area deregistration request failed:",
            error
        );

        return {
            success: false,
            message: "Your deregistration request could not be completed. Please try again or contact School Administration."
        };
    }
}


/* =============================================================
   CLUB / SOCIETY MEMBERSHIP REQUESTS
============================================================= */

function requestAcademicGroupMembership(request) {
    try {
        const session = getAcademicSession_(request);

        if (session.role !== ROLES.LEARNER) {
            throw new Error(
                "Only learners may request their own group membership."
            );
        }

        const learner = getAcademicCurrentLearner_(session.username);

        const groupId = validateInstitutionalText_(
            request.groupId,
            "Group",
            100,
            true
        );

        const normalizedUsername = String(
            session.username || ""
        ).trim().toLowerCase();

        if (
            !normalizedUsername ||
            String(learner.username || "").trim().toLowerCase() !==
                normalizedUsername
        ) {
            throw new Error(
                "Your learner account could not be verified. Contact School Administration."
            );
        }

        const groupSheet = getAcademicGroupsSheet_();

        if (groupSheet.getLastRow() < 2) {
            throw new Error("No published clubs or societies are available.");
        }

        const groups = groupSheet.getRange(
            2, 1, groupSheet.getLastRow() - 1, 12
        ).getValues();

        const group = groups.find(row =>
            String(row[0] || "").trim() === groupId &&
            String(row[7] || "").trim().toUpperCase() === "APPROVED" &&
            ["CLUB", "SOCIETY"].includes(
                String(row[1] || "").trim().toUpperCase()
            )
        );

        if (!group) {
            throw new Error(
                "This club or society is not published or available."
            );
        }

        if (
            academicKey_(group[3], group[4], group[5]) !==
            academicKey_(
                learner.grade,
                learner.className,
                learner.stream
            )
        ) {
            throw new Error(
                "This group is not assigned to your current class and stream."
            );
        }

        const lock = LockService.getScriptLock();
        lock.waitLock(15000);

        try {
            const sheet = getAcademicMembershipsSheet_();

            const rows = sheet.getLastRow() < 2
                ? []
                : sheet.getRange(
                    2, 1, sheet.getLastRow() - 1, 8
                ).getValues();

            const existing = rows.some(row =>
                String(row[1] || "").trim() === groupId &&
                String(row[2] || "").trim().toLowerCase() ===
                    normalizedUsername &&
                ["PENDING", "APPROVED"].includes(
                    String(row[3] || "").trim().toUpperCase()
                )
            );

            if (existing) {
                throw new Error(
                    "You already have a pending request or approved membership."
                );
            }

            const id = Utilities.getUuid();

            sheet.appendRow([
                id,
                groupId,
                learner.username,
                "PENDING",
                new Date(),
                "",
                "",
                ""
            ]);

            academicAppendMembershipEvent_(
                {
                    id: id,
                    groupId: groupId,
                    username: learner.username
                },
                "MEMBERSHIP_REQUESTED",
                "",
                "PENDING",
                "",
                session
            );

            writeAuditLog(
                session.username,
                session.role,
                "ACADEMIC_GROUP_MEMBERSHIP_REQUESTED: " + id,
                "SUCCESS",
                "",
                ""
            );

            return {
                success: true,
                membershipId: id,
                status: "PENDING",
                message: "Membership request submitted."
            };

        } finally {
            lock.releaseLock();
        }

    } catch (error) {
        console.error(
            "Academic group membership request failed:",
            error
        );

        return {
            success: false,
            message: "Your membership request could not be completed. Please try again or contact School Administration."
        };
    }
}


function reviewAcademicGroupMembership(request) {
    try {
        const session = getAcademicSession_(request);

        const id = validateInstitutionalText_(
            request.membershipId,
            "Membership",
            100,
            true
        );

        const decision = cleanInput(request.decision).toUpperCase();

        const note = validateInstitutionalText_(
            request.note || "",
            "Review note",
            500,
            false
        );

        if (!["APPROVED", "REJECTED"].includes(decision)) {
            throw new Error("Invalid membership decision.");
        }

        const lock = LockService.getScriptLock();
        lock.waitLock(15000);

        try {
            const sheet = getAcademicMembershipsSheet_();

            if (sheet.getLastRow() < 2) {
                throw new Error("Membership request was not found.");
            }

            const rows = sheet.getRange(
                2, 1, sheet.getLastRow() - 1, 8
            ).getValues();

            const index = rows.findIndex(row =>
                String(row[0] || "").trim() === id
            );

            if (index < 0) {
                throw new Error("Membership request was not found.");
            }

            const row = rows[index];

            if (String(row[3] || "").trim().toUpperCase() !== "PENDING") {
                throw new Error(
                    "Only pending membership requests may be reviewed."
                );
            }

            const groupSheet = getAcademicGroupsSheet_();

            const groupRows = groupSheet.getLastRow() < 2
                ? []
                : groupSheet.getRange(
                    2, 1, groupSheet.getLastRow() - 1, 12
                ).getValues();

            const group = groupRows.find(item =>
                String(item[0] || "").trim() ===
                    String(row[1] || "").trim() &&
                String(item[7] || "").trim().toUpperCase() === "APPROVED"
            );

            if (!group) {
                throw new Error("The group is no longer published.");
            }

            const membershipUsername = String(
                row[2] || ""
            ).trim().toLowerCase();

            if (!membershipUsername) {
                throw new Error(
                    "The membership request has no valid learner account."
                );
            }

            const learner = getAcademicCurrentLearner_(
                String(row[2]).trim()
            );

            if (
                String(learner.username || "").trim().toLowerCase() !==
                    membershipUsername ||
                academicKey_(
                    learner.grade,
                    learner.className,
                    learner.stream
                ) !== academicKey_(group[3], group[4], group[5])
            ) {
                throw new Error(
                    "The learner's current class and stream do not match this group. School Administration must reconcile the record."
                );
            }

            if (!isAcademicAdministrator_(session)) {
                if (session.role !== ROLES.TEACHER) {
                    throw new Error(
                        "You are not authorised to review memberships."
                    );
                }

                const reviewerUsername = String(
                    session.username || ""
                ).trim().toLowerCase();

                const groupAcademicYear = String(
                    group[11] || ""
                ).trim();

                const authorised = getAcademicTeacherAssignments_().some(item =>
                    String(item.type || "").trim().toUpperCase() ===
                        "CLASS_TEACHER" &&
                    String(item.teacherUsername || "")
                        .trim()
                        .toLowerCase() === reviewerUsername &&
                    academicKey_(
                        item.grade,
                        item.className,
                        item.stream
                    ) === academicKey_(group[3], group[4], group[5]) &&
                    (
                        !groupAcademicYear ||
                        String(item.academicYear || "").trim() ===
                            groupAcademicYear
                    )
                );

                if (!authorised) {
                    throw new Error(
                        "Only the allocated Class Manager may review this membership."
                    );
                }
            }

            sheet.getRange(index + 2, 4, 1, 5).setValues([[
                decision,
                row[4],
                session.username,
                new Date(),
                note
            ]]);

            academicAppendMembershipEvent_(
                {
                    id: id,
                    groupId: String(row[1]),
                    username: String(row[2])
                },
                "MEMBERSHIP_" + decision,
                "PENDING",
                decision,
                note,
                session
            );

            writeAuditLog(
                session.username,
                session.role,
                "ACADEMIC_GROUP_MEMBERSHIP_" + decision + ": " + id,
                "SUCCESS",
                "",
                ""
            );

            return {
                success: true,
                status: decision,
                message: "Membership review saved."
            };

        } finally {
            lock.releaseLock();
        }

    } catch (error) {
        console.error(
            "Academic group membership review failed:",
            error
        );

        return {
            success: false,
            message: "The membership review could not be completed. Please verify your authorization and try again."
        };
    }
}


/* =============================================================
   FINAL ACADEMIC ADMINISTRATION DISPATCHER
   Replaces the earlier dispatcher while preserving its actions.
============================================================= */

function academicAdministration(request) {
    request = request || {};

    let response;

    try {
        const operation = String(
            request.operation || ""
        ).trim();

        const session = getAcademicSession_(request);

        switch (operation) {

            case "getData": {
                if (session.role === ROLES.LEARNER) {
                    response = getAcademicLearnerWorkspaceData_(session);
                } else {
                    response = getAcademicAdministrationData(request);
                }
                break;
            }

            case "saveAllocation":
                response = saveAcademicAllocation(request);
                break;

            case "submitGroup":
                response = submitAcademicGroup(request);
                break;

            case "reviewGroup":
                response = reviewAcademicGroup(request);
                break;

            case "submitClassReport":
                response = submitAcademicClassReport(request);
                break;

            case "saveDemographics":
                response = saveLearnerDemographics(request);
                break;

            case "createOffering":
                response = createAcademicLearningAreaOffering(request);
                break;

            case "registerLearningArea":
                response = registerLearnerLearningArea(request);
                break;

            case "reviewRegistration":
                response = reviewLearnerLearningAreaRegistration(request);
                break;

            case "requestDeregistration":
                response = requestLearnerLearningAreaDeregistration(request);
                break;

            case "requestGroupMembership":
                response = requestAcademicGroupMembership(request);
                break;

            case "reviewGroupMembership":
                response = reviewAcademicGroupMembership(request);
                break;

            default:
                return {
                    success: false,
                    message: "This request could not be completed."
                };
        }

        if (!response || response.success !== true) {
            return {
                success: false,
                message: "Your request could not be completed. Please try again or contact School Administration."
            };
        }

        return response;

    } catch (error) {
        console.error(
            "Academic Administration dispatcher failure:",
            error
        );

        return {
            success: false,
            message: "Your request could not be completed. Please try again or contact School Administration."
        };
    }
}