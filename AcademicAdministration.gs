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
            String(row[6] || "").toUpperCase() === "ACTIVE"
        )
        .map(row => {
            const username = String(row[1] || "").trim();
            const key = username.toLowerCase();
            const stored = profiles[key] || {};
            const profile = stored.profileData || {};
            const external = externalProfiles[key] || {};

            return {
                username: username,
                fullName: String(row[2] || ""),
                className: String(row[3] || ""),
                stream: String(row[4] || ""),
                academicYear: String(row[5] || ""),
                grade: String(
                    profile.grade || external.grade || row[3] || ""
                ),
                gender: String(profile.gender || "Unspecified"),
                specialCases: String(
                    profile.specialCases || ""
                )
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

        const learners = getAcademicLearnerRecords_();
        const assignments = getAcademicTeacherAssignments_();

        const myAssignments = assignments.filter(item =>
            item.teacherUsername.toLowerCase() ===
            session.username.toLowerCase()
        );

        let visibleLearners = learners;

        if (!admin) {
            if (session.role !== ROLES.TEACHER) {
                throw new Error("This workspace is not available to your role.");
            }

            const permittedKeys = new Set(
                myAssignments.map(item =>
                    academicKey_(
                        item.grade,
                        item.className,
                        item.stream
                    )
                )
            );

            visibleLearners = learners.filter(learner =>
                permittedKeys.has(
                    academicKey_(
                        learner.grade,
                        learner.className,
                        learner.stream
                    )
                )
            );
        }

        const groupsSheet = getAcademicGroupsSheet_();
        const groupLast = groupsSheet.getLastRow();
        const groups = groupLast < 2 ? [] :
            groupsSheet.getRange(
                2, 1, groupLast - 1, 12
            ).getValues()
            .filter(row =>
                admin ||
                myAssignments.some(item =>
                    academicKey_(item.grade, item.className, item.stream) ===
                    academicKey_(row[3], row[4], row[5])
                )
            )
            .map(row => ({
                id: String(row[0]),
                type: String(row[1]),
                name: String(row[2]),
                grade: String(row[3]),
                className: String(row[4]),
                stream: String(row[5]),
                members: JSON.parse(String(row[6] || "[]")),
                status: String(row[7])
            }));

        const gradeMap = {};

        visibleLearners.forEach(learner => {
            const grade = learner.grade || "Unspecified";
            const key = academicKey_(
                grade, learner.className, learner.stream
            );

            if (!gradeMap[grade]) gradeMap[grade] = {};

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

            const gender = learner.gender.toLowerCase();

            if (gender === "male") group.male++;
            else if (gender === "female") group.female++;
            else if (gender !== "unspecified") group.other++;
            else group.unspecifiedGender++;

            if (learner.specialCases.trim()) {
                group.specialCases++;
            }
        });

        const gradeGroups = Object.keys(gradeMap).sort().map(grade => ({
            grade: grade,
            classes: Object.keys(gradeMap[grade]).map(key => {
                const group = gradeMap[grade][key];

                const classAssignments = assignments.filter(item =>
                    academicKey_(item.grade, item.className, item.stream) === key
                );

                return Object.assign(group, {
                    total: group.learners.length,
                    classTeacher: classAssignments.find(item =>
                        item.type === "CLASS_TEACHER"
                    ) || null,
                    subjectTeachers: classAssignments.filter(item =>
                        item.type === "SUBJECT_TEACHER"
                    )
                });
            })
        }));

        return {
            success: true,
            role: session.role,
            isAdministrator: admin,
            grades: gradeGroups,
            subjects: admin ? getAcademicSubjects_() : [],
            assignments: admin ? assignments : myAssignments,
            groups: groups
        };

    } catch (error) {
        console.error("Academic Administration: " + error.message);
        return {
            success: false,
            message: error.message
        };
    }
}

function saveAcademicAllocation(request) {
    let lock = null;

    try {
        const session = getAcademicSession_(request);

        if (!isAcademicAdministrator_(session)) {
            throw new Error("Only authorised administrators may allocate teachers.");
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
        const subject = validateInstitutionalText_(
            data.subject || "", "Subject", 150, false
        );
        const teacherUsername = validateInstitutionalText_(
            data.teacherUsername, "Teacher username", 60, true
        );

        if (!["CLASS_TEACHER", "SUBJECT_TEACHER"].includes(type)) {
            throw new Error("Invalid teacher allocation type.");
        }

        if (type === "SUBJECT_TEACHER" && !subject) {
            throw new Error("Select an offered subject.");
        }

        const teacher = getInstitutionalUser_(teacherUsername);

        if (
            teacher.role !== ROLES.TEACHER ||
            teacher.status !== ACCOUNT_STATUS.ACTIVE
        ) {
            throw new Error("Select an active teacher account.");
        }

        if (type === "SUBJECT_TEACHER") {
            const offered = getAcademicSubjects_().some(item =>
                item.name.toLowerCase() === subject.toLowerCase() ||
                item.code.toLowerCase() === subject.toLowerCase()
            );

            if (!offered) {
                throw new Error("The selected subject is not registered as an offered subject.");
            }
        }

        lock = LockService.getScriptLock();
        lock.waitLock(15000);

        const sheet = getAcademicAllocationsSheet_();
        const last = sheet.getLastRow();
        const rows = last < 2 ? [] :
            sheet.getRange(2, 1, last - 1, 12).getValues();

        const sameAssignment = row =>
            String(row[1]).toLowerCase() === grade.toLowerCase() &&
            String(row[2]).toLowerCase() === className.toLowerCase() &&
            String(row[3]).toLowerCase() === stream.toLowerCase() &&
            String(row[4]) === year &&
            String(row[5]) === type &&
            String(row[6]).toLowerCase() === subject.toLowerCase();

        const existingIndex = rows.findIndex(row =>
            sameAssignment(row) &&
            String(row[8]).toUpperCase() === "ACTIVE"
        );

        const timestamp = new Date();

        if (existingIndex >= 0) {
            const rowNumber = existingIndex + 2;
            sheet.getRange(rowNumber, 8, 1, 5)
                .setValues([[
                    teacher.username,
                    "ACTIVE",
                    rows[existingIndex][9],
                    rows[existingIndex][10],
                    timestamp
                ]]);
        } else {
            sheet.appendRow([
                Utilities.getUuid(), grade, className, stream,
                year, type, subject, teacher.username,
                "ACTIVE", session.username, timestamp, timestamp
            ]);
        }

        writeAuditLog(
            session.username,
            session.role,
            "ACADEMIC_TEACHER_ALLOCATION: " + teacher.username,
            "SUCCESS", "", ""
        );

        return {
            success: true,
            message: "Teacher allocation saved successfully."
        };

    } catch (error) {
        return { success: false, message: error.message };
    } finally {
        if (lock && lock.hasLock()) lock.releaseLock();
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
        return { success: false, message: error.message };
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
        return { success: false, message: error.message };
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
        return { success: false, message: error.message };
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
        return { success: false, message: error.message };
    }
}

function academicAdministration(request) {
    request = request || {};

    switch (String(request.operation || "")) {
        case "getData":
            return getAcademicAdministrationData(request);

        case "saveAllocation":
            return saveAcademicAllocation(request);

        case "submitGroup":
            return submitAcademicGroup(request);

        case "reviewGroup":
            return reviewAcademicGroup(request);

        case "submitClassReport":
            return submitAcademicClassReport(request);

        case "saveDemographics":
            return saveLearnerDemographics(request);

        default:
            return {
                success: false,
                message: "Unsupported Academic Administration operation."
            };
    }
}