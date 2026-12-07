/************************************************
 * GSU DIGITAL LEARNING CENTRE — LMS FOUNDATION
 ************************************************/

const GSU_LMS_CONFIG_ = {
    TASKS: "LMSTasks",
    MATERIALS: "LMSMaterials"
};


/************************************************
 * LMS STORAGE
 ************************************************/

function getLMSSheet_(name, headers) {

    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    let sheet = ss.getSheetByName(name);

    if (!sheet) {
        sheet = ss.insertSheet(name);

        sheet.getRange(1, 1, 1, headers.length)
            .setValues([headers]);

        sheet.setFrozenRows(1);

        return sheet;
    }

    const existing = sheet.getRange(
        1, 1, 1, headers.length
    ).getDisplayValues()[0];

    headers.forEach((header, index) => {

        if (
            String(existing[index] || "").trim() !==
            header
        ) {
            throw new Error(
                "LMS storage schema conflict: " + name
            );
        }

    });

    return sheet;
}


function getLMSTasksSheet_() {

    return getLMSSheet_(
        GSU_LMS_CONFIG_.TASKS,
        [
            "TaskID",
            "SubjectID",
            "SubjectName",
            "OfferingID",
            "TaskType",
            "Title",
            "Instructions",
            "AudienceJSON",
            "StartAt",
            "Deadline",
            "TimeLimitMinutes",
            "Status",
            "CreatedBy",
            "CreatedAt",
            "UpdatedAt"
        ]
    );
}


function getLMSMaterialsSheet_() {

    return getLMSSheet_(
        GSU_LMS_CONFIG_.MATERIALS,
        [
            "MaterialID",
            "SubjectID",
            "SubjectName",
            "OfferingID",
            "Title",
            "Description",
            "MaterialType",
            "FileURL",
            "FileID",
            "AudienceJSON",
            "Status",
            "UploadedBy",
            "UploadedAt",
            "UpdatedAt"
        ]
    );
}


/************************************************
 * LMS SESSION AND ACCESS
 ************************************************/

function getLMSSession_(request) {

    const session = getVerifiedSession(
        request && request.sessionToken
    );

    if (!session) {
        throw new Error(
            "Session expired. Please sign in again."
        );
    }

    if (
        !isDashboardModuleAllowed_(
            session.role,
            session.username,
            "digital_learning_centre"
        )
    ) {
        throw new Error(
            "You are not authorised to access the Digital Learning Centre."
        );
    }

    if (
        ![
            ROLES.ICT_ADMIN,
            ROLES.SCHOOL_ADMIN,
            ROLES.TEACHER,
            ROLES.LEARNER
        ].includes(session.role)
    ) {
        throw new Error(
            "This learning workspace is not available to your account."
        );
    }

    return session;
}


/************************************************
 * LMS SUBJECT CATALOGUE
 ************************************************/

function getLearningCentreData(request) {

    try {

        const session = getLMSSession_(request);

        const username = String(
            session.username || ""
        ).trim().toLowerCase();

        const isAdministrator = [
            ROLES.ICT_ADMIN,
            ROLES.SCHOOL_ADMIN
        ].includes(session.role);

        const isTeacher =
            session.role === ROLES.TEACHER;

        const subjects = getAcademicSubjects_();

        const assignments =
            isTeacher
                ? getAcademicTeacherAssignments_().filter(item =>
                    String(item.teacherUsername || "")
                        .trim().toLowerCase() === username &&
                    item.type === "SUBJECT_TEACHER"
                )
                : [];

        const registrationSheet =
            getAcademicRegistrationsSheet_();

        const lastRow = registrationSheet.getLastRow();

        const registrations = lastRow < 2
            ? []
            : registrationSheet.getRange(
                2, 1, lastRow - 1, 14
            ).getValues()
                .filter(row =>
                    String(row[9] || "")
                        .trim().toUpperCase() === "VERIFIED"
                )
                .map(row => ({
                    registrationID: String(row[0] || ""),
                    username: String(row[1] || ""),
                    subjectID: String(row[2] || ""),
                    subjectName: String(row[3] || ""),
                    offeringID: String(row[4] || ""),
                    grade: String(row[5] || ""),
                    className: String(row[6] || ""),
                    stream: String(row[7] || ""),
                    academicYear: String(row[8] || "")
                }));

        let visibleRegistrations = [];

        if (isAdministrator) {

            visibleRegistrations = registrations;

        } else if (session.role === ROLES.LEARNER) {

            visibleRegistrations = registrations.filter(item =>
                item.username.trim().toLowerCase() === username
            );

        } else if (isTeacher) {

            visibleRegistrations = registrations.filter(registration =>
                assignments.some(assignment =>
                    String(assignment.subject || "")
                        .trim().toLowerCase() ===
                    registration.subjectName.trim().toLowerCase() &&

                    String(assignment.grade || "")
                        .trim().toLowerCase() ===
                    registration.grade.trim().toLowerCase() &&

                    String(assignment.className || "")
                        .trim().toLowerCase() ===
                    registration.className.trim().toLowerCase() &&

                    String(assignment.stream || "")
                        .trim().toLowerCase() ===
                    registration.stream.trim().toLowerCase() &&

                    String(assignment.academicYear || "").trim() ===
                    registration.academicYear
                )
            );

        }

        const subjectMap = {};

        visibleRegistrations.forEach(registration => {

            const subject = subjects.find(item =>
                String(item.id) === registration.subjectID
            );

            if (!subject) return;

            const key = registration.subjectID;

            if (!subjectMap[key]) {

                subjectMap[key] = {
                    id: subject.id,
                    code: subject.code,
                    name: subject.name,
                    offerings: [],
                    registeredLearners: 0
                };

            }

            const existingOffering =
                subjectMap[key].offerings.find(item =>
                    item.offeringID === registration.offeringID
                );

            if (!existingOffering) {

                subjectMap[key].offerings.push({
                    offeringID: registration.offeringID,
                    grade: registration.grade,
                    className: registration.className,
                    stream: registration.stream,
                    academicYear: registration.academicYear,
                    registeredLearners: 0
                });

            }

            const offering =
                subjectMap[key].offerings.find(item =>
                    item.offeringID === registration.offeringID
                );

            offering.registeredLearners++;
            subjectMap[key].registeredLearners++;

        });

        /*
         * Administrators can see every active subject.
         * Subjects without verified learner registrations
         * remain visible with an empty offering list.
         */

        if (isAdministrator) {

            subjects.forEach(subject => {

                if (!subjectMap[subject.id]) {

                    subjectMap[subject.id] = {
                        id: subject.id,
                        code: subject.code,
                        name: subject.name,
                        offerings: [],
                        registeredLearners: 0
                    };

                }

            });

        }

        const subjectList = Object.values(subjectMap)
            .sort((a, b) =>
                a.name.localeCompare(b.name)
            );

        return {
            success: true,
            role: session.role,
            subjects: subjectList,
            totalSubjects: subjectList.length,
            totalOfferings: subjectList.reduce(
                (total, subject) =>
                    total + subject.offerings.length,
                0
            )
        };

    } catch (error) {

        console.error(
            "Learning Centre retrieval failed:",
            error
        );

        return {
            success: false,
            message: error.message ||
                "The Digital Learning Centre could not be loaded."
        };

    }

}

