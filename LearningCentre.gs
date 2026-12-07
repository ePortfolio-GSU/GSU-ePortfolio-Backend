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

/************************************************
 * LMS LEARNING ACTIVITIES — CREATE AND LIST
 ************************************************/

function manageLearningCentreTasks(request) {

    try {

        const session = getLMSSession_(request);
        const operation = String(
            request && request.operation || ""
        ).trim().toUpperCase();

        const isAdministrator = [
            ROLES.ICT_ADMIN,
            ROLES.SCHOOL_ADMIN
        ].includes(session.role);

        const isTeacher = session.role === ROLES.TEACHER;
        const username = String(session.username || "")
            .trim()
            .toLowerCase();

        const sheet = getLMSTasksSheet_();
        const registrationSheet =
            getAcademicRegistrationsSheet_();

        const registrationLastRow = registrationSheet.getLastRow();

        const registrations = registrationLastRow < 2
            ? []
            : registrationSheet.getRange(
                2, 1, registrationLastRow - 1, 14
            ).getValues()
                .filter(row =>
                    String(row[9] || "").trim().toUpperCase() === "VERIFIED"
                )
                .map(row => ({
                    username: String(row[1] || "").trim(),
                    subjectID: String(row[2] || "").trim(),
                    subjectName: String(row[3] || "").trim(),
                    offeringID: String(row[4] || "").trim(),
                    grade: String(row[5] || "").trim(),
                    className: String(row[6] || "").trim(),
                    stream: String(row[7] || "").trim(),
                    academicYear: String(row[8] || "").trim()
                }));

        const assignments = isTeacher
            ? getAcademicTeacherAssignments_().filter(item =>
                String(item.teacherUsername || "")
                    .trim().toLowerCase() === username &&
                item.type === "SUBJECT_TEACHER"
            )
            : [];

        function teacherOwnsRegistration(registration) {
            return assignments.some(assignment =>
                String(assignment.subject || "").trim().toLowerCase() ===
                    registration.subjectName.toLowerCase() &&
                String(assignment.grade || "").trim().toLowerCase() ===
                    registration.grade.toLowerCase() &&
                String(assignment.className || "").trim().toLowerCase() ===
                    registration.className.toLowerCase() &&
                String(assignment.stream || "").trim().toLowerCase() ===
                    registration.stream.toLowerCase() &&
                String(assignment.academicYear || "").trim() ===
                    registration.academicYear
            );
        }

        if (operation === "LIST") {

            const lastRow = sheet.getLastRow();

            const rows = lastRow < 2
                ? []
                : sheet.getRange(
                    2, 1, lastRow - 1, 15
                ).getValues();

            const tasks = rows
                .filter(row =>
                    String(row[11] || "").trim().toUpperCase() === "PUBLISHED"
                )
                .filter(row => {

                    let audience = [];

                    try {
                        audience = JSON.parse(String(row[7] || "[]"));
                    } catch (error) {
                        audience = [];
                    }

                    if (isAdministrator) return true;

                    if (session.role === ROLES.LEARNER) {
                        return audience.some(target =>
                            String(target).trim().toLowerCase() === username
                        );
                    }

                    if (isTeacher) {
                        return registrations.some(registration =>
                            registration.subjectID === String(row[1] || "").trim() &&
                            registration.offeringID === String(row[3] || "").trim() &&
                            teacherOwnsRegistration(registration)
                        );
                    }

                    return false;

                })
                .map(row => ({
                    taskID: String(row[0] || ""),
                    subjectID: String(row[1] || ""),
                    subjectName: String(row[2] || ""),
                    offeringID: String(row[3] || ""),
                    taskType: String(row[4] || ""),
                    title: String(row[5] || ""),
                    instructions: String(row[6] || ""),
                    audience: (() => {
                        try {
                            return JSON.parse(String(row[7] || "[]"));
                        } catch (error) {
                            return [];
                        }
                    })(),
                    startAt: academicDateValue_(row[8]),
                    deadline: academicDateValue_(row[9]),
                    timeLimitMinutes: Number(row[10]) || 0,
                    status: String(row[11] || ""),
                    createdBy: String(row[12] || ""),
                    createdAt: academicDateValue_(row[13]),
                    updatedAt: academicDateValue_(row[14])
                }));

            return {
                success: true,
                tasks: tasks,
                totalTasks: tasks.length
            };
        }

        if (operation !== "CREATE") {
            throw new Error("Unsupported learning activity operation.");
        }

        if (!isAdministrator && !isTeacher) {
            throw new Error(
                "Only authorised administrators and teachers can publish learning activities."
            );
        }

        const subjectID = String(request.subjectID || "").trim();
        const offeringID = String(request.offeringID || "").trim();
        const taskType = String(request.taskType || "").trim().toUpperCase();
        const title = String(request.title || "").trim();
        const instructions = String(request.instructions || "").trim();
        const deadline = new Date(request.deadline);

        const timeLimit = request.timeLimitMinutes === "" ||
            request.timeLimitMinutes === null ||
            request.timeLimitMinutes === undefined
                ? 0
                : Number(request.timeLimitMinutes);

        const allowedTypes = [
            "ASSIGNMENT",
            "PROJECT",
            "CLASS_TEST",
            "SELF_TEST",
            "READING_TEST",
            "WRITING_TEST",
            "GUIDED_TEST",
            "GROUP_TASK",
            "INDIVIDUAL_TASK"
        ];

        if (!subjectID || !offeringID) {
            throw new Error("Select a valid learning area and class offering.");
        }

        if (!allowedTypes.includes(taskType)) {
            throw new Error("Select a valid learning activity type.");
        }

        if (!title || title.length > 180) {
            throw new Error("Enter an activity title of no more than 180 characters.");
        }

        if (!instructions) {
            throw new Error("Activity instructions are required.");
        }

        if (
            !request.deadline ||
            Number.isNaN(deadline.getTime()) ||
            deadline <= new Date()
        ) {
            throw new Error("The submission deadline must be a valid future date.");
        }

        if (
            !Number.isFinite(timeLimit) ||
            timeLimit < 0 ||
            (timeLimit !== 0 && !Number.isInteger(timeLimit))
        ) {
            throw new Error("The time limit must be a positive whole number of minutes.");
        }

        const subject = getAcademicSubjects_().find(item =>
            String(item.id) === subjectID
        );

        if (!subject) {
            throw new Error("The selected learning area is not active.");
        }

        const offeringRegistrations = registrations.filter(registration =>
            registration.subjectID === subjectID &&
            registration.offeringID === offeringID
        );

        if (!offeringRegistrations.length) {
            throw new Error(
                "The selected class offering has no verified learner registrations."
            );
        }

        if (
            isTeacher &&
            !offeringRegistrations.some(teacherOwnsRegistration)
        ) {
            throw new Error(
                "You are not allocated to teach this learning area and class offering."
            );
        }

        const audience = Array.from(new Set(
            offeringRegistrations.map(item =>
                item.username.trim().toLowerCase()
            ).filter(Boolean)
        ));

        if (!audience.length) {
            throw new Error("No verified learners are available for this activity.");
        }

        const now = new Date();
        const taskID = Utilities.getUuid();

        sheet.appendRow([
            taskID,
            subjectID,
            subject.name,
            offeringID,
            taskType,
            title,
            instructions,
            JSON.stringify(audience),
            now,
            deadline,
            timeLimit || "",
            "PUBLISHED",
            session.username,
            now,
            now
        ]);

        return {
            success: true,
            message: "Learning activity published successfully.",
            task: {
                taskID: taskID,
                subjectID: subjectID,
                subjectName: subject.name,
                offeringID: offeringID,
                taskType: taskType,
                title: title,
                instructions: instructions,
                deadline: deadline.toISOString(),
                timeLimitMinutes: timeLimit,
                status: "PUBLISHED"
            }
        };

    } catch (error) {

        console.error(
            "Learning activity operation failed:",
            error
        );

        return {
            success: false,
            message: error.message ||
                "The learning activity operation could not be completed."
        };

    }
}