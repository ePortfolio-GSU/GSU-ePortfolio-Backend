/************************************************
 * GSU EMBAKASI ACADEMY
 * SECURE SCHOOL CALENDAR & EVENTS BACKEND
 ************************************************/


/************************************************
 * SESSION AND PERMISSION VALIDATION
 ************************************************/

function validateCalendarSession_(token) {
    const session = getVerifiedSession(token);

    if (!session) {
        return {
            success: false,
            message: "Unable to verify your session. Please refresh the page and try again."
        };
    }

    return {
        success: true,
        session: session
    };
}


function isCalendarManager_(role) {
    return CALENDAR_ROLES.MANAGERS.includes(role);
}


function requireCalendarManager_(session) {
    return isCalendarManager_(session.role);
}


/************************************************
 * GENERAL HELPERS
 ************************************************/

function calendarDate_(value) {
    const date = new Date(value);

    if (isNaN(date.getTime())) {
        return null;
    }

    return date;
}


function calendarStatusValid_(status) {
    return Object.values(CALENDAR_STATUS).includes(status);
}


function calendarAudit_(session, action, result) {
    writeAuditLog(
        session.username,
        session.role,
        action,
        result,
        "",
        "Calendar Service"
    );
}


function calendarRecordObject_(row) {
    return {
        recordId: row[0],
        recordType: row[1],
        termId: row[2],
        title: row[3],
        category: row[4],
        startDate: row[5],
        endDate: row[6],
        venue: row[7],
        description: row[8],
        status: row[9],
        createdBy: row[10],
        updatedBy: row[11],
        createdAt: row[12],
        updatedAt: row[13]
    };
}


function schoolEventObject_(row) {
    let targets = [];

    try {
        targets = row[8] ? JSON.parse(row[8]) : [];
    } catch (error) {
        targets = [];
    }

    return {
        eventId: row[0],
        termId: row[1],
        title: row[2],
        startDateTime: row[3],
        endDateTime: row[4],
        venue: row[5],
        description: row[6],
        audienceType: row[7],
        audienceTargets: targets,
        status: row[9],
        createdBy: row[10],
        updatedBy: row[11],
        createdAt: row[12],
        updatedAt: row[13]
    };
}
function validateEventAudienceTargets_(targets) {
    if (!Array.isArray(targets)) {
        return {
            success: false,
            message: "Invalid audience targets."
        };
    }

    const validRoles = Object.values(ROLES);
    const users = getUsersSheet().getDataRange().getValues();
    const normalizedTargets = [
        ...new Set(targets.map(value => cleanInput(value)).filter(Boolean))
    ];

    if (normalizedTargets.length === 0) {
        return {
            success: false,
            message: "Select at least one user or role."
        };
    }

    for (const target of normalizedTargets) {
        if (validRoles.includes(target)) continue;

        const activeUser = users.slice(1).some(row =>
            cleanInput(row[1]) === target &&
            cleanInput(row[6]) === ACCOUNT_STATUS.ACTIVE
        );

        if (!activeUser) {
            return {
                success: false,
                message: "Invalid or inactive audience target: " + target
            };
        }
    }

    return {
        success: true,
        targets: normalizedTargets
    };
}

/************************************************
 * EVENT AUDIENCE FILTERING
 ************************************************/

function canViewSchoolEvent_(event, session) {
    if (isCalendarManager_(session.role)) {
        return true;
    }

    if (
        ![
            CALENDAR_STATUS.PUBLISHED,
            CALENDAR_STATUS.POSTPONED,
            CALENDAR_STATUS.CANCELLED
        ].includes(event.status)
    ) {
        return false;
    }

    const audience = event.audienceType;

    if (audience === CALENDAR_AUDIENCE.ALL) return true;

    if (
        audience === CALENDAR_AUDIENCE.TEACHERS &&
        session.role === ROLES.TEACHER
    ) return true;

    if (
        audience === CALENDAR_AUDIENCE.LEARNERS &&
        session.role === ROLES.LEARNER
    ) return true;

    if (
        audience === CALENDAR_AUDIENCE.PARENTS &&
        session.role === ROLES.PARENT
    ) return true;

    if (
        audience === CALENDAR_AUDIENCE.SCHOOL_ADMINS &&
        session.role === ROLES.SCHOOL_ADMIN
    ) return true;

    if (
        audience === CALENDAR_AUDIENCE.ICT_ADMINS &&
        session.role === ROLES.ICT_ADMIN
    ) return true;

    if (audience === CALENDAR_AUDIENCE.SELECTED) {
        return event.audienceTargets.includes(session.role) ||
               event.audienceTargets.includes(session.username);
    }

    return false;
}
function getCurrentAcademicTerm_(records) {
    const timeZone = "Africa/Nairobi";

    const today = Utilities.formatDate(
        new Date(),
        timeZone,
        "yyyy-MM-dd"
    );

    const terms = records
        .slice(1)
        .map(calendarRecordObject_)
        .filter(record =>
            String(record.recordType || "")
                .trim()
                .toUpperCase() === "TERM" &&
            String(record.status || "")
                .trim()
                .toUpperCase() === CALENDAR_STATUS.PUBLISHED
        )
        .map(record => {
            const start = calendarDate_(record.startDate);
            const end = calendarDate_(record.endDate);

            if (!start || !end) return null;

            return {
                record: record,
                startDate: Utilities.formatDate(
                    start,
                    timeZone,
                    "yyyy-MM-dd"
                ),
                endDate: Utilities.formatDate(
                    end,
                    timeZone,
                    "yyyy-MM-dd"
                )
            };
        })
        .filter(Boolean)
        .filter(term =>
            term.startDate <= today &&
            today <= term.endDate
        )
        .sort((a, b) =>
            b.startDate.localeCompare(a.startDate)
        );

    return terms.length
        ? terms[0].record
        : null;
}


/************************************************
 * GET CURRENT ACADEMIC PERIOD
 *
 * Recognises:
 * TERM records
 * EVENT records categorised as Holiday
 ************************************************/

function getCurrentAcademicPeriod_(records) {
    const timeZone = "Africa/Nairobi";

    const today = Utilities.formatDate(
        new Date(),
        timeZone,
        "yyyy-MM-dd"
    );

    const periods = records
        .slice(1)
        .map(calendarRecordObject_)
        .filter(record => {
            const type = String(record.recordType || "")
                .trim()
                .toUpperCase();

            const category = String(record.category || "")
                .trim()
                .toUpperCase();

            const status = String(record.status || "")
                .trim()
                .toUpperCase();

            return (
                status === CALENDAR_STATUS.PUBLISHED &&
                (
                    type === "TERM" ||
                    (type === "EVENT" && category === "HOLIDAY")
                )
            );
        })
        .map(record => {
            const start = calendarDate_(record.startDate);
            const end = calendarDate_(record.endDate);

            if (!start || !end) return null;

            return {
                recordId: record.recordId,
                termId: record.termId,
                title: record.title,
                category: record.category,
                periodType:
                    String(record.recordType).toUpperCase() === "TERM"
                        ? "TERM"
                        : "HOLIDAY",
                startDate: record.startDate,
                endDate: record.endDate,
                comparisonStart: Utilities.formatDate(
                    start,
                    timeZone,
                    "yyyy-MM-dd"
                ),
                comparisonEnd: Utilities.formatDate(
                    end,
                    timeZone,
                    "yyyy-MM-dd"
                )
            };
        })
        .filter(Boolean)
        .filter(period =>
            period.comparisonStart <= today &&
            today <= period.comparisonEnd
        )
        .sort((a, b) =>
            b.comparisonStart.localeCompare(a.comparisonStart)
        );

    if (!periods.length) return null;

    const current = periods[0];

    return {
        recordId: current.recordId,
        termId: current.termId,
        title: current.title,
        category: current.category,
        periodType: current.periodType,
        startDate: current.startDate,
        endDate: current.endDate
    };
}

/************************************************
 * LOAD BOTH CALENDARS
 ************************************************/

function getCalendarData(request) {
    const validation = validateCalendarSession_(request.sessionToken);

    if (!validation.success) return validation;

    const session = validation.session;
    const manager = requireCalendarManager_(session);

    const calendarSheet = getSchoolCalendarSheet();
    const eventsSheet = getSchoolEventsSheet();

    const calendarRows = calendarSheet.getDataRange().getValues();
    const eventRows = eventsSheet.getDataRange().getValues();

    const currentTerm = getCurrentAcademicTerm_(calendarRows);

    const schoolRecords = calendarRows.slice(1)
        .filter(row => row[0])
        .map(calendarRecordObject_)
        .filter(record =>
            manager ||
            record.status === CALENDAR_STATUS.PUBLISHED ||
            record.status === CALENDAR_STATUS.POSTPONED ||
            record.status === CALENDAR_STATUS.CANCELLED
        );

    const schoolEvents = eventRows.slice(1)
        .filter(row => row[0])
        .map(schoolEventObject_)
        .filter(event => canViewSchoolEvent_(event, session));

    return {
        success: true,
        role: session.role,
        canManage: manager,
        currentTerm: currentTerm,
        currentAcademicPeriod: getCurrentAcademicPeriod_(calendarRows),
        schoolCalendar: schoolRecords,
        eventsActivities: schoolEvents
    };
}
/************************************************
 * SAVE SCHOOL CALENDAR RECORD
 *
 * RecordType:
 * TERM or EVENT
 ************************************************/

function saveSchoolCalendarRecord(request) {
    const validation = validateCalendarSession_(request.sessionToken);

    if (!validation.success) return validation;

    const session = validation.session;

    if (!requireCalendarManager_(session)) {
        return {
            success: false,
            message: "You are not authorised to manage the School Calendar."
        };
    }

    const record = request.record || {};

    const recordType = cleanInput(record.recordType).toUpperCase();
    const title = cleanInput(record.title);
    const category = cleanInput(record.category);
    const venue = cleanInput(record.venue);
    const description = cleanInput(record.description);
    const termId = cleanInput(record.termId);
    const status = cleanInput(record.status || CALENDAR_STATUS.PUBLISHED);

    const startDate = calendarDate_(record.startDate);
    const endDate = calendarDate_(record.endDate);

    if (!["TERM", "EVENT"].includes(recordType)) {
        return { success: false, message: "Invalid calendar record type." };
    }

    if (!title || !startDate || !endDate || endDate < startDate) {
        return {
            success: false,
            message: "Enter a valid title, start date and end date."
        };
    }

    if (!calendarStatusValid_(status)) {
        return { success: false, message: "Invalid calendar status." };
    }

    if (recordType === "EVENT" && !termId) {
        return {
            success: false,
            message: "Select the academic term for this calendar event."
        };
    }

    const sheet = getSchoolCalendarSheet();
    const data = sheet.getDataRange().getValues();

    const recordId = cleanInput(record.recordId) || Utilities.getUuid();
    const now = new Date();

    let rowNumber = -1;
    let createdAt = now;
    let createdBy = session.username;

    for (let i = 1; i < data.length; i++) {
        if (String(data[i][0]) === recordId) {
            rowNumber = i + 1;
            createdAt = data[i][12];
            createdBy = data[i][10];
            break;
        }
    }

    const row = [
        recordId,
        recordType,
        termId,
        title,
        category,
        startDate,
        endDate,
        venue,
        description,
        status,
        createdBy,
        session.username,
        createdAt,
        now
    ];

    if (rowNumber === -1) {
        sheet.appendRow(row);
    } else {
        sheet.getRange(rowNumber, 1, 1, row.length).setValues([row]);
    }

    calendarAudit_(
        session,
        rowNumber === -1 ? "SCHOOL_CALENDAR_CREATED" : "SCHOOL_CALENDAR_UPDATED",
        "SUCCESS"
    );

    return {
        success: true,
        message: "School Calendar record saved.",
        recordId: recordId
    };
}


/************************************************
 * SAVE EVENT OR ACTIVITY
 ************************************************/

function saveSchoolEvent(request) {
    const validation = validateCalendarSession_(request.sessionToken);

    if (!validation.success) return validation;

    const session = validation.session;

    if (!requireCalendarManager_(session)) {
        return {
            success: false,
            message: "You are not authorised to manage school events."
        };
    }

    const event = request.event || {};

    const title = cleanInput(event.title);
    const termId = cleanInput(event.termId);
    const venue = cleanInput(event.venue);
    const description = cleanInput(event.description);
    const audienceType = cleanInput(event.audienceType).toUpperCase();
    const status = cleanInput(event.status || CALENDAR_STATUS.DRAFT);

    const startDate = calendarDate_(event.startDateTime);
    const endDate = calendarDate_(event.endDateTime);

    if (!title || !venue || !description || !startDate || !endDate ||
        endDate <= startDate) {
        return {
            success: false,
            message: "Enter the title, valid start and end times, venue and description."
        };
    }

    if (!Object.values(CALENDAR_AUDIENCE).includes(audienceType)) {
        return { success: false, message: "Invalid event audience." };
    }

    if (!calendarStatusValid_(status)) {
        return { success: false, message: "Invalid event status." };
    }

    let targets = [];

if (audienceType === CALENDAR_AUDIENCE.SELECTED) {
    const audienceValidation = validateEventAudienceTargets_(
        event.audienceTargets
    );

    if (!audienceValidation.success) {
        return audienceValidation;
    }

    targets = audienceValidation.targets;
}
if (!termId) {
    return {
        success: false,
        message: "Select the academic term for this event."
    };
}

const termRows = getSchoolCalendarSheet().getDataRange().getValues();

const validTerm = termRows.slice(1).some(row =>
    cleanInput(row[2]) === termId &&
    cleanInput(row[1]).toUpperCase() === "TERM"
);

if (!validTerm) {
    return {
        success: false,
        message: "The selected academic term does not exist."
    };
}
    const sheet = getSchoolEventsSheet();
    const data = sheet.getDataRange().getValues();

    const eventId = cleanInput(event.eventId) || Utilities.getUuid();
    const now = new Date();

    let rowNumber = -1;
    let createdAt = now;
    let createdBy = session.username;

    for (let i = 1; i < data.length; i++) {
        if (String(data[i][0]) === eventId) {
            rowNumber = i + 1;
            createdAt = data[i][12];
createdBy = data[i][10];
            break;
        }
    }

    const row = [
    eventId,
    termId,
    title,
    startDate,
    endDate,
    venue,
    description,
    audienceType,
    JSON.stringify(targets),
    status,
    createdBy,
    session.username,
    createdAt,
    now
];

    if (rowNumber === -1) {
        sheet.appendRow(row);
    } else {
        sheet.getRange(rowNumber, 1, 1, row.length).setValues([row]);
    }

    calendarAudit_(
        session,
        rowNumber === -1 ? "SCHOOL_EVENT_CREATED" : "SCHOOL_EVENT_UPDATED",
        "SUCCESS"
    );

    return {
        success: true,
        message: "Event or activity saved.",
        eventId: eventId
    };
}


/************************************************
 * DELETE SCHOOL CALENDAR RECORD
 ************************************************/

function deleteSchoolCalendarRecord(request) {
    const validation = validateCalendarSession_(request.sessionToken);

    if (!validation.success) return validation;

    const session = validation.session;

    if (!requireCalendarManager_(session)) {
        return { success: false, message: "Permission denied." };
    }

    const recordId = cleanInput(request.recordId);
    const sheet = getSchoolCalendarSheet();
    const data = sheet.getDataRange().getValues();

    for (let i = 1; i < data.length; i++) {
        if (String(data[i][0]) === recordId) {
            sheet.deleteRow(i + 1);
            calendarAudit_(session, "SCHOOL_CALENDAR_DELETED", "SUCCESS");

            return { success: true, message: "Calendar record deleted." };
        }
    }

    return { success: false, message: "Calendar record not found." };
}


/************************************************
 * DELETE SCHOOL EVENT
 ************************************************/

function deleteSchoolEvent(request) {
    const validation = validateCalendarSession_(request.sessionToken);

    if (!validation.success) return validation;

    const session = validation.session;

    if (!requireCalendarManager_(session)) {
        return { success: false, message: "Permission denied." };
    }

    const eventId = cleanInput(request.eventId);
    const sheet = getSchoolEventsSheet();
    const data = sheet.getDataRange().getValues();

    for (let i = 1; i < data.length; i++) {
        if (String(data[i][0]) === eventId) {
            sheet.deleteRow(i + 1);
            calendarAudit_(session, "SCHOOL_EVENT_DELETED", "SUCCESS");

            return { success: true, message: "Event deleted." };
        }
    }

    return { success: false, message: "Event not found." };
}