/************************************************
 * CONFIGURATION
 ************************************************/

const SPREADSHEET_ID = "1EHuGxKuwiqH6OPO48tHBI_37eCcsnfY71EaoKx0cFGo";

const USERS_SHEET = "USERS";
const AUDIT_SHEET = "AuditLogs";


/************************************************
 * CALENDAR CONFIGURATION
 ************************************************/

const SCHOOL_CALENDAR_SHEET = "SchoolCalendar";
const SCHOOL_EVENTS_SHEET = "SchoolEvents";

const CALENDAR_ROLES = {
    MANAGERS: ["ICT_ADMIN", "SCHOOL_ADMIN"],
    VIEWERS: ["TEACHER", "LEARNER", "PARENT"]
};

const CALENDAR_STATUS = {
    DRAFT: "DRAFT",
    PUBLISHED: "PUBLISHED",
    POSTPONED: "POSTPONED",
    CANCELLED: "CANCELLED"
};

const CALENDAR_AUDIENCE = {
    ALL: "ALL",
    TEACHERS: "TEACHERS",
    LEARNERS: "LEARNERS",
    PARENTS: "PARENTS",
    SCHOOL_ADMINS: "SCHOOL_ADMINS",
    ICT_ADMINS: "ICT_ADMINS",
    SELECTED: "SELECTED"
};


/************************************************
 * USER ROLES
 ************************************************/

const ROLES = {
    ICT_ADMIN: "ICT_ADMIN",
    SCHOOL_ADMIN: "SCHOOL_ADMIN",
    TEACHER: "TEACHER",
    LEARNER: "LEARNER",
    PARENT: "PARENT"
};


/************************************************
 * ACCOUNT STATUS
 ************************************************/

const ACCOUNT_STATUS = {
    ACTIVE: "Active",
    LOCKED: "Locked",
    DISABLED: "Disabled"
};


/************************************************
 * SECURITY CONFIGURATION
 ************************************************/

const SECURITY = {
    MIN_PASSWORD_LENGTH: 8,
    MAX_FAILED_ATTEMPTS: 5,
    PASSWORD_EXPIRE_DAYS: 90,
    SESSION_TIMEOUT_MINUTES: 30
};


/************************************************
 * VALID ROLES
 ************************************************/

const VALID_ROLES = Object.values(ROLES);