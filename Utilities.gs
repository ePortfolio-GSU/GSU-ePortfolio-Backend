/************************************************
 *  * UTILITIES
  ************************************************/

  function getUsersSheet() {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
      return ss.getSheetByName(USERS_SHEET);
      }

      function getAuditSheet() {
        const ss = SpreadsheetApp.openById(SPREADSHEET_ID);

          let sheet = ss.getSheetByName(AUDIT_SHEET);

            if (!sheet) {
                sheet = ss.insertSheet(AUDIT_SHEET);

                    sheet.appendRow([
                          "Timestamp",
                                "Username",
                                      "Role",
                                            "Action",
                                                  "Result",
                                                        "IPAddress",
                                                              "Device"
                                                                  ]);
                                                                    }

                                                                      return sheet;
                                                                      }

                                                                      function cleanInput(value) {

                                                                        if (value === null || value === undefined)
                                                                            return "";

                                                                              return String(value)
                                                                                  .trim()
                                                                                      .replace(/[<>]/g, "")
                                                                                          .replace(/\s+/g, " ");

                                                                                          }

                                                                                          function generateUserID() {
                                                                                            return Utilities.getUuid();
                                                                                            }

                                                                                            function getCurrentTimestamp() {
                                                                                              return new Date();
                                                                                              }

                                                                                              function generateTemporaryPassword() {

                                                                                                const chars =
                                                                                                    "ABCDEFGHJKLMNPQRSTUVWXYZabcdefghijkmnopqrstuvwxyz23456789!@#$%";

                                                                                                      let password = "";

                                                                                                        for (let i = 0; i < 12; i++) {

                                                                                                            password += chars.charAt(
                                                                                                                  Math.floor(Math.random() * chars.length)
                                                                                                                      );

                                                                                                                        }

                                                                                                                          return password;

                                                                                                                          }
                                                                                                                          function createUserSession(username,role) {
    const token=Utilities.getUuid()+Utilities.getUuid();

    CacheService.getScriptCache().put(
        "GSU_SESSION_"+token,
        JSON.stringify({
            username:username,
            role:role
        }),
        SECURITY.SESSION_TIMEOUT_MINUTES*60
    );

    logSessionCreated_(username,role);

    return token;
}


function getVerifiedSession(token) {
    if (!token) return null;

    const cache = CacheService.getScriptCache();
    const key = "GSU_SESSION_" + token;
    const stored = cache.get(key);

    if (!stored) return null;

    let session;

    try {
        session = JSON.parse(stored);
    } catch (error) {
        return null;
    }

    const data = getUsersSheet().getDataRange().getValues();

    for (let i = 1; i < data.length; i++) {
        const row = data[i];

        if (
            cleanInput(row[1]) === session.username &&
            cleanInput(row[3]) === session.role &&
            cleanInput(row[6]) === ACCOUNT_STATUS.ACTIVE
        ) {
            cache.put(
                key,
                stored,
                SECURITY.SESSION_TIMEOUT_MINUTES * 60
            );

            return session;
        }
    }

    cache.remove(key);
    return null;
}


function destroyUserSession(token) {
    if(!token) return;

    const cache = CacheService.getScriptCache();
    const key = "GSU_SESSION_" + token;
    const stored = cache.get(key);

    if (stored) {
        try {
            const session = JSON.parse(stored);

            logSessionTerminated_(
                session.username,
                session.role
            );

        } catch (error) {
            console.error(
                "SESSION TERMINATION CAPTURE ERROR: " +
                error.message
            );
        }
    }

    cache.remove(key);
}
/************************************************
 * SCHOOL CALENDAR SHEET
 ************************************************/

function getSchoolCalendarSheet() {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    let sheet = ss.getSheetByName(SCHOOL_CALENDAR_SHEET);

    if (!sheet) {
        sheet = ss.insertSheet(SCHOOL_CALENDAR_SHEET);

        sheet.appendRow([
            "RecordID",
            "RecordType",
            "TermID",
            "Title",
            "Category",
            "StartDate",
            "EndDate",
            "Venue",
            "Description",
            "Status",
            "CreatedBy",
            "UpdatedBy",
            "CreatedAt",
            "UpdatedAt"
        ]);
    }

    return sheet;
}


/************************************************
 * EVENTS AND ACTIVITIES SHEET
 ************************************************/

function getSchoolEventsSheet() {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    let sheet = ss.getSheetByName(SCHOOL_EVENTS_SHEET);

    // Create the sheet if it does not exist.
    if (!sheet) {
        sheet = ss.insertSheet(SCHOOL_EVENTS_SHEET);

        sheet.appendRow([
            "EventID",
            "TermID",
            "Title",
            "StartDateTime",
            "EndDateTime",
            "Venue",
            "Description",
            "AudienceType",
            "AudienceTargets",
            "Status",
            "CreatedBy",
            "UpdatedBy",
            "CreatedAt",
            "UpdatedAt"
        ]);

        return sheet;
    }

    // Initialise an existing but empty sheet.
    if (sheet.getLastRow() === 0) {
        sheet.appendRow([
            "EventID",
            "TermID",
            "Title",
            "StartDateTime",
            "EndDateTime",
            "Venue",
            "Description",
            "AudienceType",
            "AudienceTargets",
            "Status",
            "CreatedBy",
            "UpdatedBy",
            "CreatedAt",
            "UpdatedAt"
        ]);

        return sheet;
    }

    // Migrate an existing sheet without deleting event records.
    const headers = sheet
        .getRange(1, 1, 1, sheet.getLastColumn())
        .getValues()[0]
        .map(header => String(header).trim());

    if (!headers.includes("TermID")) {
        sheet.insertColumnAfter(1);
        sheet.getRange(1, 2).setValue("TermID");
    }

    return sheet;
}
/************************************************
 * GSU AEGIS
 * LIVE SESSION PRESENCE REGISTRY
 ************************************************/

const PRESENCE_CONFIG = {
    KEY_PREFIX: "GSU_PRESENCE_",
    EXPIRY_MS: 2 * 60 * 1000
};


/**
 * Creates a non-reversible identifier for a session token.
 */
function presenceSessionKey_(sessionToken) {
    const digest = Utilities.computeDigest(
        Utilities.DigestAlgorithm.SHA_256,
        String(sessionToken),
        Utilities.Charset.UTF_8
    );

    const hash = digest
        .map(byte => (byte + 256) % 256)
        .map(byte => byte.toString(16).padStart(2, "0"))
        .join("");

    return PRESENCE_CONFIG.KEY_PREFIX + hash;
}


/**
 * Records a heartbeat for a verified active session.
 */
function recordSessionPresence_(sessionToken) {

    if (!sessionToken) {
        return {
            success: false,
            message: "Session token is required."
        };
    }

    const session = getVerifiedSession(sessionToken);

    if (!session) {
        return {
            success: false,
            message: "Session is invalid or expired."
        };
    }

    const lock = LockService.getScriptLock();

    try {
        lock.waitLock(10000);

        const properties = PropertiesService.getScriptProperties();

        const presence = {
            username: session.username,
            role: session.role,
            lastSeen: Date.now()
        };

        properties.setProperty(
            presenceSessionKey_(sessionToken),
            JSON.stringify(presence)
        );

        return {
            success: true,
            lastSeen: presence.lastSeen
        };

    } catch (error) {
        console.error("Presence heartbeat error:", error);

        return {
            success: false,
            message: "Unable to update session presence."
        };

    } finally {
        if (lock.hasLock()) {
            lock.releaseLock();
        }
    }
}


/**
 * Removes one session from the presence registry.
 */
function removeSessionPresence_(sessionToken) {

    if (!sessionToken) return;

    const lock = LockService.getScriptLock();

    try {
        lock.waitLock(10000);

        PropertiesService.getScriptProperties()
            .deleteProperty(presenceSessionKey_(sessionToken));

    } catch (error) {
        console.error("Presence removal error:", error);

    } finally {
        if (lock.hasLock()) {
            lock.releaseLock();
        }
    }
}


/**
 * Returns usernames with at least one recent active session.
 * Expired presence records are removed automatically.
 */
function getOnlineUsernames_() {

    const lock = LockService.getScriptLock();

    try {
        lock.waitLock(10000);

        const properties = PropertiesService.getScriptProperties();
        const allProperties = properties.getProperties();

        const now = Date.now();
        const onlineUsers = new Set();

        Object.keys(allProperties).forEach(key => {

            if (!key.startsWith(PRESENCE_CONFIG.KEY_PREFIX)) {
                return;
            }

            let presence;

            try {
                presence = JSON.parse(allProperties[key]);
            } catch (error) {
                properties.deleteProperty(key);
                return;
            }

            const lastSeen = Number(presence.lastSeen);

            if (
                !presence.username ||
                !Number.isFinite(lastSeen) ||
                now - lastSeen > PRESENCE_CONFIG.EXPIRY_MS ||
                lastSeen > now
            ) {
                properties.deleteProperty(key);
                return;
            }

            onlineUsers.add(String(presence.username));
        });

        return onlineUsers;

    } catch (error) {
        console.error("Online-user lookup error:", error);
        return new Set();

    } finally {
        if (lock.hasLock()) {
            lock.releaseLock();
        }
    }
}