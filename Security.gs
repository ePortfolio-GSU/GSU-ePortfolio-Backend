/************************************************
 * GSU E-PORTFOLIO
 * SECURITY ENGINE
 * Version 2
 ************************************************/

const PASSWORD_HASH_VERSION_ = "GSU2";
const PASSWORD_HASH_ITERATIONS_ = 12000;


/**
 * USERNAME VALIDATION
 */
function validateUsername(username) {
    username = cleanInput(username);

    if (!username) {
        return {
            valid: false,
            message: "Username is required."
        };
    }

    if (username.length < 4 || username.length > 60) {
        return {
            valid: false,
            message: "Username must contain 4–60 characters."
        };
    }

    if (!/^[a-zA-Z0-9._-]+$/.test(username)) {
        return {
            valid: false,
            message: "Username contains unsupported characters."
        };
    }

    return {
        valid: true,
        message: "Username accepted."
    };
}


/**
 * PASSWORD VALIDATION
 */
function validatePassword(password) {
    if (typeof password !== "string") {
        return {
            valid: false,
            message: "Invalid password."
        };
    }

    if (password.length < SECURITY.MIN_PASSWORD_LENGTH) {
        return {
            valid: false,
            message: "Password must contain at least 8 characters."
        };
    }

    if (password.length > 128) {
        return {
            valid: false,
            message: "Password exceeds the permitted length."
        };
    }

    return {
        valid: true,
        message: "Password accepted."
    };
}


/**
 * SERVER-SIDE PASSWORD SECRET
 *
 * Stored in Script Properties.
 * Never expose this value to the frontend.
 */
function getPasswordPepper_() {
    const properties = PropertiesService.getScriptProperties();

    let pepper = properties.getProperty("GSU_PASSWORD_PEPPER");

    if (!pepper) {
        pepper = Utilities.getUuid() +
                 Utilities.getUuid() +
                 Utilities.getUuid();

        properties.setProperty(
            "GSU_PASSWORD_PEPPER",
            pepper
        );
    }

    return pepper;
}


/**
 * CONSTANT-TIME HEX COMPARISON
 */
function constantTimeEqual_(a, b) {
    a = String(a || "");
    b = String(b || "");

    let difference = a.length ^ b.length;
    const length = Math.max(a.length, b.length);

    for (let i = 0; i < length; i++) {
        difference |=
            (a.charCodeAt(i) || 0) ^
            (b.charCodeAt(i) || 0);
    }

    return difference === 0;
}


/**
 * HMAC-SHA256 HELPER
 */
function hmacSha256Hex_(value, key) {
    const signature = Utilities.computeHmacSha256Signature(
        value,
        key,
        Utilities.Charset.UTF_8
    );

    return signature.map(byte => {
        return (byte < 0 ? byte + 256 : byte)
            .toString(16)
            .padStart(2, "0");
    }).join("");
}


/**
 * VERSION 2 PASSWORD HASH
 *
 * Unique salt per password.
 * Server-side pepper.
 * Iterated HMAC-SHA256.
 */
function hashPassword(password) {
    const validation = validatePassword(password);

    if (!validation.valid) {
        throw new Error(validation.message);
    }

    const salt = Utilities.getUuid().replace(/-/g, "") +
                 Utilities.getUuid().replace(/-/g, "");

    const pepper = getPasswordPepper_();

    let derived = hmacSha256Hex_(
        salt + ":" + password,
        pepper
    );

    for (let i = 1; i < PASSWORD_HASH_ITERATIONS_; i++) {
        derived = hmacSha256Hex_(
            derived + ":" + salt + ":" + i,
            pepper
        );
    }

    return [
        PASSWORD_HASH_VERSION_,
        PASSWORD_HASH_ITERATIONS_,
        salt,
        derived
    ].join("$");
}


/**
 * LEGACY SHA-256 SUPPORT
 *
 * Existing users can still log in.
 * Successful legacy verification should be
 * upgraded after authentication.
 */
function verifyPassword(inputPassword, storedHash) {

    if (
        typeof inputPassword !== "string" ||
        !storedHash
    ) {
        return false;
    }

    const parts = String(storedHash).split("$");

    // GSU2 password verification
    if (
        parts.length === 4 &&
        parts[0] === PASSWORD_HASH_VERSION_
    ) {

        const iterations = Number(parts[1]);
        const salt = parts[2];
        const expected = parts[3];

        if (
            !Number.isInteger(iterations) ||
            iterations < 1 ||
            iterations > 20000 ||
            !/^[a-f0-9]{64}$/i.test(expected) ||
            !/^[a-f0-9]+$/i.test(salt)
        ) {
            return false;
        }

        // CRITICAL PERFORMANCE FIX:
        // Read the pepper ONCE, not 12,000 times.
        const pepper = getPasswordPepper_();

        let derived = hmacSha256Hex_(
            salt + ":" + inputPassword,
            pepper
        );

        for (let i = 1; i < iterations; i++) {

            derived = hmacSha256Hex_(
                derived + ":" + salt + ":" + i,
                pepper
            );
        }

        return constantTimeEqual_(
            derived,
            expected
        );
    }

    // Preserve legacy SHA-256 account compatibility.
    if (/^[a-f0-9]{64}$/i.test(String(storedHash))) {

        const digest = Utilities.computeDigest(
            Utilities.DigestAlgorithm.SHA_256,
            inputPassword,
            Utilities.Charset.UTF_8
        );

        const legacyHash = digest.map(byte => {

            return (byte < 0 ? byte + 256 : byte)
                .toString(16)
                .padStart(2, "0");

        }).join("");

        return constantTimeEqual_(
            legacyHash,
            storedHash
        );
    }

    return false;
}


/**
 * Identify legacy hashes for migration after
 * successful authentication.
 */
function isLegacyPasswordHash_(storedHash) {
    return /^[a-f0-9]{64}$/i.test(String(storedHash || ""));
}


/**
 * ACCOUNT LOCKOUT CHECK
 */
function accountLocked(attempts) {
    return Number(attempts) >= SECURITY.MAX_FAILED_ATTEMPTS;
}