const express = require('express');
const session = require('express-session');
const mysql = require('mysql2');
const fs = require('fs');
const path = require('path');
const cors = require('cors');
const os = require('os');
const crypto = require('crypto');
const ExcelJS = require('exceljs');

const app = express();
const PORT = process.env.PORT || 3000;
const ADMIN_USER = process.env.ADMIN_USER || 'admin@chronosync.gist';
const ADMIN_PASS = process.env.ADMIN_PASS || 'ChronoSync@2026';
const DEFAULT_PHOTO = 'https://via.placeholder.com/150';

app.set('trust proxy', 1);

app.use(cors());
app.use(express.json({ limit: '5mb' }));
app.use(express.urlencoded({ extended: true, limit: '5mb' }));
app.use(session({
    secret: process.env.SESSION_SECRET || 'gist_chronosync_secret_key',
    resave: false,
    saveUninitialized: false,
    cookie: {
        maxAge: 8 * 60 * 60 * 1000,
        secure: process.env.NODE_ENV === 'production',
        sameSite: process.env.NODE_ENV === 'production' ? 'none' : 'lax'
    }
}));

const dbConfig = {
    host: process.env.DB_HOST || 'localhost',
    port: Number(process.env.DB_PORT || 3306),
    user: process.env.DB_USER || 'root',
    password: process.env.DB_PASSWORD || '',
    database: process.env.DB_NAME || 'chronosync_db',
    waitForConnections: true,
    connectionLimit: 10,
    queueLimit: 0,
    dateStrings: true
};

if (process.env.DB_SSL === 'true') {
    dbConfig.ssl = { rejectUnauthorized: false };
}

const db = mysql.createPool(dbConfig);

// ChronoSync stores operational state in MySQL. The old in-memory notification
// queue is intentionally removed so notifications survive restarts and devices.
const dbPromise = db.promise();

function getPhilippineDateTime() {
    const parts = new Intl.DateTimeFormat('en-CA', {
        timeZone: 'Asia/Manila',
        year: 'numeric', month: '2-digit', day: '2-digit',
        hour: '2-digit', minute: '2-digit', second: '2-digit',
        hourCycle: 'h23'
    }).formatToParts(new Date()).reduce((acc, part) => {
        if (part.type !== 'literal') acc[part.type] = part.value;
        return acc;
    }, {});
    const date = `${parts.year}-${parts.month}-${parts.day}`;
    const time = `${parts.hour}:${parts.minute}:${parts.second}`;
    return { sql: `${date} ${time}`, date, time, iso: `${date}T${time}+08:00` };
}

function formatNotification(row) {
    const createdAt = String(row.created_at || '');
    const date = createdAt.slice(0, 10);
    const time24 = createdAt.slice(11, 19);
    return {
        id: row.notification_key,
        title: row.title || '',
        message: row.message || '',
        // Keep the legacy `time` field while providing a full PH timestamp.
        time: time24.slice(0, 5),
        date,
        createdAt: date && time24 ? `${date}T${time24}+08:00` : createdAt,
        isTrashed: Boolean(row.is_trashed),
        trashedAt: row.trashed_at || null
    };
}

function makeNotificationKey() {
    return `NTF-${Date.now()}-${crypto.randomBytes(4).toString('hex')}`;
}

async function hasColumn(connection, tableName, columnName) {
    const [rows] = await connection.query(`SHOW COLUMNS FROM \`${tableName}\` LIKE ?`, [columnName]);
    return rows.length > 0;
}

async function ensureColumn(connection, tableName, columnName, definition) {
    if (!(await hasColumn(connection, tableName, columnName))) {
        await connection.query(`ALTER TABLE \`${tableName}\` ADD COLUMN \`${columnName}\` ${definition}`);
    }
}

async function initExtraTables() {
    const connection = await dbPromise.getConnection();
    try {
        await connection.query(`
            CREATE TABLE IF NOT EXISTS teacher_logs (
                id INT AUTO_INCREMENT PRIMARY KEY,
                log_key VARCHAR(120) UNIQUE,
                teacher_id VARCHAR(50),
                teacher_name VARCHAR(120),
                room VARCHAR(100),
                subject VARCHAR(120),
                start_time VARCHAR(30),
                end_time VARCHAR(30) DEFAULT '',
                log_date VARCHAR(20),
                created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
            )
        `);

        // Add timestamp columns without deleting or rewriting existing teacher history.
        await ensureColumn(connection, 'teacher_logs', 'start_timestamp', 'BIGINT NULL');
        await ensureColumn(connection, 'teacher_logs', 'end_timestamp', 'BIGINT NULL');
        await ensureColumn(connection, 'teacher_logs', 'scheduled_end_timestamp', 'BIGINT NULL');
        await ensureColumn(connection, 'teacher_logs', 'scheduled_end_time', "VARCHAR(30) NOT NULL DEFAULT ''");
        await ensureColumn(connection, 'teacher_logs', 'updated_at_ms', 'BIGINT NULL');

        await connection.query(`
            CREATE TABLE IF NOT EXISTS master_students (
                id INT AUTO_INCREMENT PRIMARY KEY,
                student_id VARCHAR(60) UNIQUE,
                full_name VARCHAR(140),
                prog VARCHAR(20),
                course VARCHAR(100),
                sec VARCHAR(40),
                email VARCHAR(140),
                registered TINYINT(1) DEFAULT 0,
                notified_at VARCHAR(30) DEFAULT '',
                record_date VARCHAR(20),
                approval_status VARCHAR(20) NOT NULL DEFAULT 'NOT_REGISTERED',
                deleted_at DATETIME(3) NULL,
                updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP
            )
        `);

        await connection.query(`
            CREATE TABLE IF NOT EXISTS daily_archives (
                archive_date VARCHAR(20) PRIMARY KEY,
                payload_json LONGTEXT,
                saved_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP
            )
        `);

        await connection.query(`
            CREATE TABLE IF NOT EXISTS admin_notifications (
                id BIGINT AUTO_INCREMENT PRIMARY KEY,
                notification_key VARCHAR(100) NOT NULL UNIQUE,
                title VARCHAR(180) NOT NULL,
                message TEXT NOT NULL,
                created_at DATETIME(3) NOT NULL,
                is_trashed TINYINT(1) NOT NULL DEFAULT 0,
                trashed_at DATETIME(3) NULL,
                INDEX idx_notifications_trash_created (is_trashed, created_at)
            )
        `);

        // Additive migrations preserve the existing members/master_students data.
        // Existing members are treated as awaiting admin review, never auto-verified.
        await ensureColumn(connection, 'members', 'approval_status', "VARCHAR(20) NOT NULL DEFAULT 'PENDING'");
        await ensureColumn(connection, 'members', 'deleted_at', 'DATETIME(3) NULL');
        await ensureColumn(connection, 'members', 'subjects', 'TEXT NULL');
        // Keep full teacher subject schedules (subject + section + room) separately.
        await ensureColumn(connection, 'members', 'teacher_subjects', 'LONGTEXT NULL');
        await ensureColumn(connection, 'master_students', 'approval_status', "VARCHAR(20) NOT NULL DEFAULT 'NOT_REGISTERED'");
        await ensureColumn(connection, 'master_students', 'deleted_at', 'DATETIME(3) NULL');

        // Backfill older roster rows. `registered` continues to mean that an
        // actual registration exists; it is no longer used as approval status.
        await connection.query(`
            UPDATE master_students
            SET approval_status = CASE WHEN registered = 1 THEN 'PENDING' ELSE 'NOT_REGISTERED' END
            WHERE approval_status IS NULL OR approval_status = ''
               OR (approval_status = 'NOT_REGISTERED' AND registered = 1)
        `);
        await connection.query(`
            UPDATE members SET approval_status = 'PENDING'
            WHERE approval_status IS NULL OR approval_status = ''
        `);
        console.log('ÃƒÂ¢Ã…â€œÃ¢â‚¬Â¦ ChronoSync database tables and approval/notification migrations are ready.');
    } finally {
        connection.release();
    }
}

function getLocalIP() {
    const interfaces = os.networkInterfaces();
    for (const name of Object.keys(interfaces)) {
        for (const iface of interfaces[name]) {
            if (iface.family === 'IPv4' && !iface.internal) return iface.address;
        }
    }
    return 'localhost';
}

function requireAuth(req, res, next) {
    if (req.session && req.session.authenticated) return next();
    return res.status(401).json({ success: false, error: 'Unauthorized. Please log in first.' });
}

app.get('/', (req, res) => {
    const candidates = [
        path.join(__dirname, 'public', 'homepage.html'),
        path.join(__dirname, 'public', 'index.html'),
        path.join(__dirname, 'public', 'register.html')
    ];
    const target = candidates.find((f) => fs.existsSync(f)) || candidates[0];
    res.sendFile(target);
});

app.get('/admin', (req, res) => {
    const candidateFiles = [
        path.join(__dirname, 'public', 'chronosync-admin_3.html'),
        path.join(__dirname, 'public', 'chronosync-admin.html')
    ];
    const target = candidateFiles.find((f) => fs.existsSync(f)) || candidateFiles[1];
    res.sendFile(target);
});

// Default view returns active notifications. Use ?view=trash for the Trash Bin
// or ?view=all to retrieve both groups.
app.get('/api/notifications', async (req, res) => {
    try {
        const view = String(req.query.view || 'active').toLowerCase();
        let where = 'WHERE is_trashed = 0';
        if (view === 'trash' || view === 'trashed') where = 'WHERE is_trashed = 1';
        if (view === 'all') where = '';
        const [rows] = await dbPromise.query(
            `SELECT notification_key, title, message, created_at, is_trashed, trashed_at
             FROM admin_notifications ${where} ORDER BY created_at DESC, id DESC LIMIT 500`
        );
        return res.json({ success: true, notifications: rows.map(formatNotification) });
    } catch (err) {
        console.error('Error loading notifications:', err);
        return res.status(500).json({ success: false, error: 'Error loading notifications.' });
    }
});

// Move a notification to the persistent Trash Bin (not a hard delete).
app.post('/api/notifications/:notificationId/trash', requireAuth, async (req, res) => {
    try {
        const stamp = getPhilippineDateTime().sql;
        const [result] = await dbPromise.query(
            'UPDATE admin_notifications SET is_trashed = 1, trashed_at = ? WHERE notification_key = ?',
            [stamp, req.params.notificationId]
        );
        if (!result.affectedRows) return res.status(404).json({ success: false, error: 'Notification not found.' });
        return res.json({ success: true, message: 'Notification moved to Trash Bin.' });
    } catch (err) {
        console.error('Error moving notification to trash:', err);
        return res.status(500).json({ success: false, error: 'Could not move notification to Trash Bin.' });
    }
});

// Compatibility alias: DELETE also moves a notification to Trash Bin.
app.delete('/api/notifications/:notificationId', requireAuth, async (req, res) => {
    try {
        const stamp = getPhilippineDateTime().sql;
        const [result] = await dbPromise.query(
            'UPDATE admin_notifications SET is_trashed = 1, trashed_at = ? WHERE notification_key = ?',
            [stamp, req.params.notificationId]
        );
        if (!result.affectedRows) return res.status(404).json({ success: false, error: 'Notification not found.' });
        return res.json({ success: true, message: 'Notification moved to Trash Bin.' });
    } catch (err) {
        console.error('Error moving notification to trash:', err);
        return res.status(500).json({ success: false, error: 'Could not move notification to Trash Bin.' });
    }
});

app.post('/api/notifications/:notificationId/restore', requireAuth, async (req, res) => {
    try {
        const [result] = await dbPromise.query(
            'UPDATE admin_notifications SET is_trashed = 0, trashed_at = NULL WHERE notification_key = ?',
            [req.params.notificationId]
        );
        if (!result.affectedRows) return res.status(404).json({ success: false, error: 'Notification not found.' });
        return res.json({ success: true, message: 'Notification restored.' });
    } catch (err) {
        console.error('Error restoring notification:', err);
        return res.status(500).json({ success: false, error: 'Could not restore notification.' });
    }
});

// Optional permanent removal from the notification Trash Bin.
app.delete('/api/notifications/:notificationId/permanent', requireAuth, async (req, res) => {
    try {
        const [result] = await dbPromise.query(
            'DELETE FROM admin_notifications WHERE notification_key = ? AND is_trashed = 1',
            [req.params.notificationId]
        );
        if (!result.affectedRows) return res.status(404).json({ success: false, error: 'Trashed notification not found.' });
        return res.json({ success: true, message: 'Notification permanently deleted.' });
    } catch (err) {
        console.error('Error permanently deleting notification:', err);
        return res.status(500).json({ success: false, error: 'Could not permanently delete notification.' });
    }
});

app.post('/api/login', (req, res) => {
    const { username, password } = req.body;
    if (username === ADMIN_USER && password === ADMIN_PASS) {
        req.session.authenticated = true;
        req.session.user = username;
        return res.json({ success: true, message: 'Login successful' });
    }
    return res.status(401).json({ success: false, error: 'Invalid username or password.' });
});

app.post('/api/logout', (req, res) => {
    if (!req.session) {
        return res.json({ success: true, message: 'Logged out.' });
    }
    req.session.destroy((err) => {
        if (err) {
            console.error('Error destroying session:', err);
            return res.status(500).json({ success: false, error: 'Failed to clear session.' });
        }
        res.clearCookie('connect.sid');
        return res.json({ success: true, message: 'Session cleared.' });
    });
});

app.get('/api/status', (req, res) => {
    res.json({
        authenticated: !!(req.session && req.session.authenticated),
        user: req.session ? req.session.user : null,
        networkUrl: `http://${getLocalIP()}:${PORT}`
    });
});

function parseTeacherSubjectsValue(rawValue) {
    if (Array.isArray(rawValue)) {
        return rawValue.filter(item => item && typeof item === 'object').map(item => ({
            subject: String(item.subject || item.code || item.name || item.title || '').trim(),
            section: String(item.section || item.classSection || item.grade || '').trim(),
            room: String(item.room || item.location || 'TBA').trim() || 'TBA'
        })).filter(item => item.subject);
    }
    if (typeof rawValue !== 'string' || !rawValue.trim()) return [];
    try {
        const parsed = JSON.parse(rawValue);
        return Array.isArray(parsed) ? parseTeacherSubjectsValue(parsed) : [];
    } catch (_) {
        return [];
    }
}

function parseSubjectsValue(rawValue) {
    if (Array.isArray(rawValue)) {
        return rawValue.map((s) => String(s || '').trim()).filter(Boolean);
    }
    if (typeof rawValue === 'string') {
        const trimmed = rawValue.trim();
        if (!trimmed) return [];
        if (trimmed.startsWith('[')) {
            try {
                const parsed = JSON.parse(trimmed);
                if (Array.isArray(parsed)) {
                    return parsed.map((s) => String(s || '').trim()).filter(Boolean);
                }
            } catch (_) {}
        }
        return trimmed.split(',').map((s) => s.trim()).filter(Boolean);
    }
    return [];
}

app.get('/api/members', (req, res) => {
    const includeDeleted = String(req.query.includeDeleted || '').toLowerCase() === 'true';
    const query = `SELECT * FROM members ${includeDeleted ? '' : 'WHERE deleted_at IS NULL'} ORDER BY id DESC`;
    db.query(query, (err, results) => {
        if (err) {
            console.error('Error fetching members:', err);
            return res.status(500).json({ success: false, error: 'Error loading members.' });
        }
        const members = results.map(r => {
            const parsedSubjects = parseSubjectsValue(r.subjects);
            const parsedTeacherSubjects = parseTeacherSubjectsValue(r.teacher_subjects);
            return {
                MemberID: r.member_id || '',
                FullName: r.full_name || '',
                Role: r.role || 'Student',
                DepartmentOrCourse: r.department_or_course || '',
                Email: r.email || '',
                GuardianName: r.guardian_name || '',
                GuardianContact: r.guardian_contact || '',
                Photo: r.photo || DEFAULT_PHOTO,
                Subjects: parsedSubjects,
                subjects: parsedSubjects,
                TeacherSubjects: parsedTeacherSubjects,
                teacherSubjects: parsedTeacherSubjects,
                Subject: parsedSubjects.join(', '),
                subject: parsedSubjects.join(', '),
                CreatedAt: r.created_at || '',
                ApprovalStatus: r.approval_status || 'PENDING',
                DeletedAt: r.deleted_at || null
            };
        });
        res.json({ success: true, members });
    });
});


app.get('/api/id-cards', requireAuth, async (req, res) => {
    try {
        const [rows] = await dbPromise.query(`
            SELECT member_id, full_name, role, department_or_course, guardian_name, guardian_contact, subjects, photo, approval_status
            FROM members
            WHERE deleted_at IS NULL AND approval_status = 'VERIFIED'
            ORDER BY full_name ASC
        `);
        return res.json({
            success: true,
            members: rows.map(row => ({
                memberId: row.member_id || '',
                fullName: row.full_name || '',
                role: row.role || 'Student',
                departmentOrCourse: row.department_or_course || '',
                guardianName: row.guardian_name || '',
                guardianContact: row.guardian_contact || '',
                subjects: (() => { try { return Array.isArray(row.subjects) ? row.subjects : JSON.parse(row.subjects || '[]'); } catch (_) { return []; } })(),
                photo: row.photo || DEFAULT_PHOTO,
                approvalStatus: row.approval_status
            }))
        });
    } catch (err) {
        console.error('Error loading approved ID cards:', err);
        return res.status(500).json({ success: false, error: 'Could not load approved ID cards.' });
    }
});

async function setStudentApproval(studentId, newStatus) {
    const connection = await dbPromise.getConnection();
    try {
        await connection.beginTransaction();
        const [memberRows] = await connection.query(
            'SELECT member_id, approval_status, deleted_at FROM members WHERE member_id = ? FOR UPDATE',
            [studentId]
        );
        const [rosterRows] = await connection.query(
            'SELECT student_id, approval_status, registered, deleted_at FROM master_students WHERE student_id = ? FOR UPDATE',
            [studentId]
        );
        if (!memberRows.length && !rosterRows.length) {
            await connection.rollback();
            return { notFound: true };
        }
        const isDeleted = memberRows.some(r => r.deleted_at || r.approval_status === 'DELETED') ||
            rosterRows.some(r => r.deleted_at || r.approval_status === 'DELETED');
        if (isDeleted) {
            await connection.rollback();
            return { deleted: true };
        }
        if (!memberRows.length && rosterRows.length &&
            !['PENDING', 'VERIFIED'].includes(rosterRows[0].approval_status)) {
            await connection.rollback();
            return { notPending: true };
        }
        if (memberRows.length) {
            await connection.query(
                'UPDATE members SET approval_status = ? WHERE member_id = ? AND deleted_at IS NULL',
                [newStatus, studentId]
            );
        }
        if (rosterRows.length) {
            await connection.query(
                'UPDATE master_students SET approval_status = ?, registered = 1 WHERE student_id = ? AND deleted_at IS NULL',
                [newStatus, studentId]
            );
        }
        await connection.commit();
        return { success: true };
    } catch (err) {
        await connection.rollback();
        throw err;
    } finally {
        connection.release();
    }
}

async function markStudentDeleted(studentId) {
    const connection = await dbPromise.getConnection();
    try {
        await connection.beginTransaction();
        const stamp = getPhilippineDateTime().sql;
        const [memberResult] = await connection.query(
            `UPDATE members SET approval_status = 'DELETED', deleted_at = ?
             WHERE member_id = ? AND deleted_at IS NULL`,
            [stamp, studentId]
        );
        const [rosterResult] = await connection.query(
            `UPDATE master_students SET approval_status = 'DELETED', deleted_at = ?, registered = 0
             WHERE student_id = ? AND deleted_at IS NULL`,
            [stamp, studentId]
        );
        if (!memberResult.affectedRows && !rosterResult.affectedRows) {
            await connection.rollback();
            return { notFound: true };
        }

        // Always leave a roster tombstone, even when the student had a members
        // row but no master_students row yet. A later roster sync will hit this
        // unique ID and cannot recreate the student as active.
        await connection.query(`
            INSERT INTO master_students
                (student_id, full_name, prog, course, sec, email, registered, notified_at, record_date, approval_status, deleted_at)
            VALUES (?, NULL, NULL, NULL, NULL, NULL, 0, '', ?, 'DELETED', ?)
            ON DUPLICATE KEY UPDATE
                approval_status = 'DELETED',
                deleted_at = COALESCE(deleted_at, VALUES(deleted_at)),
                registered = 0
        `, [studentId, stamp.slice(0, 10), stamp]);

        await connection.commit();
        return { success: true };
    } catch (err) {
        await connection.rollback();
        throw err;
    } finally {
        connection.release();
    }
}

async function approveStudentHandler(req, res) {
    const studentId = String(req.params.studentId || req.params.memberId || '').trim().toUpperCase();
    if (!studentId) return res.status(400).json({ success: false, error: 'Student ID is required.' });
    try {
        const result = await setStudentApproval(studentId, 'VERIFIED');
        if (result.notFound) return res.status(404).json({ success: false, error: 'Student not found.' });
        if (result.deleted) return res.status(409).json({ success: false, error: 'A deleted student cannot be approved.' });
        if (result.notPending) return res.status(409).json({ success: false, error: 'Only registered PENDING students can be approved.' });
        return res.json({ success: true, message: 'Student approved and marked VERIFIED.', approvalStatus: 'VERIFIED' });
    } catch (err) {
        console.error('Error approving student:', err);
        return res.status(500).json({ success: false, error: 'Could not approve student.' });
    }
}

async function deleteStudentHandler(req, res) {
    const studentId = String(req.params.studentId || req.params.memberId || '').trim().toUpperCase();
    if (!studentId) return res.status(400).json({ success: false, error: 'Student ID is required.' });
    try {
        const result = await markStudentDeleted(studentId);
        if (result.notFound) return res.status(404).json({ success: false, error: 'Student not found.' });
        return res.json({ success: true, message: 'Student removed from the active roster and recorded as DELETED.' });
    } catch (err) {
        console.error('Error deleting student:', err);
        return res.status(500).json({ success: false, error: 'Could not delete student.' });
    }
}

app.post('/api/members/:memberId/approve', requireAuth, approveStudentHandler);
app.post('/api/students-guide/:studentId/approve', requireAuth, approveStudentHandler);
app.delete('/api/members/:memberId', requireAuth, deleteStudentHandler);
app.delete('/api/students-guide/:studentId', requireAuth, deleteStudentHandler);

app.get('/api/attendance', (req, res) => {
    const query = 'SELECT * FROM attendance ORDER BY id DESC';
    db.query(query, (err, results) => {
        if (err) {
            console.error('Error fetching attendance:', err);
            return res.status(500).json({ success: false, error: 'Error loading attendance records.' });
        }
        res.json({ success: true, attendance: results });
    });
});

// --- Teacher History (teacher_logs) helpers & endpoints ---
function parseOptionalTimestamp(rawValue) {
    if (rawValue === undefined || rawValue === null || rawValue === '') return null;
    if (typeof rawValue === 'number') {
        return Number.isFinite(rawValue) && rawValue > 0 ? Math.trunc(rawValue) : null;
    }
    const str = String(rawValue).trim();
    if (!str) return null;
    if (/^\d+$/.test(str)) {
        const num = Number(str);
        return Number.isFinite(num) && num > 0 ? Math.trunc(num) : null;
    }
    const parsed = Date.parse(str);
    return Number.isFinite(parsed) && parsed > 0 ? Math.trunc(parsed) : null;
}

function teacherClockLabel(timestamp) {
    const value = parseOptionalTimestamp(timestamp);
    if (!value) return '';
    return new Date(value).toLocaleTimeString('en-PH', {
        timeZone: 'Asia/Manila', hour: '2-digit', minute: '2-digit', second: '2-digit'
    });
}

function teacherDateLabel(timestamp) {
    const value = parseOptionalTimestamp(timestamp);
    if (!value) return getPhilippineDateTime().date;
    const parts = new Intl.DateTimeFormat('en-CA', {
        timeZone: 'Asia/Manila', year: 'numeric', month: '2-digit', day: '2-digit'
    }).formatToParts(new Date(value)).reduce((acc, part) => {
        if (part.type !== 'literal') acc[part.type] = part.value;
        return acc;
    }, {});
    return `${parts.year}-${parts.month}-${parts.day}`;
}

function formatTeacherLogRow(r) {
    const startTs = parseOptionalTimestamp(r.start_timestamp);
    const endTs = parseOptionalTimestamp(r.end_timestamp);
    const scheduledEndTs = parseOptionalTimestamp(r.scheduled_end_timestamp);
    const updatedTs = parseOptionalTimestamp(r.updated_at_ms);
    // Reformat from timestamps in Asia/Manila; do not trust browser-local clock strings.
    const computedStartTime = startTs ? teacherClockLabel(startTs) : (r.start_time || '');
    const computedEndTime = endTs ? teacherClockLabel(endTs) : (r.end_time || '');
    const computedScheduledEndTime = scheduledEndTs ? teacherClockLabel(scheduledEndTs) : (r.scheduled_end_time || '');
    const computedDate = startTs ? teacherDateLabel(startTs) : (r.log_date || '');
    const isCompleted = Boolean(endTs || (r.end_time && String(r.end_time).trim() !== ''));

    return {
        id: r.log_key || String(r.id),
        logKey: r.log_key || String(r.id),
        teacherId: r.teacher_id || '',
        teacherName: r.teacher_name || '',
        room: r.room || '',
        subject: r.subject || '',
        startTime: computedStartTime,
        endTime: computedEndTime,
        date: computedDate,
        startTimestamp: startTs,
        endTimestamp: endTs,
        scheduledEndTimestamp: scheduledEndTs,
        scheduledEndTime: computedScheduledEndTime,
        updatedAt: updatedTs,
        status: isCompleted ? 'Completed' : 'In Room'
    };
}

// Stable notification keys make automatic end notifications idempotent.
function teacherSessionNotificationKey(logKey) {
    return `TEND-${crypto.createHash('sha256').update(String(logKey || '')).digest('hex').slice(0, 48)}`;
}

async function createTeacherSessionEndNotification(row, endedAt) {
    const logKey = row.log_key || String(row.id || '');
    if (!logKey) return;
    const notificationKey = teacherSessionNotificationKey(logKey);
    const details = [
        row.teacher_name || row.teacher_id || 'Teacher',
        row.subject || 'Subject not specified',
        row.room ? `Room ${row.room}` : ''
    ].filter(Boolean).join(' Ãƒâ€šÃ‚Â· ');
    const stamp = getPhilippineDateTime().sql;
    const endLabel = teacherClockLabel(endedAt);
    await dbPromise.query(`
        INSERT IGNORE INTO admin_notifications
            (notification_key, title, message, created_at, is_trashed)
        VALUES (?, 'Teacher Session Ended', ?, ?, 0)
    `, [notificationKey, `${details} automatically scanned out at ${endLabel}.`, stamp]);
}

// The server is authoritative for auto scan-out. This also closes sessions if
// the scanner browser is closed or the admin page is not currently open.
async function closeOverdueTeacherLogs() {
    const now = Date.now();
    const [dueRows] = await dbPromise.query(`
        SELECT id, log_key, teacher_id, teacher_name, room, subject, scheduled_end_timestamp
        FROM teacher_logs
        WHERE (end_timestamp IS NULL OR end_timestamp = 0)
          AND (end_time IS NULL OR end_time = '')
          AND scheduled_end_timestamp IS NOT NULL
          AND scheduled_end_timestamp > 0
          AND scheduled_end_timestamp <= ?
    `, [now]);
    for (const row of dueRows) {
        const scheduledEnd = parseOptionalTimestamp(row.scheduled_end_timestamp);
        if (!scheduledEnd) continue;
        const [result] = await dbPromise.query(`
            UPDATE teacher_logs
            SET end_timestamp = ?, end_time = ?, updated_at_ms = ?
            WHERE id = ?
              AND (end_timestamp IS NULL OR end_timestamp = 0)
              AND (end_time IS NULL OR end_time = '')
        `, [scheduledEnd, teacherClockLabel(scheduledEnd), now, row.id]);
        if (result.affectedRows) {
            await createTeacherSessionEndNotification(row, scheduledEnd);
        }
    }
    return dueRows.length;
}

app.get('/api/teacher-logs', async (req, res) => {
    try {
        await closeOverdueTeacherLogs();
        const dateFilter = String(req.query.date || '').trim();
        const teacherFilter = String(req.query.teacherId || req.query.teacher_id || '').trim().toUpperCase();
        const statusFilter = String(req.query.status || '').trim().toLowerCase();

        let sql = 'SELECT * FROM teacher_logs WHERE 1=1';
        const params = [];

        if (dateFilter) {
            sql += ' AND log_date = ?';
            params.push(dateFilter);
        }
        if (teacherFilter) {
            sql += ' AND UPPER(teacher_id) = ?';
            params.push(teacherFilter);
        }

        sql += ' ORDER BY COALESCE(start_timestamp, 0) DESC, id DESC';

        const [rows] = await dbPromise.query(sql, params);
        let logs = rows.map(formatTeacherLogRow);

        if (statusFilter === 'completed') {
            logs = logs.filter((item) => item.status === 'Completed');
        } else if (statusFilter === 'in room' || statusFilter === 'active' || statusFilter === 'in_room') {
            logs = logs.filter((item) => item.status === 'In Room');
        }

        return res.json({ success: true, logs });
    } catch (err) {
        console.error('Error loading teacher logs:', err);
        return res.status(500).json({ success: false, error: 'Error loading teacher logs.' });
    }
});

app.post('/api/teacher-logs', async (req, res) => {
    const body = req.body || {};
    const teacherId = String(body.teacherId || body.teacher_id || '').trim().toUpperCase();
    const teacherName = String(body.teacherName || body.teacher_name || '').trim();
    const room = String(body.room || '').trim();
    const subject = String(body.subject || '').trim();
    const rawAction = String(body.action || 'IN').trim().toLowerCase();
    const actionMap = {
        in: 'start',
        start: 'start',
        out: 'end',
        end: 'end',
        update: 'update'
    };
    const action = actionMap[rawAction] || rawAction;

    const nowMs = Date.now();
    const explicitEventAt = parseOptionalTimestamp(body.eventAt);
    const startTimestamp = parseOptionalTimestamp(body.startTimestamp) || explicitEventAt || nowMs;
    const logDate = teacherDateLabel(startTimestamp);
    const rawKey = String(body.id || body.logKey || body.log_key || '').trim();
    const logKey = rawKey || `TL-${teacherId || 'TEACHER'}-${startTimestamp}`;

    const scheduledEndTimestamp = parseOptionalTimestamp(body.scheduledEndTimestamp ?? body.scheduled_end_timestamp);
    const scheduledEndTime = String(
        body.scheduledEndTime || body.scheduled_end_time || (scheduledEndTimestamp ? teacherClockLabel(scheduledEndTimestamp) : '')
    ).trim();

    const startTime = teacherClockLabel(startTimestamp);
    const endTimestamp = parseOptionalTimestamp(body.endTimestamp ?? body.end_timestamp) || explicitEventAt || nowMs;
    const endTime = teacherClockLabel(endTimestamp);

    if (!teacherName && action !== 'end') {
        return res.status(400).json({ success: false, error: 'Teacher name is required.' });
    }
    if (!teacherName && !teacherId && !rawKey && action === 'end') {
        return res.status(400).json({ success: false, error: 'Session ID, Teacher ID, or Teacher name is required to end a session.' });
    }

    try {
        if (action === 'start') {
            // Starting a fresh session resets any leftover end_timestamp/end_time on that log_key.
            await dbPromise.query(`
                INSERT INTO teacher_logs
                    (log_key, teacher_id, teacher_name, room, subject, start_time, end_time, log_date,
                     start_timestamp, end_timestamp, scheduled_end_timestamp, scheduled_end_time, updated_at_ms)
                VALUES (?, ?, ?, ?, ?, ?, '', ?, ?, NULL, ?, ?, ?)
                ON DUPLICATE KEY UPDATE
                    teacher_id = VALUES(teacher_id),
                    teacher_name = VALUES(teacher_name),
                    room = VALUES(room),
                    subject = VALUES(subject),
                    start_time = VALUES(start_time),
                    end_time = '',
                    log_date = VALUES(log_date),
                    start_timestamp = VALUES(start_timestamp),
                    end_timestamp = NULL,
                    scheduled_end_timestamp = VALUES(scheduled_end_timestamp),
                    scheduled_end_time = VALUES(scheduled_end_time),
                    updated_at_ms = VALUES(updated_at_ms)
            `, [logKey, teacherId, teacherName, room, subject, startTime, logDate,
                startTimestamp, scheduledEndTimestamp, scheduledEndTime, nowMs]);

            const [savedRows] = await dbPromise.query('SELECT * FROM teacher_logs WHERE log_key = ? LIMIT 1', [logKey]);
            const log = savedRows[0] ? formatTeacherLogRow(savedRows[0]) : null;
            return res.json({ success: true, message: 'Teacher session started.', id: logKey, log });
        }

        if (action === 'update') {
            if (!rawKey && !teacherId && !teacherName) {
                return res.status(400).json({ success: false, error: 'Session ID or teacher identifier is required to update.' });
            }

            let updateSql = `
                UPDATE teacher_logs
                SET room = ?, subject = ?, scheduled_end_timestamp = ?, scheduled_end_time = ?, updated_at_ms = ?
                WHERE (end_timestamp IS NULL OR end_timestamp = 0)
                  AND (end_time IS NULL OR end_time = '')
            `;
            const updateParams = [room, subject, scheduledEndTimestamp, scheduledEndTime, nowMs];

            if (rawKey) {
                updateSql += ' AND log_key = ?';
                updateParams.push(rawKey);
            } else if (teacherId) {
                updateSql += ' AND UPPER(teacher_id) = ? ORDER BY id DESC LIMIT 1';
                updateParams.push(teacherId);
            } else {
                updateSql += ' AND LOWER(teacher_name) = LOWER(?) ORDER BY id DESC LIMIT 1';
                updateParams.push(teacherName);
            }

            const [result] = await dbPromise.query(updateSql, updateParams);
            if (!result.affectedRows) {
                return res.status(404).json({ success: false, error: 'Active teacher session was not found to update.' });
            }

            const [updatedRows] = rawKey
                ? await dbPromise.query('SELECT * FROM teacher_logs WHERE log_key = ? LIMIT 1', [rawKey])
                : await dbPromise.query('SELECT * FROM teacher_logs ORDER BY updated_at_ms DESC, id DESC LIMIT 1');
            const log = updatedRows[0] ? formatTeacherLogRow(updatedRows[0]) : null;
            return res.json({ success: true, message: 'Teacher session updated.', id: log ? log.id : rawKey, log });
        }

        if (action === 'end') {
            let result;
            let matchedKey = rawKey;
            let sessionBeingEnded = null;

            if (rawKey) {
                const [candidateRows] = await dbPromise.query(
                    'SELECT * FROM teacher_logs WHERE log_key = ? AND (end_timestamp IS NULL OR end_timestamp = 0) AND (end_time IS NULL OR end_time = \'\') LIMIT 1',
                    [rawKey]
                );
                sessionBeingEnded = candidateRows[0] || null;
            } else if (teacherId) {
                const [candidateRows] = await dbPromise.query(
                    'SELECT * FROM teacher_logs WHERE UPPER(teacher_id) = ? AND (end_timestamp IS NULL OR end_timestamp = 0) AND (end_time IS NULL OR end_time = \'\') ORDER BY id DESC LIMIT 1',
                    [teacherId]
                );
                sessionBeingEnded = candidateRows[0] || null;
            } else if (teacherName) {
                const [candidateRows] = await dbPromise.query(
                    'SELECT * FROM teacher_logs WHERE LOWER(teacher_name) = LOWER(?) AND (end_timestamp IS NULL OR end_timestamp = 0) AND (end_time IS NULL OR end_time = \'\') ORDER BY id DESC LIMIT 1',
                    [teacherName]
                );
                sessionBeingEnded = candidateRows[0] || null;
            }

            if (rawKey) {
                [result] = await dbPromise.query(`
                    UPDATE teacher_logs
                    SET end_timestamp = ?, end_time = ?, updated_at_ms = ?
                    WHERE log_key = ?
                      AND (end_timestamp IS NULL OR end_timestamp = 0)
                      AND (end_time IS NULL OR end_time = '')
                `, [endTimestamp, endTime, nowMs, rawKey]);
            } else if (teacherId) {
                // Match by teacher_id first so two teachers with similar names do not collide.
                [result] = await dbPromise.query(`
                    UPDATE teacher_logs
                    SET end_timestamp = ?, end_time = ?, updated_at_ms = ?
                    WHERE UPPER(teacher_id) = ?
                      AND (end_timestamp IS NULL OR end_timestamp = 0)
                      AND (end_time IS NULL OR end_time = '')
                    ORDER BY id DESC LIMIT 1
                `, [endTimestamp, endTime, nowMs, teacherId]);
            } else {
                [result] = await dbPromise.query(`
                    UPDATE teacher_logs
                    SET end_timestamp = ?, end_time = ?, updated_at_ms = ?
                    WHERE LOWER(teacher_name) = LOWER(?)
                      AND (end_timestamp IS NULL OR end_timestamp = 0)
                      AND (end_time IS NULL OR end_time = '')
                    ORDER BY id DESC LIMIT 1
                `, [endTimestamp, endTime, nowMs, teacherName]);
            }

            if (!result.affectedRows) {
                return res.status(404).json({ success: false, error: 'No active teacher session was found to complete.' });
            }

            const [endedRows] = rawKey
                ? await dbPromise.query('SELECT * FROM teacher_logs WHERE log_key = ? LIMIT 1', [rawKey])
                : await dbPromise.query('SELECT * FROM teacher_logs ORDER BY updated_at_ms DESC, id DESC LIMIT 1');
            const log = endedRows[0] ? formatTeacherLogRow(endedRows[0]) : null;
            matchedKey = log ? log.id : matchedKey;

            // If the scheduled end has been reached, create the same persistent
            // notification as the server-side auto-close path.
            const scheduledEnd = sessionBeingEnded
                ? parseOptionalTimestamp(sessionBeingEnded.scheduled_end_timestamp)
                : null;
            if (sessionBeingEnded && scheduledEnd && scheduledEnd <= nowMs) {
                await createTeacherSessionEndNotification(sessionBeingEnded, scheduledEnd);
            }

            return res.json({ success: true, message: 'Teacher session completed.', id: matchedKey, log });
        }

        return res.status(400).json({ success: false, error: 'Unsupported teacher log action.' });
    } catch (err) {
        console.error('Error saving teacher log:', err);
        return res.status(500).json({ success: false, error: 'Failed to save teacher session.' });
    }
});

app.get('/api/students-guide', (req, res) => {
    const includeDeleted = String(req.query.includeDeleted || '').toLowerCase() === 'true';
    const sql = `SELECT * FROM master_students ${includeDeleted ? '' : 'WHERE deleted_at IS NULL'} ORDER BY id ASC`;
    db.query(sql, (err, rows) => {
        if (err) {
            console.error('Error loading students guide:', err);
            return res.status(500).json({ success: false, error: 'Error loading students guide.' });
        }
        res.json({
            success: true,
            students: rows.map((r) => ({
                id: r.student_id,
                name: r.full_name,
                role: 'Student',
                prog: r.prog,
                course: r.course,
                sec: r.sec,
                email: r.email,
                // `registered` remains a registration flag, not an approval flag.
                registered: Boolean(r.registered),
                approvalStatus: r.approval_status || (r.registered ? 'PENDING' : 'NOT_REGISTERED'),
                notifiedAt: r.notified_at || '',
                date: r.record_date || '',
                deletedAt: r.deleted_at || null
            }))
        });
    });
});

app.post('/api/students-guide', (req, res) => {
    const students = Array.isArray(req.body.students) ? req.body.students : [];
    if (!students.length) return res.json({ success: true, updated: 0 });

    // This endpoint synchronizes roster details only. It deliberately ignores
    // incoming `registered`, `notifiedAt`, `approvalStatus`, and `deletedAt`
    // fields so a stale browser copy cannot undo admin approval/deletion.
    const sql = `
        INSERT INTO master_students (student_id, full_name, prog, course, sec, email, registered, notified_at, record_date)
        VALUES ?
        ON DUPLICATE KEY UPDATE
            full_name = VALUES(full_name),
            prog = VALUES(prog),
            course = VALUES(course),
            sec = VALUES(sec),
            email = VALUES(email),
            record_date = VALUES(record_date)
    `;

    const values = students.map((s) => [
        String(s.id || '').trim().toUpperCase(),
        String(s.name || '').trim(),
        String(s.prog || 'ITS').trim(),
        String(s.course || 'Techvoc Ãƒâ€šÃ‚Â· ITS').trim(),
        String(s.sec || 'ITS-2A').trim(),
        String(s.email || '').trim(),
        0,
        '',
        String(s.date || getPhilippineDateTime().date).trim()
    ]).filter((v) => v[0] && v[1]);

    if (!values.length) return res.json({ success: true, updated: 0 });
    db.query(sql, [values], (err) => {
        if (err) {
            console.error('Error syncing master students guide:', err);
            return res.status(500).json({ success: false, error: 'Failed to sync students guide.' });
        }

        // If a student registered before their roster row was imported, copy
        // the authoritative member status into that newly-created roster row.
        // A DELETED roster tombstone is never overwritten by synchronization.
        db.query(`
            UPDATE master_students AS ms
            INNER JOIN members AS m ON UPPER(ms.student_id) = UPPER(m.member_id)
            SET ms.registered = 1, ms.approval_status = m.approval_status
            WHERE ms.deleted_at IS NULL
              AND ms.approval_status <> 'DELETED'
              AND m.deleted_at IS NULL
        `, (syncErr) => {
            if (syncErr) {
                console.error('Error reconciling member approval into roster:', syncErr);
                return res.status(500).json({ success: false, error: 'Roster saved, but registration status reconciliation failed.' });
            }
            return res.json({ success: true, updated: values.length });
        });
    });
});

app.get('/api/archive', (req, res) => {
    const dateParam = String(req.query.date || '').trim();
    if (!dateParam) {
        return res.status(400).json({ success: false, error: 'Date parameter is required.' });
    }
    db.query('SELECT * FROM daily_archives WHERE archive_date = ?', [dateParam], (err, rows) => {
        if (err || !rows.length) {
            return res.json({ success: true, archive: null });
        }
        try {
            return res.json({ success: true, archive: JSON.parse(rows[0].payload_json) });
        } catch (_) {
            return res.json({ success: true, archive: null });
        }
    });
});

app.post('/api/archive', (req, res) => {
    const archiveDate = String(req.body.date || '').trim();
    const payload = req.body.payload;
    if (!archiveDate || !payload) {
        return res.status(400).json({ success: false, error: 'Date and payload are required.' });
    }
    db.query(
        'INSERT INTO daily_archives (archive_date, payload_json) VALUES (?, ?) ON DUPLICATE KEY UPDATE payload_json = VALUES(payload_json)',
        [archiveDate, JSON.stringify(payload)],
        (err) => {
            if (err) {
                console.error('Error saving daily archive:', err);
                return res.status(500).json({ success: false, error: 'Failed to save archive.' });
            }
            return res.json({ success: true, message: 'Daily archive saved.' });
        }
    );
});

app.post('/api/register', async (req, res) => {
    const memberId = String(req.body.memberId || req.body.id || '').trim().toUpperCase();
    const fullName = String(req.body.fullName || req.body.name || '').trim();
    const role = String(req.body.role || 'Student').trim();
    const grade = String(req.body.departmentOrCourse || req.body.grade || '').trim();
    const email = String(req.body.email || '').trim();
    const guardianName = String(req.body.guardianName || '').trim();
    const guardianContact = String(req.body.guardianContact || '').trim();
    const photo = String(req.body.photo || DEFAULT_PHOTO);
    const rawSubjectsInput = Array.isArray(req.body.subjects) && req.body.subjects.length
        ? req.body.subjects
        : (req.body.subject || req.body.subjects || '');
    const normalizedSubjects = parseSubjectsValue(rawSubjectsInput);
    const subjectsJson = normalizedSubjects.length ? JSON.stringify(normalizedSubjects) : null;

    // Registration sends simple subject names for compatibility and structured
    // teacherSubjects for the Scanner's subject/section/room dropdown.
    const rawTeacherSubjects = Array.isArray(req.body.teacherSubjects) ? req.body.teacherSubjects : [];
    const normalizedTeacherSubjects = rawTeacherSubjects
        .filter(item => item && typeof item === 'object')
        .map(item => ({
            subject: String(item.subject || item.code || item.name || item.title || '').trim().toUpperCase(),
            section: String(item.section || item.classSection || item.grade || '').trim().toUpperCase(),
            room: String(item.room || item.location || 'TBA').trim().toUpperCase() || 'TBA'
        }))
        .filter(item => item.subject && item.section);
    const teacherSubjectsJson = normalizedTeacherSubjects.length
        ? JSON.stringify(normalizedTeacherSubjects)
        : null;

    if (!memberId || !fullName || !grade) {
        return res.status(400).json({ success: false, error: 'ID Number, Full Name, and Grade/Department are required.' });
    }

    let connection;
    try {
        connection = await dbPromise.getConnection();
        await connection.beginTransaction();

        const [existingMembers] = await connection.query(
            'SELECT member_id, approval_status FROM members WHERE member_id = ? FOR UPDATE',
            [memberId]
        );
        if (existingMembers.length) {
            const wasDeleted = existingMembers[0].approval_status === 'DELETED';
            await connection.rollback();
            return res.status(wasDeleted ? 410 : 409).json({
                success: false,
                error: wasDeleted
                    ? 'This student ID was previously deleted and cannot be registered again.'
                    : `ID "${memberId}" is already registered!`
            });
        }

        const [rosterRows] = await connection.query(
            'SELECT approval_status, deleted_at FROM master_students WHERE student_id = ? FOR UPDATE',
            [memberId]
        );
        if (rosterRows.some(r => r.deleted_at || r.approval_status === 'DELETED')) {
            await connection.rollback();
            return res.status(410).json({ success: false, error: 'This student ID was deleted from the roster and cannot register again.' });
        }

        const timestamp = getPhilippineDateTime();
        await connection.query(`
            INSERT INTO members
                (member_id, full_name, role, department_or_course, email, guardian_name, guardian_contact, photo, subjects, teacher_subjects, approval_status, deleted_at)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 'PENDING', NULL)
        `, [memberId, fullName, role, grade, email, guardianName, guardianContact, photo, subjectsJson, teacherSubjectsJson]);

        // Synchronize the real registration into the admin roster when the ID
        // exists there. Do not create fake roster rows for unknown IDs.
        await connection.query(`
            UPDATE master_students
            SET registered = 1, approval_status = 'PENDING', notified_at = ?
            WHERE student_id = ? AND deleted_at IS NULL
        `, [timestamp.sql, memberId]);

        await connection.query(`
            INSERT INTO admin_notifications
                (notification_key, title, message, created_at, is_trashed)
            VALUES (?, ?, ?, ?, 0)
        `, [makeNotificationKey(), 'New Registration', `${fullName} (${memberId}) registered under ${grade}.`, timestamp.sql]);

        await connection.commit();
        console.log(`[MYSQL REGISTERED - PENDING] ID: ${memberId} | Name: ${fullName} | ${timestamp.sql} (Asia/Manila)`);
        return res.json({
            success: true,
            message: 'Member registered successfully. Waiting for admin approval.',
            approvalStatus: 'PENDING',
            registeredAt: timestamp.iso
        });
    } catch (err) {
        if (connection) {
            try { await connection.rollback(); } catch (rollbackErr) { console.error('Registration rollback error:', rollbackErr); }
        }
        console.error('Error saving registration:', err);
        if (err && err.code === 'ER_DUP_ENTRY') {
            return res.status(409).json({ success: false, error: `ID "${memberId}" is already registered!` });
        }
        return res.status(500).json({ success: false, error: 'Server error while saving member.' });
    } finally {
        if (connection) connection.release();
    }
});

app.get('/api/session-summary', (req, res) => {
    const { teacher, subject, category, track, date } = req.query;

    if (!teacher && !subject && !category && !track) {
        return res.json({
            success: true,
            present: [],
            late: [],
            absent: []
        });
    }

    let sql = 'SELECT * FROM attendance WHERE 1=1';
    const params = [];

    if (teacher) {
        sql += ' AND teacher_name = ?';
        params.push(teacher);
    }
    if (subject) {
        sql += ' AND subject_name = ?';
        params.push(subject);
    }
    if (category) {
        sql += ' AND category = ?';
        params.push(category);
    }
    if (track) {
        sql += ' AND track_program = ?';
        params.push(track);
    }
    if (date) {
        sql += ' AND scan_date = ?';
        params.push(date);
    }

    sql += ' ORDER BY id ASC';

    db.query(sql, params, (err, rows) => {
        if (err) {
            console.error('Error loading session summary:', err);
            return res.status(500).json({ success: false, error: 'Failed to load session summary.' });
        }

        const present = [];
        const late = [];
        const absent = [];

        rows.forEach((r) => {
            const label = `${r.name} (${r.member_id}) ÃƒÂ¢Ã¢â€šÂ¬Ã¢â‚¬Â ${r.scan_time || ''}`.trim();
            const statusUpper = String(r.status || '').toUpperCase();
            if (statusUpper === 'PRESENT') {
                present.push(label);
            } else if (statusUpper === 'LATE') {
                late.push(label);
            } else if (statusUpper === 'ABSENT') {
                absent.push(label);
            }
        });

        res.json({
            success: true,
            present,
            late,
            absent
        });
    });
});

app.post('/api/scan', (req, res) => {
    const id = String(req.body.id || req.body.memberId || '').trim().toUpperCase();
    const { status, teacher, subject, category, gradeLevel, track } = req.body;
    if (!id) return res.status(400).json({ success: false, message: 'Invalid ID' });

    // Server-side authorization: only existing, VERIFIED, non-deleted members scan.
    db.query(
        `SELECT * FROM members
         WHERE UPPER(member_id) = ? AND deleted_at IS NULL
           AND approval_status = 'VERIFIED'
         LIMIT 1`,
        [id],
        (err, results) => {
            if (err) {
                console.error('Error validating scanned member:', err);
                return res.status(500).json({ success: false, message: 'Unable to verify this ID. Please try again.' });
            }
            if (!results.length) {
                return res.status(403).json({
                    success: false,
                    message: 'ID not authorized. This ID is not registered and approved by the Admin.'
                });
            }

            const found = results[0];
            const gName = found.guardian_name || '';
            const gContact = found.guardian_contact || '';
            const memberSubjects = parseSubjectsValue(found.subjects);
            const studentInfo = {
                name: found.full_name || 'Unknown User',
                role: found.role || (id.startsWith('T-') ? 'Teacher' : 'Student'),
                grade: found.department_or_course || 'N/A',
                guardian: gContact ? `${gName}\\n${gContact}` : (gName || 'N/A'),
                photo: found.photo || DEFAULT_PHOTO,
                subjects: memberSubjects
            };

            const now = new Date();
            const phNow = getPhilippineDateTime();
            const scanDate = phNow.date;
            const timeStr = now.toLocaleTimeString('en-PH', {
                timeZone: 'Asia/Manila', hour: '2-digit', minute: '2-digit', second: '2-digit', hour12: true
            });
            const formattedCategory = category && gradeLevel ? `${category} (${gradeLevel})` : (category || 'N/A');
            const subjectName = String(subject || '').trim() || memberSubjects.join(', ') || 'N/A';

            const sendScanResponse = () => res.json({
                success: true, id, name: studentInfo.name, role: studentInfo.role,
                grade: studentInfo.grade, guardian: studentInfo.guardian, photo: studentInfo.photo,
                subjects: studentInfo.subjects, time: timeStr, date: scanDate,
                teacher: teacher || 'N/A', subject: subjectName, category: formattedCategory,
                gradeLevel: gradeLevel || 'N/A', track: track || 'N/A'
            });

            if (status) {
                const logQuery = `
                    INSERT INTO attendance
                    (member_id, name, role, grade_section, guardian, status, scan_date, scan_time, teacher_name, subject_name, category, track_program)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                `;
                db.query(logQuery, [
                    id, studentInfo.name, studentInfo.role, studentInfo.grade, studentInfo.guardian,
                    status, scanDate, timeStr, teacher || 'N/A', subjectName, formattedCategory, track || 'N/A'
                ], (logErr) => {
                    if (logErr) console.error('Error saving attendance session details:', logErr);
                    else console.log(`[ATTENDANCE] ${id} | ${studentInfo.name} | ${status}`);
                    sendScanResponse();
                });
            } else {
                sendScanResponse();
            }
        }
    );
});

app.get('/api/export', async (req, res) => {
    const { teacher, subject, category, track } = req.query;

    let sql = 'SELECT * FROM attendance WHERE 1=1';
    const params = [];

    if (teacher) {
        sql += ' AND teacher_name = ?';
        params.push(teacher);
    }
    if (subject) {
        sql += ' AND subject_name = ?';
        params.push(subject);
    }
    if (category) {
        sql += ' AND category = ?';
        params.push(category);
    }
    if (track) {
        sql += ' AND track_program = ?';
        params.push(track);
    }

    sql += ' ORDER BY id ASC';

    db.query(sql, params, async (err, rows) => {
        if (err) {
            console.error('Error exporting attendance:', err);
            return res.status(500).send('Error generating Excel file.');
        }

        try {
            const latestRecord = rows.length > 0 ? rows[rows.length - 1] : null;
            const teacherName = teacher || (latestRecord ? latestRecord.teacher_name : 'N/A');
            const subjectLabel = subject || (latestRecord ? latestRecord.subject_name : 'N/A');
            const categoryLevel = category || (latestRecord ? latestRecord.category : 'N/A');
            const trackProgram = track || (latestRecord ? latestRecord.track_program : 'N/A');

            const workbook = new ExcelJS.Workbook();
            const worksheet = workbook.addWorksheet('Attendance');

            worksheet.mergeCells('A1:K1');
            worksheet.mergeCells('A2:K2');
            worksheet.mergeCells('A3:K3');
            worksheet.mergeCells('A4:K4');

            worksheet.getCell('A1').value = `TEACHER NAME: ${teacherName}`;
            worksheet.getCell('A2').value = `SUBJECT: ${subjectLabel}`;
            worksheet.getCell('A3').value = `CATEGORY / YEAR LEVEL: ${categoryLevel}`;
            worksheet.getCell('A4').value = `TRACK PROGRAM: ${trackProgram}`;

            const topRows = [1, 2, 3, 4];
            topRows.forEach((rowNum) => {
                const row = worksheet.getRow(rowNum);
                row.height = 28;
                for (let col = 1; col <= 11; col++) {
                    const cell = row.getCell(col);
                    cell.font = { name: 'Calibri', size: 14, bold: true, color: { argb: 'FF000000' } };
                    cell.alignment = { horizontal: 'center', vertical: 'middle' };
                    cell.border = {
                        top: { style: 'thin', color: { argb: 'FF000000' } },
                        left: { style: 'thin', color: { argb: 'FF000000' } },
                        bottom: { style: 'thin', color: { argb: 'FF000000' } },
                        right: { style: 'thin', color: { argb: 'FF000000' } }
                    };
                }
            });

            const headers = [
                'ID', 'MEMBER ID', 'NAME', 'ROLE', 'GRADE_SECTION',
                'SUBJECT_NAME', 'GUARDIAN', 'STATUS', 'SCAN_DATE', 'SCAN_TIME', 'CREATED_AT'
            ];
            const headerRow = worksheet.getRow(5);
            headerRow.height = 24;
            headers.forEach((headerText, idx) => {
                const cell = headerRow.getCell(idx + 1);
                cell.value = headerText;
                cell.font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FF000000' } };
                cell.alignment = { horizontal: 'center', vertical: 'middle' };
                cell.border = {
                    top: { style: 'medium', color: { argb: 'FF000000' } },
                    left: { style: 'thin', color: { argb: 'FF000000' } },
                    bottom: { style: 'medium', color: { argb: 'FF000000' } },
                    right: { style: 'thin', color: { argb: 'FF000000' } }
                };
            });

            rows.forEach((r, i) => {
                const currentRow = worksheet.getRow(6 + i);
                currentRow.height = 22;
                const rowValues = [
                    r.id,
                    r.member_id,
                    r.name,
                    r.role,
                    r.grade_section,
                    r.subject_name || subjectLabel,
                    r.guardian,
                    r.status,
                    r.scan_date,
                    r.scan_time,
                    r.created_at ? new Date(r.created_at).toLocaleString() : ''
                ];

                rowValues.forEach((val, colIdx) => {
                    const cell = currentRow.getCell(colIdx + 1);
                    cell.value = val;
                    cell.font = { name: 'Calibri', size: 11, bold: false, color: { argb: 'FF000000' } };
                    cell.alignment = {
                        horizontal: colIdx === 2 || colIdx === 5 || colIdx === 6 ? 'left' : 'center',
                        vertical: 'middle',
                        wrapText: true
                    };
                    cell.border = {
                        top: { style: 'thin', color: { argb: 'FF000000' } },
                        left: { style: 'thin', color: { argb: 'FF000000' } },
                        bottom: { style: 'thin', color: { argb: 'FF000000' } },
                        right: { style: 'thin', color: { argb: 'FF000000' } }
                    };
                });
            });

            worksheet.columns = [
                { width: 8 },
                { width: 20 },
                { width: 26 },
                { width: 14 },
                { width: 18 },
                { width: 26 },
                { width: 28 },
                { width: 14 },
                { width: 15 },
                { width: 15 },
                { width: 24 }
            ];

            res.setHeader('Content-Disposition', 'attachment; filename="Attendance_Report.xlsx"');
            res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');

            await workbook.xlsx.write(res);
            res.end();
        } catch (exportErr) {
            console.error('ExcelJS export error:', exportErr);
            res.status(500).send('Error generating styled Excel file.');
        }
    });
});

app.use(express.static(path.join(__dirname, 'public')));

async function startServer() {
    try {
        await initExtraTables();
        app.listen(PORT, '0.0.0.0', () => {
            console.log(`ChronoSync x GIST Attendance System running on port ${PORT}!`);
            console.log(`Local:   http://localhost:${PORT}/`);
            console.log(`Network: http://${getLocalIP()}:${PORT}/`);
        });
        const teacherAutoCloseInterval = setInterval(() => {
            closeOverdueTeacherLogs().catch((err) => console.error('Teacher auto scan-out check failed:', err));
        }, 15000);
        if (typeof teacherAutoCloseInterval.unref === 'function') teacherAutoCloseInterval.unref();
    } catch (err) {
        console.error('ÃƒÂ¢ Ã…â€™ Database initialization failed. Server was not started:', err);
        process.exit(1);
    }
}

startServer();