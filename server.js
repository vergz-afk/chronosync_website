const express = require('express');
const session = require('express-session');
const mysql = require('mysql2');
const fs = require('fs');
const path = require('path');
const cors = require('cors');
const os = require('os');
const ExcelJS = require('exceljs');

const app = express();
const PORT = process.env.PORT || 3000;
const ADMIN_USER = process.env.ADMIN_USER || 'admin';
const ADMIN_PASS = process.env.ADMIN_PASS || 'chronosync2026';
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
    queueLimit: 0
};

if (process.env.DB_SSL === 'true') {
    dbConfig.ssl = { rejectUnauthorized: false };
}

const db = mysql.createPool(dbConfig);

const adminNotificationsQueue = [];

function addAdminNotification(title, message) {
    adminNotificationsQueue.unshift({
        id: `NTF-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
        title,
        message,
        time: new Date().toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' })
    });
    if (adminNotificationsQueue.length > 50) {
        adminNotificationsQueue.length = 50;
    }
}

function initExtraTables() {
    const createTeacherLogs = `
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
    `;

    const createMasterStudents = `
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
            updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP
        )
    `;

    const createDailyArchives = `
        CREATE TABLE IF NOT EXISTS daily_archives (
            archive_date VARCHAR(20) PRIMARY KEY,
            payload_json LONGTEXT,
            saved_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP
        )
    `;

    [createTeacherLogs, createMasterStudents, createDailyArchives].forEach((sql) => {
        db.query(sql, (err) => {
            if (err) {
                console.warn('⚠️ Extra table check note:', err.message);
            }
        });
    });
}

db.getConnection((err, connection) => {
    if (err) {
        console.error('❌ Database connection failed:', err.stack);
        return;
    }
    console.log(`✅ Connected to MySQL Database (\`${dbConfig.database}\` on ${dbConfig.host})!`);
    connection.release();
    initExtraTables();
});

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

app.get('/api/notifications', (req, res) => {
    res.json({ success: true, notifications: adminNotificationsQueue });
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

app.get('/api/members', (req, res) => {
    const query = 'SELECT * FROM members ORDER BY id DESC';
    db.query(query, (err, results) => {
        if (err) {
            console.error('Error fetching members:', err);
            return res.status(500).json({ success: false, error: 'Error loading members.' });
        }
        const members = results.map(r => ({
            MemberID: r.member_id || '',
            FullName: r.full_name || '',
            Role: r.role || 'Student',
            DepartmentOrCourse: r.department_or_course || '',
            Email: r.email || '',
            GuardianName: r.guardian_name || '',
            GuardianContact: r.guardian_contact || '',
            Photo: r.photo || DEFAULT_PHOTO,
            CreatedAt: r.created_at || ''
        }));
        res.json({ success: true, members });
    });
});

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

app.get('/api/teacher-logs', (req, res) => {
    db.query('SELECT * FROM teacher_logs ORDER BY id DESC', (err, rows) => {
        if (err) {
            return res.json({ success: true, logs: [] });
        }
        const logs = rows.map((r) => ({
            id: r.log_key || String(r.id),
            teacherId: r.teacher_id || '',
            teacherName: r.teacher_name || '',
            room: r.room || '',
            subject: r.subject || '',
            startTime: r.start_time || '',
            endTime: r.end_time || '',
            date: r.log_date || ''
        }));
        res.json({ success: true, logs });
    });
});

app.post('/api/teacher-logs', (req, res) => {
    const teacherId = String(req.body.teacher_id || '').trim().toUpperCase();
    const teacherName = String(req.body.teacher_name || '').trim();
    const room = String(req.body.room || '').trim();
    const subject = String(req.body.subject || '').trim();
    const action = String(req.body.action || 'IN').trim().toUpperCase();
    const timeVal = String(req.body.time || new Date().toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' })).trim();
    const logDate = String(req.body.date || new Date().toISOString().slice(0, 10)).trim();

    if (!teacherName) {
        return res.status(400).json({ success: false, error: 'Teacher name is required.' });
    }

    if (action === 'OUT') {
        const updateSql = `
            UPDATE teacher_logs
            SET end_time = ?, room = IF(? != '', ?, room), subject = IF(? != '', ?, subject)
            WHERE (UPPER(teacher_id) = ? OR LOWER(teacher_name) = LOWER(?)) AND (end_time = '' OR end_time IS NULL)
            ORDER BY id DESC LIMIT 1
        `;
        db.query(updateSql, [timeVal, room, room, subject, subject, teacherId, teacherName], (err, result) => {
            if (err) {
                console.error('Error updating teacher OUT log:', err);
                return res.status(500).json({ success: false, error: 'Failed to update teacher scan-out.' });
            }
            if (result.affectedRows > 0) {
                return res.json({ success: true, message: 'Teacher scan-out recorded.' });
            }
            const logKey = `TL-${Date.now()}`;
            db.query(
                'INSERT INTO teacher_logs (log_key, teacher_id, teacher_name, room, subject, start_time, end_time, log_date) VALUES (?, ?, ?, ?, ?, ?, ?, ?)',
                [logKey, teacherId, teacherName, room, subject, '-', timeVal, logDate],
                (insErr) => {
                    if (insErr) {
                        return res.status(500).json({ success: false, error: 'Failed to save teacher scan-out.' });
                    }
                    return res.json({ success: true, message: 'Teacher scan-out saved.' });
                }
            );
        });
    } else {
        const logKey = `TL-${Date.now()}`;
        const insertSql = `
            INSERT INTO teacher_logs (log_key, teacher_id, teacher_name, room, subject, start_time, end_time, log_date)
            VALUES (?, ?, ?, ?, ?, ?, '', ?)
        `;
        db.query(insertSql, [logKey, teacherId, teacherName, room, subject, timeVal, logDate], (err) => {
            if (err) {
                console.error('Error saving teacher IN log:', err);
                return res.status(500).json({ success: false, error: 'Failed to save teacher scan-in.' });
            }
            return res.json({ success: true, message: 'Teacher scan-in recorded.' });
        });
    }
});

app.get('/api/students-guide', (req, res) => {
    db.query('SELECT * FROM master_students ORDER BY id ASC', (err, rows) => {
        if (err) {
            return res.json({ success: true, students: [] });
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
                registered: Boolean(r.registered),
                notifiedAt: r.notified_at || '',
                date: r.record_date || ''
            }))
        });
    });
});

app.post('/api/students-guide', (req, res) => {
    const students = Array.isArray(req.body.students) ? req.body.students : [];
    if (!students.length) {
        return res.json({ success: true, updated: 0 });
    }

    const sql = `
        INSERT INTO master_students (student_id, full_name, prog, course, sec, email, registered, notified_at, record_date)
        VALUES ?
        ON DUPLICATE KEY UPDATE
            full_name = VALUES(full_name),
            prog = VALUES(prog),
            course = VALUES(course),
            sec = VALUES(sec),
            email = VALUES(email),
            registered = VALUES(registered),
            notified_at = VALUES(notified_at),
            record_date = VALUES(record_date)
    `;

    const values = students.map((s) => [
        String(s.id || '').trim().toUpperCase(),
        String(s.name || '').trim(),
        String(s.prog || 'ITS').trim(),
        String(s.course || 'Techvoc · ITS').trim(),
        String(s.sec || 'ITS-2A').trim(),
        String(s.email || '').trim(),
        s.registered ? 1 : 0,
        String(s.notifiedAt || '').trim(),
        String(s.date || new Date().toISOString().slice(0, 10)).trim()
    ]).filter((v) => v[0] && v[1]);

    if (!values.length) {
        return res.json({ success: true, updated: 0 });
    }

    db.query(sql, [values], (err) => {
        if (err) {
            console.error('Error syncing master students guide:', err);
            return res.status(500).json({ success: false, error: 'Failed to sync students guide.' });
        }
        return res.json({ success: true, updated: values.length });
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

app.post('/api/register', (req, res) => {
    const memberId = String(req.body.memberId || req.body.id || '').trim().toUpperCase();
    const fullName = String(req.body.fullName || req.body.name || '').trim();
    const role = String(req.body.role || 'Student').trim();
    const grade = String(req.body.departmentOrCourse || req.body.grade || '').trim();
    const email = String(req.body.email || '').trim();
    const guardianName = String(req.body.guardianName || '').trim();
    const guardianContact = String(req.body.guardianContact || '').trim();
    const photo = req.body.photo || DEFAULT_PHOTO;

    if (!memberId || !fullName || !grade) {
        return res.status(400).json({ success: false, error: 'ID Number, Full Name, and Grade/Department are required.' });
    }

    const checkQuery = 'SELECT * FROM members WHERE member_id = ?';
    db.query(checkQuery, [memberId], (err, results) => {
        if (err) {
            console.error(err);
            return res.status(500).json({ success: false, error: 'Database error.' });
        }
        if (results.length > 0) {
            return res.status(409).json({ success: false, error: `ID "${memberId}" is already registered!` });
        }

        const insertQuery = `
            INSERT INTO members (member_id, full_name, role, department_or_course, email, guardian_name, guardian_contact, photo) 
            VALUES (?, ?, ?, ?, ?, ?, ?, ?)
        `;
        db.query(insertQuery, [memberId, fullName, role, grade, email, guardianName, guardianContact, photo], (insertErr) => {
            if (insertErr) {
                console.error(insertErr);
                return res.status(500).json({ success: false, error: 'Server error while saving member.' });
            }

            addAdminNotification(
                'New Registration',
                `${fullName} (${memberId}) registered under ${grade}.`
            );

            console.log(`[MYSQL REGISTERED] ID: ${memberId} | Name: ${fullName}`);
            res.json({ success: true, message: 'Member registered successfully!' });
        });
    });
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
            const label = `${r.name} (${r.member_id}) — ${r.scan_time || ''}`.trim();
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
    const { status, teacher, subject, category, gradeLevel, track, date } = req.body;

    if (!id) return res.status(400).json({ success: false, message: 'Invalid ID' });

    let studentInfo = {
        name: 'Unknown User',
        role: id.startsWith('T-') ? 'Teacher' : 'Student',
        grade: 'N/A',
        guardian: 'N/A',
        photo: DEFAULT_PHOTO
    };

    const findQuery = 'SELECT * FROM members WHERE member_id = ?';
    db.query(findQuery, [id], (err, results) => {
        if (!err && results.length > 0) {
            const found = results[0];
            const gName = found.guardian_name || '';
            const gContact = found.guardian_contact || '';
            studentInfo = {
                name: found.full_name || studentInfo.name,
                role: found.role || studentInfo.role,
                grade: found.department_or_course || studentInfo.grade,
                guardian: gContact ? `${gName}\n${gContact}` : (gName || studentInfo.guardian),
                photo: found.photo || studentInfo.photo
            };
        }

        const now = new Date();
        const scanDate = date || now.toLocaleDateString();
        const timeStr = now.toLocaleTimeString();
        const formattedCategory = category && gradeLevel ? `${category} (${gradeLevel})` : (category || 'N/A');
        const subjectName = subject || 'N/A';

        const sendScanResponse = () => {
            res.json({
                success: true,
                id,
                name: studentInfo.name,
                role: studentInfo.role,
                grade: studentInfo.grade,
                guardian: studentInfo.guardian,
                photo: studentInfo.photo,
                time: timeStr,
                date: scanDate,
                teacher: teacher || 'N/A',
                subject: subjectName,
                category: formattedCategory,
                gradeLevel: gradeLevel || 'N/A',
                track: track || 'N/A'
            });
        };

        if (status) {
            const logQuery = `
                INSERT INTO attendance (member_id, name, role, grade_section, guardian, status, scan_date, scan_time, teacher_name, subject_name, category, track_program) 
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            `;

            db.query(logQuery, [
                id,
                studentInfo.name,
                studentInfo.role,
                studentInfo.grade,
                studentInfo.guardian,
                status,
                scanDate,
                timeStr,
                teacher || 'N/A',
                subjectName,
                formattedCategory,
                track || 'N/A'
            ], (logErr) => {
                if (logErr) {
                    console.error('Error saving attendance session details:', logErr);
                } else {
                    console.log(`[ATTENDANCE] Teacher: ${teacher || 'N/A'} | Subject: ${subjectName} | Category/Level: ${formattedCategory} | Track/Program: ${track || 'N/A'} | ID: ${id} | Status: ${status}`);
                }
                sendScanResponse();
            });
        } else {
            sendScanResponse();
        }
    });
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

app.listen(PORT, '0.0.0.0', () => {
    console.log(`ChronoSync x GIST Attendance System running on port ${PORT}!`);
    console.log(`Local:   http://localhost:${PORT}/`);
    console.log(`Network: http://${getLocalIP()}:${PORT}/`);
});